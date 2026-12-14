-- ============================================================================
-- BANCO DE DADOS DE LOGINS NO SUPABASE (TABELA EXCLUSIVA: usuarios_acesso)
-- Cole este script no SQL Editor do Supabase e clique em RUN.
-- ============================================================================

create extension if not exists pgcrypto;

create table if not exists public.usuarios_acesso (
  id uuid primary key default gen_random_uuid(),
  nome text not null,
  usuario text not null unique,
  senha_hash text not null,
  perfil text not null default 'visualizador' check (perfil in ('admin', 'visualizador')),
  ativo boolean not null default true,
  criado_em timestamptz not null default now(),
  atualizado_em timestamptz not null default now()
);

alter table public.usuarios_acesso enable row level security;

-- Bloqueia leitura/escrita direta da tabela via API pública para proteger hashes de senha;
-- toda autenticação e alteração ocorre via funções RPC SECURITY DEFINER abaixo.
revoke all on table public.usuarios_acesso from anon, authenticated;

-- 1) Função de Login (valida usuário ativo + senha com bcrypt/crypt)
create or replace function public.app_login(p_usuario text, p_senha text)
returns jsonb
language plpgsql
security definer
set search_path = public, extensions
as $$
declare
  v_row public.usuarios_acesso%rowtype;
begin
  select * into v_row
  from public.usuarios_acesso
  where lower(trim(usuario)) = lower(trim(p_usuario))
    and ativo = true
  limit 1;

  if not found then
    return jsonb_build_object('ok', false, 'error', 'Usuário não encontrado ou inativo.');
  end if;

  if v_row.senha_hash = crypt(p_senha, v_row.senha_hash) then
    return jsonb_build_object(
      'ok', true,
      'user', jsonb_build_object(
        'id', v_row.id,
        'nome', v_row.nome,
        'usuario', v_row.usuario,
        'perfil', v_row.perfil
      )
    );
  else
    return jsonb_build_object('ok', false, 'error', 'Senha incorreta.');
  end if;
end;
$$;

-- 2) Função para o próprio usuário alterar seu login (usuário) e/ou senha a qualquer momento
create or replace function public.app_update_own_credentials(
  p_user_id uuid,
  p_current_senha text,
  p_new_usuario text,
  p_new_senha text default null
)
returns jsonb
language plpgsql
security definer
set search_path = public, extensions
as $$
declare
  v_row public.usuarios_acesso%rowtype;
  v_clean_user text;
begin
  select * into v_row
  from public.usuarios_acesso
  where id = p_user_id and ativo = true
  limit 1;

  if not found then
    return jsonb_build_object('ok', false, 'error', 'Conta não encontrada ou inativa.');
  end if;

  if v_row.senha_hash <> crypt(p_current_senha, v_row.senha_hash) then
    return jsonb_build_object('ok', false, 'error', 'A senha atual informada está incorreta.');
  end if;

  v_clean_user := regexp_replace(trim(coalesce(p_new_usuario, '')), '\s+', ' ', 'g');
  if length(v_clean_user) < 3 then
    return jsonb_build_object('ok', false, 'error', 'O login deve ter pelo menos 3 caracteres.');
  end if;

  if exists (
    select 1 from public.usuarios_acesso
    where lower(trim(usuario)) = lower(v_clean_user)
      and id <> p_user_id
  ) then
    return jsonb_build_object('ok', false, 'error', 'Este login já está em uso por outra pessoa.');
  end if;

  if p_new_senha is not null and length(trim(p_new_senha)) > 0 then
    if length(p_new_senha) < 4 then
      return jsonb_build_object('ok', false, 'error', 'A nova senha deve ter pelo menos 4 caracteres.');
    end if;

    update public.usuarios_acesso
    set usuario = v_clean_user,
        senha_hash = crypt(p_new_senha, gen_salt('bf')),
        atualizado_em = now()
    where id = p_user_id;
  else
    update public.usuarios_acesso
    set usuario = v_clean_user,
        atualizado_em = now()
    where id = p_user_id;
  end if;

  return jsonb_build_object(
    'ok', true,
    'user', jsonb_build_object(
      'id', v_row.id,
      'nome', v_row.nome,
      'usuario', v_clean_user,
      'perfil', v_row.perfil
    )
  );
end;
$$;

-- 3) Listar usuários (somente Admin)
create or replace function public.app_admin_list_users(p_admin_id uuid)
returns jsonb
language plpgsql
security definer
set search_path = public, extensions
as $$
begin
  if not exists (
    select 1 from public.usuarios_acesso
    where id = p_admin_id and perfil = 'admin' and ativo = true
  ) then
    return jsonb_build_object('ok', false, 'error', 'Acesso negado: apenas administradores.');
  end if;

  return jsonb_build_object(
    'ok', true,
    'users', coalesce((
      select jsonb_agg(
        jsonb_build_object(
          'id', id,
          'nome', nome,
          'usuario', usuario,
          'perfil', perfil,
          'ativo', ativo,
          'atualizado_em', atualizado_em
        )
        order by perfil asc, nome asc
      )
      from public.usuarios_acesso
    ), '[]'::jsonb)
  );
end;
$$;

-- 4) Criar novo login para uma pessoa (somente Admin)
create or replace function public.app_admin_create_user(
  p_admin_id uuid,
  p_nome text,
  p_usuario text,
  p_senha text,
  p_perfil text default 'visualizador'
)
returns jsonb
language plpgsql
security definer
set search_path = public, extensions
as $$
declare
  v_clean_nome text;
  v_clean_user text;
  v_new_id uuid;
begin
  if not exists (
    select 1 from public.usuarios_acesso
    where id = p_admin_id and perfil = 'admin' and ativo = true
  ) then
    return jsonb_build_object('ok', false, 'error', 'Acesso negado: apenas administradores.');
  end if;

  v_clean_nome := trim(coalesce(p_nome, ''));
  v_clean_user := regexp_replace(trim(coalesce(p_usuario, '')), '\s+', ' ', 'g');

  if length(v_clean_nome) < 2 then
    return jsonb_build_object('ok', false, 'error', 'Informe o nome completo da pessoa.');
  end if;
  if length(v_clean_user) < 3 then
    return jsonb_build_object('ok', false, 'error', 'O login deve ter pelo menos 3 caracteres.');
  end if;
  if length(coalesce(p_senha, '')) < 4 then
    return jsonb_build_object('ok', false, 'error', 'A senha inicial deve ter pelo menos 4 caracteres.');
  end if;
  if p_perfil not in ('admin', 'visualizador') then
    return jsonb_build_object('ok', false, 'error', 'Perfil inválido.');
  end if;

  if exists (
    select 1 from public.usuarios_acesso where lower(trim(usuario)) = lower(v_clean_user)
  ) then
    return jsonb_build_object('ok', false, 'error', 'Já existe uma pessoa cadastrada com este login.');
  end if;

  insert into public.usuarios_acesso (nome, usuario, senha_hash, perfil, ativo)
  values (v_clean_nome, v_clean_user, crypt(p_senha, gen_salt('bf')), p_perfil, true)
  returning id into v_new_id;

  return jsonb_build_object('ok', true, 'id', v_new_id);
end;
$$;

-- 5) Editar, ativar/bloquear ou redefinir senha de qualquer usuário (somente Admin)
create or replace function public.app_admin_update_user(
  p_admin_id uuid,
  p_target_id uuid,
  p_nome text,
  p_usuario text,
  p_perfil text,
  p_ativo boolean,
  p_new_senha text default null
)
returns jsonb
language plpgsql
security definer
set search_path = public, extensions
as $$
declare
  v_clean_nome text;
  v_clean_user text;
begin
  if not exists (
    select 1 from public.usuarios_acesso
    where id = p_admin_id and perfil = 'admin' and ativo = true
  ) then
    return jsonb_build_object('ok', false, 'error', 'Acesso negado: apenas administradores.');
  end if;

  v_clean_nome := trim(coalesce(p_nome, ''));
  v_clean_user := regexp_replace(trim(coalesce(p_usuario, '')), '\s+', ' ', 'g');

  if length(v_clean_nome) < 2 or length(v_clean_user) < 3 then
    return jsonb_build_object('ok', false, 'error', 'Nome ou login inválido.');
  end if;
  if p_perfil not in ('admin', 'visualizador') then
    return jsonb_build_object('ok', false, 'error', 'Perfil inválido.');
  end if;

  if exists (
    select 1 from public.usuarios_acesso
    where lower(trim(usuario)) = lower(v_clean_user) and id <> p_target_id
  ) then
    return jsonb_build_object('ok', false, 'error', 'Este login já está em uso por outro usuário.');
  end if;

  if p_admin_id = p_target_id and (p_ativo = false or p_perfil <> 'admin') then
    return jsonb_build_object('ok', false, 'error', 'Você não pode desativar ou remover seu próprio perfil de administrador.');
  end if;

  if p_new_senha is not null and length(trim(p_new_senha)) > 0 then
    if length(p_new_senha) < 4 then
      return jsonb_build_object('ok', false, 'error', 'A nova senha deve ter pelo menos 4 caracteres.');
    end if;
    update public.usuarios_acesso
    set nome = v_clean_nome,
        usuario = v_clean_user,
        perfil = p_perfil,
        ativo = p_ativo,
        senha_hash = crypt(p_new_senha, gen_salt('bf')),
        atualizado_em = now()
    where id = p_target_id;
  else
    update public.usuarios_acesso
    set nome = v_clean_nome,
        usuario = v_clean_user,
        perfil = p_perfil,
        ativo = p_ativo,
        atualizado_em = now()
    where id = p_target_id;
  end if;

  return jsonb_build_object('ok', true);
end;
$$;

-- 6) Excluir usuário (somente Admin)
create or replace function public.app_admin_delete_user(
  p_admin_id uuid,
  p_target_id uuid
)
returns jsonb
language plpgsql
security definer
set search_path = public, extensions
as $$
begin
  if not exists (
    select 1 from public.usuarios_acesso
    where id = p_admin_id and perfil = 'admin' and ativo = true
  ) then
    return jsonb_build_object('ok', false, 'error', 'Acesso negado: apenas administradores.');
  end if;

  if p_admin_id = p_target_id then
    return jsonb_build_object('ok', false, 'error', 'Você não pode excluir sua própria conta logada.');
  end if;

  delete from public.usuarios_acesso where id = p_target_id;
  return jsonb_build_object('ok', true);
end;
$$;

-- Libera execução das funções RPC para o aplicativo web (chave anon)
grant execute on function public.app_login(text, text) to anon, authenticated;
grant execute on function public.app_update_own_credentials(uuid, text, text, text) to anon, authenticated;
grant execute on function public.app_admin_list_users(uuid) to anon, authenticated;
grant execute on function public.app_admin_create_user(uuid, text, text, text, text) to anon, authenticated;
grant execute on function public.app_admin_update_user(uuid, uuid, text, text, text, boolean, text) to anon, authenticated;
grant execute on function public.app_admin_delete_user(uuid, uuid) to anon, authenticated;

-- Cria o primeiro administrador inicial (Usuário: admin | Senha: saude123)
insert into public.usuarios_acesso (nome, usuario, senha_hash, perfil, ativo)
values ('Administrador Principal', 'admin', crypt('saude123', gen_salt('bf')), 'admin', true)
on conflict (usuario) do nothing;
