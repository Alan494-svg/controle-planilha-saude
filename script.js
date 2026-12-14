const KEY="controlePedidosSaude_v2";
const AUTH_KEY="controlePedidosSaude_auth_v10";
const SESSION_KEY="controlePedidosSaude_session_v10";
const HANDLE_DB_NAME="controlePedidosSaude_ExcelHandleDB";
const HANDLE_STORE="handles";
const HANDLE_KEY="activeExcelFile";

const PRODUCT_TYPES=[
  "HOSPITALARES INJETAVEIS",
  "HOSPITALARES CORRELATOS",
  "CONTROLADOS",
  "FARMACIA BASICA",
  "ODONTOLOGICO",
  "LABORATORIO"
];

let db=JSON.parse(localStorage.getItem(KEY)||'{"companies":[],"products":[],"orders":[]}');
if(Array.isArray(db)){db={companies:[],products:db,orders:[]};}
db.companies ||= []; db.products ||= []; db.orders ||= [];

const $=id=>document.getElementById(id), num=v=>Number(v||0);
const money=v=>num(v).toLocaleString("pt-BR",{style:"currency",currency:"BRL"});
const fmt=v=>num(v).toLocaleString("pt-BR",{maximumFractionDigits:2});
const uid=()=>crypto.randomUUID?crypto.randomUUID():String(Date.now()+Math.random());
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const norm=s=>String(s??"").trim().replace(/\s+/g," ").toLowerCase();
const normNoAccent=s=>norm(s).normalize("NFD").replace(/[\u0300-\u036f]/g,"");

function normalizeProductType(raw){
  if(!raw) return "HOSPITALARES CORRELATOS";
  const target=normNoAccent(raw);
  const match=PRODUCT_TYPES.find(t=>normNoAccent(t)===target);
  return match || String(raw).trim().toUpperCase();
}

// ==========================================
// AUTENTICAÇÃO VIA SUPABASE (BANCO EXCLUSIVO DE LOGINS)
// ==========================================
const SB_LOCAL_CFG_KEY="controlePedidosSaude_supabaseCfg_v1";
let currentSession=null;
let cachedAdminUsers=[];

function getSupabaseConfig(){
  const fileCfg=window.SUPABASE_CONFIG || {};
  let localCfg={};
  try{
    localCfg=JSON.parse(localStorage.getItem(SB_LOCAL_CFG_KEY)||"{}");
  }catch(e){}
  const url=String(fileCfg.url || localCfg.url || "").trim().replace(/\/+$/,"");
  const anonKey=String(fileCfg.anonKey || localCfg.anonKey || "").trim();
  return {url,anonKey,configured:Boolean(url && anonKey)};
}

function updateSupabaseStatusBadge(){
  const pill=$("supabaseLoginStatus");
  if(!pill) return;
  const cfg=getSupabaseConfig();
  if(cfg.configured){
    pill.className="supabase-login-pill ok";
    pill.textContent="● Banco de logins Supabase conectado";
  }else{
    pill.className="supabase-login-pill warn";
    pill.innerHTML='⚠ Supabase ainda não configurado. Clique em <strong>⚙ Banco de Logins</strong> acima para colar a URL e a Chave.';
  }
}

async function callSupabaseRpc(fnName, params={}){
  const cfg=getSupabaseConfig();
  if(!cfg.configured){
    throw new Error("Configure primeiro a URL e a chave anon do Supabase.");
  }
  const resp=await fetch(`${cfg.url}/rest/v1/rpc/${fnName}`,{
    method:"POST",
    headers:{
      "Content-Type":"application/json",
      "apikey":cfg.anonKey,
      "Authorization":`Bearer ${cfg.anonKey}`
    },
    body:JSON.stringify(params)
  });
  const data=await resp.json().catch(()=>({}));
  if(!resp.ok){
    throw new Error(data.message || data.hint || `Erro HTTP ${resp.status} ao comunicar com Supabase.`);
  }
  return data;
}

function isAdmin(){
  return currentSession?.role === "admin";
}

function isViewer(){
  return currentSession?.role === "visualizador";
}

function applyRolePermissions(){
  const viewerMode=isViewer();
  document.body.classList.toggle("role-viewer",viewerMode);
  $("viewerBanner").style.display=viewerMode?"block":"none";
  $("ordersViewerNotice").style.display=viewerMode?"block":"none";
  $("openUsersAdminBtn").style.display=isAdmin()?"inline-block":"none";

  const roleLabel=viewerMode?"VISUALIZADOR":"ADMIN";
  const displayName=currentSession?.nome || currentSession?.user || "admin";
  $("activeUserBadge").textContent=`${displayName} (${currentSession?.user||""} • ${roleLabel})`;

  if(viewerMode){
    const activeTab=document.querySelector(".tab.active")?.dataset.tab;
    if(activeTab==="orders"){
      tab("spreadsheet");
    }
  }
}

function getSavedSession(){
  const raw=localStorage.getItem(SESSION_KEY) || sessionStorage.getItem(SESSION_KEY);
  if(!raw) return null;
  try{
    const parsed=JSON.parse(raw);
    if(parsed && parsed.id && parsed.user && (parsed.role==="admin" || parsed.role==="visualizador")){
      return parsed;
    }
  }catch(e){}
  return null;
}

function persistSession(sessionObj, remember=true){
  currentSession=sessionObj;
  const serialized=JSON.stringify(sessionObj);
  if(remember){
    localStorage.setItem(SESSION_KEY,serialized);
    sessionStorage.removeItem(SESSION_KEY);
  }else{
    sessionStorage.setItem(SESSION_KEY,serialized);
    localStorage.removeItem(SESSION_KEY);
  }
}

function showLoginScreen(){
  currentSession=null;
  document.body.classList.remove("role-viewer");
  $("loginScreen").style.display="flex";
  $("appShell").style.display="none";
  $("loginError").style.display="none";
  $("loginPassword").value="";
  updateSupabaseStatusBadge();
  setTimeout(()=>$("loginUser").focus(),50);
}

function showAppScreen(sessionObj){
  currentSession=sessionObj;
  $("loginScreen").style.display="none";
  $("appShell").style.display="block";
  applyRolePermissions();
  renderAll();
  initLinkedExcelOnStartup();
}

$("btnTogglePass").onclick=()=>{
  const inp=$("loginPassword");
  const isPass=inp.type==="password";
  inp.type=isPass?"text":"password";
  $("btnTogglePass").textContent=isPass?"Ocultar":"Mostrar";
};

$("btnOpenSupabaseSetup").onclick=()=>{
  const cfg=getSupabaseConfig();
  $("sbUrlInput").value=cfg.url;
  $("sbKeyInput").value=cfg.anonKey;
  $("supabaseSetupModal").style.display="flex";
};

$("btnCloseSupabaseSetup").onclick=()=>{
  $("supabaseSetupModal").style.display="none";
};

$("supabaseSetupForm").addEventListener("submit",async e=>{
  e.preventDefault();
  const url=$("sbUrlInput").value.trim().replace(/\/+$/,"");
  const anonKey=$("sbKeyInput").value.trim();
  localStorage.setItem(SB_LOCAL_CFG_KEY,JSON.stringify({url,anonKey}));
  updateSupabaseStatusBadge();
  $("supabaseSetupModal").style.display="none";
  alert("Configuração do Supabase salva neste navegador!");
});

$("loginForm").addEventListener("submit",async e=>{
  e.preventDefault();
  const btn=$("loginSubmitBtn");
  const errBox=$("loginError");
  errBox.style.display="none";
  btn.disabled=true;
  btn.textContent="Verificando acesso...";

  try{
    const res=await callSupabaseRpc("app_login",{
      p_usuario:$("loginUser").value.trim(),
      p_senha:$("loginPassword").value
    });
    if(res && res.ok && res.user){
      const sessionObj={
        id:res.user.id,
        nome:res.user.nome,
        user:res.user.usuario,
        role:res.user.perfil,
        at:Date.now()
      };
      persistSession(sessionObj,$("rememberSession").checked);
      showAppScreen(sessionObj);
    }else{
      errBox.textContent=res?.error || "Usuário ou senha inválidos.";
      errBox.style.display="block";
    }
  }catch(err){
    errBox.textContent=err.message || "Erro ao conectar no Supabase.";
    errBox.style.display="block";
  }finally{
    btn.disabled=false;
    btn.textContent="Entrar no sistema";
  }
});

$("logoutBtn").onclick=()=>{
  if(!confirm("Sair do sistema agora?")) return;
  localStorage.removeItem(SESSION_KEY);
  sessionStorage.removeItem(SESSION_KEY);
  showLoginScreen();
};

// Troca de login e senha pelo próprio usuário
$("openMyProfileBtn").onclick=()=>{
  if(!currentSession) return;
  $("myProfileName").value=currentSession.nome || currentSession.user;
  $("myProfileNewUser").value=currentSession.user;
  $("myProfileCurrentPass").value="";
  $("myProfileNewPass").value="";
  $("myProfileFeedback").style.display="none";
  $("myProfileModal").style.display="flex";
};

$("btnCloseMyProfile").onclick=()=>{
  $("myProfileModal").style.display="none";
};

$("myProfileForm").addEventListener("submit",async e=>{
  e.preventDefault();
  if(!currentSession) return;
  const btn=$("btnSaveMyProfile");
  const fb=$("myProfileFeedback");
  fb.style.display="none";
  btn.disabled=true;
  btn.textContent="Salvando...";

  try{
    const res=await callSupabaseRpc("app_update_own_credentials",{
      p_user_id:currentSession.id,
      p_current_senha:$("myProfileCurrentPass").value,
      p_new_usuario:$("myProfileNewUser").value.trim(),
      p_new_senha:$("myProfileNewPass").value || null
    });
    if(res && res.ok && res.user){
      const updatedSession={
        ...currentSession,
        user:res.user.usuario,
        nome:res.user.nome,
        role:res.user.perfil
      };
      const hadLocal=Boolean(localStorage.getItem(SESSION_KEY));
      persistSession(updatedSession,hadLocal);
      applyRolePermissions();
      $("myProfileModal").style.display="none";
      alert(`Seu login foi atualizado para "${res.user.usuario}" com sucesso!`);
    }else{
      fb.textContent=res?.error || "Não foi possível atualizar seu login.";
      fb.style.display="block";
    }
  }catch(err){
    fb.textContent=err.message || "Erro ao salvar no Supabase.";
    fb.style.display="block";
  }finally{
    btn.disabled=false;
    btn.textContent="Salvar alterações";
  }
});

// Gerenciamento de usuários (Exclusivo Admin)
function resetAdminUserForm(){
  $("editTargetUserId").value="";
  $("newUserFullName").value="";
  $("newUserLogin").value="";
  $("newUserPassword").value="";
  $("newUserRole").value="visualizador";
  $("newUserActive").value="true";
  $("newUserPassHint").textContent="(obrigatória)";
  $("btnSaveAdminUser").textContent="Criar login";
  $("btnCancelEditAdminUser").style.display="none";
}

async function loadAdminUsersList(){
  if(!isAdmin()) return;
  try{
    const res=await callSupabaseRpc("app_admin_list_users",{p_admin_id:currentSession.id});
    if(!res || !res.ok){
      alert(res?.error || "Não foi possível carregar a lista de usuários.");
      return;
    }
    cachedAdminUsers=res.users || [];
    $("adminUsersTableBody").innerHTML=cachedAdminUsers.map(u=>{
      const isSelf=u.id===currentSession.id;
      return `<tr>
        <td><strong>${esc(u.nome)}</strong>${isSelf?' <small style="color:#51427a;">(você)</small>':""}</td>
        <td><code>${esc(u.usuario)}</code></td>
        <td><span class="role-pill ${u.perfil==="admin"?"admin-pill":"viewer-pill"}">${u.perfil==="admin"?"ADMIN":"VISUALIZADOR"}</span></td>
        <td><span class="pill ${u.ativo?"ok":"status-inactive"}">${u.ativo?"Ativo":"Bloqueado"}</span></td>
        <td>
          <div class="actions">
            <button type="button" class="mini edit" onclick="startEditAdminUser('${u.id}')">Editar</button>
            ${isSelf?"":`<button type="button" class="mini delete" onclick="deleteAdminUser('${u.id}','${esc(u.nome)}')">Excluir</button>`}
          </div>
        </td>
      </tr>`;
    }).join("");
    $("adminUsersEmpty").style.display=cachedAdminUsers.length?"none":"block";
  }catch(err){
    alert(err.message || "Erro ao listar usuários.");
  }
}

function startEditAdminUser(userId){
  const u=cachedAdminUsers.find(x=>x.id===userId);
  if(!u) return;
  $("editTargetUserId").value=u.id;
  $("newUserFullName").value=u.nome;
  $("newUserLogin").value=u.usuario;
  $("newUserPassword").value="";
  $("newUserRole").value=u.perfil;
  $("newUserActive").value=u.ativo?"true":"false";
  $("newUserPassHint").textContent="(deixe vazio para manter)";
  $("btnSaveAdminUser").textContent="Salvar usuário";
  $("btnCancelEditAdminUser").style.display="inline-block";
}

async function deleteAdminUser(userId, userName){
  if(!isAdmin()) return;
  if(!confirm(`Excluir permanentemente o login de "${userName}"?`)) return;
  try{
    const res=await callSupabaseRpc("app_admin_delete_user",{
      p_admin_id:currentSession.id,
      p_target_id:userId
    });
    if(res && res.ok){
      await loadAdminUsersList();
    }else{
      alert(res?.error || "Não foi possível excluir o usuário.");
    }
  }catch(err){
    alert(err.message);
  }
}

$("openUsersAdminBtn").onclick=async ()=>{
  if(!isAdmin()) return;
  resetAdminUserForm();
  $("usersAdminModal").style.display="flex";
  await loadAdminUsersList();
};

$("btnCloseUsersAdmin").onclick=()=>{
  $("usersAdminModal").style.display="none";
};

$("btnCancelEditAdminUser").onclick=resetAdminUserForm;

$("adminUserForm").addEventListener("submit",async e=>{
  e.preventDefault();
  if(!isAdmin()) return;
  const targetId=$("editTargetUserId").value;
  const nome=$("newUserFullName").value.trim();
  const usuario=$("newUserLogin").value.trim();
  const senha=$("newUserPassword").value;
  const perfil=$("newUserRole").value;
  const ativo=$("newUserActive").value==="true";

  if(!targetId && senha.length<4){
    alert("Informe uma senha inicial com pelo menos 4 caracteres.");
    return;
  }

  const btn=$("btnSaveAdminUser");
  btn.disabled=true;
  try{
    let res;
    if(targetId){
      res=await callSupabaseRpc("app_admin_update_user",{
        p_admin_id:currentSession.id,
        p_target_id:targetId,
        p_nome:nome,
        p_usuario:usuario,
        p_perfil:perfil,
        p_ativo:ativo,
        p_new_senha:senha || null
      });
    }else{
      res=await callSupabaseRpc("app_admin_create_user",{
        p_admin_id:currentSession.id,
        p_nome:nome,
        p_usuario:usuario,
        p_senha:senha,
        p_perfil:perfil
      });
    }
    if(res && res.ok){
      resetAdminUserForm();
      await loadAdminUsersList();
      alert(targetId ? "Usuário atualizado com sucesso!" : "Novo login criado com sucesso!");
    }else{
      alert(res?.error || "Não foi possível salvar o usuário.");
    }
  }catch(err){
    alert(err.message);
  }finally{
    btn.disabled=false;
  }
});

// ==========================================
// CONEXÃO DIRETA COM ARQUIVO EXCEL (.XLSX) COMO BANCO DE DADOS
// ==========================================
let excelFileHandle=null;
let excelPermissionState="none";
let isSyncingExcel=false;

function openHandleIDB(){
  return new Promise((resolve,reject)=>{
    if(!window.indexedDB){reject(new Error("IndexedDB indisponível"));return;}
    const req=indexedDB.open(HANDLE_DB_NAME,1);
    req.onupgradeneeded=e=>{
      const idb=e.target.result;
      if(!idb.objectStoreNames.contains(HANDLE_STORE)){
        idb.createObjectStore(HANDLE_STORE);
      }
    };
    req.onsuccess=e=>resolve(e.target.result);
    req.onerror=e=>reject(e.target.error);
  });
}

async function storeFileHandle(handle){
  try{
    const idb=await openHandleIDB();
    const tx=idb.transaction(HANDLE_STORE,"readwrite");
    tx.objectStore(HANDLE_STORE).put(handle,HANDLE_KEY);
  }catch(e){console.warn("Não foi possível memorizar o handle do Excel:",e);}
}

async function loadStoredFileHandle(){
  try{
    const idb=await openHandleIDB();
    return await new Promise(resolve=>{
      const tx=idb.transaction(HANDLE_STORE,"readonly");
      const req=tx.objectStore(HANDLE_STORE).get(HANDLE_KEY);
      req.onsuccess=()=>resolve(req.result||null);
      req.onerror=()=>resolve(null);
    });
  }catch(e){return null;}
}

async function clearStoredFileHandle(){
  try{
    const idb=await openHandleIDB();
    const tx=idb.transaction(HANDLE_STORE,"readwrite");
    tx.objectStore(HANDLE_STORE).delete(HANDLE_KEY);
  }catch(e){}
}

function updateExcelStatusUI(customMsg=null){
  const dot=$("excelStatusDot");
  const text=$("excelStatusText");
  const linkBtn=$("linkExcelBtn");
  const syncBtn=$("syncFromExcelBtn");
  const unlinkBtn=$("unlinkExcelBtn");

  if(!excelFileHandle){
    dot.className="status-dot offline";
    linkBtn.textContent="Vincular Excel (Banco de Dados)";
    linkBtn.className="btn btn-primary";
    syncBtn.style.display="none";
    unlinkBtn.style.display="none";
    text.innerHTML=customMsg || 'Modo navegador (localStorage). Clique em <strong>Vincular Excel (Banco de Dados)</strong> para salvar direto em uma planilha .xlsx.';
    return;
  }

  unlinkBtn.style.display="inline-block";

  if(excelPermissionState==="granted"){
    dot.className="status-dot online";
    linkBtn.textContent="Trocar Planilha";
    linkBtn.className="btn btn-light";
    syncBtn.style.display="inline-block";
    const nowStr=new Date().toLocaleTimeString("pt-BR",{hour:"2-digit",minute:"2-digit",second:"2-digit"});
    text.innerHTML=customMsg || `Banco Excel conectado: <strong>${esc(excelFileHandle.name)}</strong> • Salvo automaticamente às ${nowStr}`;
  }else{
    dot.className="status-dot warning";
    linkBtn.textContent=`Reativar Planilha (${excelFileHandle.name})`;
    linkBtn.className="btn btn-warn";
    syncBtn.style.display="none";
    text.innerHTML=customMsg || `Planilha memorizada: <strong>${esc(excelFileHandle.name)}</strong>. Clique no botão laranja acima para liberar a gravação automática nesta sessão.`;
  }
}

function buildWorkbookFromDB(){
  rebuildIndexes();
  const wb=XLSX.utils.book_new();

  const companies=db.companies.map(c=>({
    ID:c.id,
    Empresa:c.name,
    CNPJ:c.cnpj||"",
    Contato:c.contact||"",
    Observações:c.notes||""
  }));

  const products=db.products.map(p=>({
    ID:p.id,
    CompanyID:p.companyId,
    Empresa:companyName(p.companyId),
    Tipo:productCategory(p),
    Produto:p.name,
    Unidade:p.unit||"Unidade",
    "Saldo inicial":num(p.initialBalance),
    "Quantidade pedida":used(p),
    "Saldo restante":remaining(p),
    "Valor unitário":num(p.unitPrice),
    "Valor restante":Math.max(0,remaining(p))*num(p.unitPrice),
    "Saldo mínimo":num(p.minimum),
    Observações:p.notes||""
  }));

  const orders=db.orders.map(o=>({
    ID:o.id,
    NotaGrupoID:o.invoiceGroupId||"",
    CompanyID:o.companyId,
    ProductID:o.productId,
    "Data da nota":o.date||"",
    "Número da nota":o.invoice||"",
    Empresa:companyName(o.companyId),
    Tipo:productCategory(productMap.get(o.productId)),
    Produto:productName(o.productId),
    Quantidade:num(o.quantity),
    "Valor unitário":num(o.unitPrice),
    "Valor total":num(o.quantity)*num(o.unitPrice),
    Observações:o.notes||""
  }));

  const wsCompanies=XLSX.utils.json_to_sheet(companies.length?companies:[{ID:"",Empresa:"",CNPJ:"",Contato:"",Observações:""}]);
  const wsProducts=XLSX.utils.json_to_sheet(products.length?products:[{ID:"",CompanyID:"",Empresa:"",Tipo:"",Produto:"",Unidade:"","Saldo inicial":0,"Quantidade pedida":0,"Saldo restante":0,"Valor unitário":0,"Valor restante":0,"Saldo mínimo":0,Observações:""}]);
  const wsOrders=XLSX.utils.json_to_sheet(orders.length?orders:[{ID:"",NotaGrupoID:"",CompanyID:"",ProductID:"","Data da nota":"","Número da nota":"",Empresa:"",Tipo:"",Produto:"",Quantidade:0,"Valor unitário":0,"Valor total":0,Observações:""}]);

  XLSX.utils.book_append_sheet(wb,wsCompanies,"Empresas");
  XLSX.utils.book_append_sheet(wb,wsProducts,"Produtos");
  XLSX.utils.book_append_sheet(wb,wsOrders,"Pedidos");
  return wb;
}

function excelDateToISO(val){
  if(!val && val!==0) return "";
  if(typeof val==="number"){
    const parsed=XLSX.SSF.parse_date_code(val);
    if(parsed && parsed.y && parsed.m && parsed.d){
      return `${String(parsed.y).padStart(4,"0")}-${String(parsed.m).padStart(2,"0")}-${String(parsed.d).padStart(2,"0")}`;
    }
  }
  const s=String(val).trim();
  if(/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const br=s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if(br) return `${br[3]}-${br[2]}-${br[1]}`;
  return s;
}

function parseWorkbookToDB(wb){
  const companies=[];
  const products=[];
  const orders=[];

  const companyById=new Map();
  const companyByNorm=new Map();

  if(wb.SheetNames.includes("Empresas")){
    const rowsCo=XLSX.utils.sheet_to_json(wb.Sheets["Empresas"],{defval:""});
    for(const r of rowsCo){
      const name=String(r.Empresa||"").trim().replace(/\s+/g," ");
      if(!name) continue;
      const id=String(r.ID||"").trim() || uid();
      const obj={
        id,
        name,
        cnpj:String(r.CNPJ||"").trim(),
        contact:String(r.Contato||"").trim(),
        notes:String(r.Observações||"").trim()
      };
      companies.push(obj);
      companyById.set(id,obj);
      companyByNorm.set(norm(name),obj);
    }
  }

  const productById=new Map();
  const productByCoAndNorm=new Map();

  const prodSheetName=wb.SheetNames.includes("Produtos") ? "Produtos" : wb.SheetNames[0];
  if(prodSheetName && wb.Sheets[prodSheetName]){
    const rowsProd=XLSX.utils.sheet_to_json(wb.Sheets[prodSheetName],{defval:""});
    for(const r of rowsProd){
      const prodName=String(r.Produto||"").trim().replace(/\s+/g," ");
      const coName=String(r.Empresa||"").trim().replace(/\s+/g," ");
      const rawCoId=String(r.CompanyID||"").trim();
      if(!prodName || (!coName && !rawCoId)) continue;

      let coObj=(rawCoId && companyById.get(rawCoId)) || (coName && companyByNorm.get(norm(coName)));
      if(!coObj){
        coObj={id:rawCoId||uid(),name:coName||"Empresa Importada",cnpj:"",contact:"",notes:""};
        companies.push(coObj);
        companyById.set(coObj.id,coObj);
        companyByNorm.set(norm(coObj.name),coObj);
      }

      const id=String(r.ID||"").trim() || uid();
      const rawType=r.Tipo||r.Categoria||r["Tipo de produto"]||"";
      const obj={
        id,
        companyId:coObj.id,
        productType:normalizeProductType(rawType),
        name:prodName,
        unit:String(r.Unidade||"Unidade").trim()||"Unidade",
        initialBalance:num(r["Saldo inicial"]??r["Saldo disponível"]),
        unitPrice:num(r["Valor unitário"]??r["Valor unitário (R$)"]),
        minimum:num(r["Saldo mínimo"]),
        notes:String(r.Observações||"").trim()
      };
      products.push(obj);
      productById.set(id,obj);
      productByCoAndNorm.set(`${coObj.id}::${norm(prodName)}`,obj);
    }
  }

  if(wb.SheetNames.includes("Pedidos")){
    const rowsOrd=XLSX.utils.sheet_to_json(wb.Sheets["Pedidos"],{defval:""});
    for(const r of rowsOrd){
      const invoice=String(r["Número da nota"]||"").trim();
      const rawProdId=String(r.ProductID||"").trim();
      const rawCoId=String(r.CompanyID||"").trim();
      const coName=String(r.Empresa||"").trim().replace(/\s+/g," ");
      const prodName=String(r.Produto||"").trim().replace(/\s+/g," ");
      const qty=num(r.Quantidade);
      if(!invoice || qty<=0) continue;

      let coObj=(rawCoId && companyById.get(rawCoId)) || (coName && companyByNorm.get(norm(coName)));
      if(!coObj && coName){
        coObj={id:rawCoId||uid(),name:coName,cnpj:"",contact:"",notes:""};
        companies.push(coObj);
        companyById.set(coObj.id,coObj);
        companyByNorm.set(norm(coObj.name),coObj);
      }
      if(!coObj) continue;

      let prodObj=(rawProdId && productById.get(rawProdId)) || (prodName && productByCoAndNorm.get(`${coObj.id}::${norm(prodName)}`));
      if(!prodObj && prodName){
        prodObj={
          id:rawProdId||uid(),
          companyId:coObj.id,
          productType:normalizeProductType(r.Tipo||""),
          name:prodName,
          unit:"Unidade",
          initialBalance:qty,
          unitPrice:num(r["Valor unitário"]),
          minimum:0,
          notes:"Reconstruído a partir da aba Pedidos"
        };
        products.push(prodObj);
        productById.set(prodObj.id,prodObj);
        productByCoAndNorm.set(`${coObj.id}::${norm(prodName)}`,prodObj);
      }
      if(!prodObj) continue;

      orders.push({
        id:String(r.ID||"").trim() || uid(),
        invoiceGroupId:String(r.NotaGrupoID||"").trim() || undefined,
        companyId:coObj.id,
        productId:prodObj.id,
        invoice,
        date:excelDateToISO(r["Data da nota"]),
        quantity:qty,
        unitPrice:num(r["Valor unitário"]),
        notes:String(r.Observações||"").trim()
      });
    }
  }

  return {companies,products,orders};
}

async function writeDBToLinkedExcel(){
  if(!isAdmin()) return;
  if(!excelFileHandle || excelPermissionState!=="granted") return;
  if(!window.XLSX){
    updateExcelStatusUI('Biblioteca Excel indisponível (verifique a internet). Dados salvos no navegador.');
    return;
  }
  if(isSyncingExcel) return;
  isSyncingExcel=true;
  try{
    await excelFileHandle.getFile();
    const wb=buildWorkbookFromDB();
    const arrayBuffer=XLSX.write(wb,{bookType:"xlsx",type:"array"});
    const writable=await excelFileHandle.createWritable();
    await writable.write(arrayBuffer);
    await writable.close();
    updateExcelStatusUI();
  }catch(err){
    console.error("Erro ao gravar no Excel vinculado:",err);
    updateExcelStatusUI(`⚠ Não foi possível gravar em <strong>${esc(excelFileHandle.name)}</strong> (verifique se o arquivo não está aberto no Excel).`);
  }finally{
    isSyncingExcel=false;
  }
}

async function readDBFromLinkedExcel(silent=false){
  if(!excelFileHandle || excelPermissionState!=="granted") return;
  if(!window.XLSX){
    if(!silent) alert("A biblioteca Excel precisa de internet para carregar.");
    return;
  }
  try{
    const file=await excelFileHandle.getFile();
    const buf=await file.arrayBuffer();
    if(buf.byteLength===0){
      if(isAdmin()) await writeDBToLinkedExcel();
      return;
    }
    const wb=XLSX.read(buf,{type:"array"});
    const parsed=parseWorkbookToDB(wb);
    db=parsed;
    localStorage.setItem(KEY,JSON.stringify(db));
    renderAll();
    updateExcelStatusUI(`Sincronizado com <strong>${esc(excelFileHandle.name)}</strong> (${db.companies.length} empresas, ${db.products.length} produtos, ${db.orders.length} itens de pedidos).`);
  }catch(err){
    console.error("Erro ao ler Excel vinculado:",err);
    excelPermissionState="none";
    updateExcelStatusUI(`⚠ Arquivo <strong>${esc(excelFileHandle.name)}</strong> não encontrado ou inacessível (pode ter sido apagado ou movido). Clique em <strong>Desvincular</strong> ou <strong>Trocar Planilha</strong>.`);
    if(!silent) alert("Não foi possível acessar o arquivo Excel vinculado. Ele pode ter sido apagado, movido ou renomeado.");
  }
}

async function ensureExcelPermission(handle, requestIfNeeded=false){
  if(!handle) return false;
  const mode=isAdmin()?"readwrite":"read";
  const opts={mode};
  let perm=await handle.queryPermission(opts);
  if(perm!=="granted" && requestIfNeeded){
    perm=await handle.requestPermission(opts);
  }
  excelPermissionState=perm;
  return perm==="granted";
}

async function initLinkedExcelOnStartup(){
  if(!window.showOpenFilePicker){
    updateExcelStatusUI('Seu navegador não suporta gravação direta em arquivo local (use <strong>Google Chrome</strong> ou <strong>Microsoft Edge</strong>).');
    return;
  }
  const savedHandle=await loadStoredFileHandle();
  if(!savedHandle){
    updateExcelStatusUI();
    return;
  }
  excelFileHandle=savedHandle;
  const granted=await ensureExcelPermission(excelFileHandle,false);
  if(granted){
    try{
      await excelFileHandle.getFile();
      updateExcelStatusUI();
      await readDBFromLinkedExcel(true);
    }catch(e){
      excelPermissionState="none";
      updateExcelStatusUI(`⚠ Arquivo <strong>${esc(excelFileHandle.name)}</strong> não encontrado ou inacessível. Clique em <strong>Desvincular</strong> ou <strong>Trocar Planilha</strong>.`);
    }
  }else{
    updateExcelStatusUI();
  }
}

$("linkExcelBtn").onclick=async ()=>{
  if(!window.showOpenFilePicker || !window.showSaveFilePicker){
    alert("A gravação direta em arquivo Excel funciona no Google Chrome ou Microsoft Edge no computador.");
    return;
  }
  if(!isAdmin()){
    try{
      const [handle]=await window.showOpenFilePicker({
        multiple:false,
        types:[{
          description:"Planilha Excel (.xlsx)",
          accept:{"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":[".xlsx",".xls"]}
        }]
      });
      if(!handle) return;
      const ok=await ensureExcelPermission(handle,true);
      if(!ok){
        alert("Permissão de leitura negada pelo navegador.");
        return;
      }
      excelFileHandle=handle;
      await storeFileHandle(handle);
      await readDBFromLinkedExcel(false);
    }catch(e){
      if(e.name!=="AbortError") alert("Não foi possível abrir a planilha selecionada.");
    }
    return;
  }

  if(excelFileHandle && excelPermissionState!=="granted"){
    const ok=await ensureExcelPermission(excelFileHandle,true);
    updateExcelStatusUI();
    if(ok){
      await readDBFromLinkedExcel(true);
    }
    return;
  }
  $("excelDbModal").style.display="flex";
};

$("btnCloseExcelModal").onclick=()=>{
  $("excelDbModal").style.display="none";
};

$("btnCreateNewExcelDb").onclick=async ()=>{
  if(!isAdmin()){alert("Apenas o administrador pode criar ou alterar a planilha banco de dados.");return;}
  try{
    const handle=await window.showSaveFilePicker({
      suggestedName:"banco_pedidos_saude.xlsx",
      types:[{
        description:"Planilha Excel (.xlsx)",
        accept:{"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":[".xlsx"]}
      }]
    });
    excelFileHandle=handle;
    excelPermissionState="granted";
    await storeFileHandle(handle);
    $("excelDbModal").style.display="none";
    await writeDBToLinkedExcel();
    alert(`Planilha "${handle.name}" criada e vinculada! Todas as alterações agora serão salvas automaticamente nela.`);
  }catch(e){
    if(e.name!=="AbortError") alert("Não foi possível criar o arquivo Excel.");
  }
};

$("btnOpenExistingExcelDb").onclick=async ()=>{
  if(!isAdmin()){alert("Apenas o administrador pode vincular uma planilha como banco de dados.");return;}
  try{
    const [handle]=await window.showOpenFilePicker({
      multiple:false,
      types:[{
        description:"Planilha Excel (.xlsx)",
        accept:{"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":[".xlsx",".xls"]}
      }]
    });
    if(!handle) return;
    const ok=await ensureExcelPermission(handle,true);
    if(!ok){
      alert("Permissão de gravação negada pelo navegador.");
      return;
    }
    excelFileHandle=handle;
    await storeFileHandle(handle);
    $("excelDbModal").style.display="none";
    await readDBFromLinkedExcel(false);
  }catch(e){
    if(e.name!=="AbortError") alert("Não foi possível abrir a planilha selecionada.");
  }
};

$("syncFromExcelBtn").onclick=()=>readDBFromLinkedExcel(false);

$("unlinkExcelBtn").onclick=async ()=>{
  if(!isAdmin()){alert("Apenas o administrador pode desvincular a planilha.");return;}
  if(!confirm("Desvincular a planilha Excel? O arquivo continuará salvo na sua pasta, mas novas alterações ficarão apenas no navegador até vincular novamente.")) return;
  excelFileHandle=null;
  excelPermissionState="none";
  await clearStoredFileHandle();
  updateExcelStatusUI('Planilha desvinculada. Salvando apenas no navegador (localStorage).');
};

// ==========================================
// ÍNDICES, SELEÇÕES E UTILITÁRIOS DO SISTEMA
// ==========================================
const selectedCompanies=new Set();
const selectedProducts=new Set();
const selectedInvoiceGroups=new Set();

const collapsedCompanies=new Set();
const collapsedInvoiceGroups=new Set();

let selectedOrderProductId="";
let draftOrderItems=[];

let companyMap=new Map();
let productMap=new Map();
let usedByProductMap=new Map();

function rebuildIndexes(){
  companyMap=new Map(db.companies.map(c=>[c.id,c]));
  productMap=new Map(db.products.map(p=>[p.id,p]));
  usedByProductMap=new Map();
  for(const o of db.orders){
    usedByProductMap.set(o.productId,(usedByProductMap.get(o.productId)||0)+num(o.quantity));
  }
  for(const id of [...selectedCompanies]) if(!companyMap.has(id)) selectedCompanies.delete(id);
  for(const id of [...selectedProducts]) if(!productMap.has(id)) selectedProducts.delete(id);
  for(const id of [...collapsedCompanies]) if(!companyMap.has(id)) collapsedCompanies.delete(id);
  if(selectedOrderProductId && !productMap.has(selectedOrderProductId)) selectedOrderProductId="";

  const validGroupKeys=new Set(getGroupedInvoices().map(g=>g.groupKey));
  for(const gk of [...selectedInvoiceGroups]) if(!validGroupKeys.has(gk)) selectedInvoiceGroups.delete(gk);
  for(const gk of [...collapsedInvoiceGroups]) if(!validGroupKeys.has(gk)) collapsedInvoiceGroups.delete(gk);
}

const companyName=id=>companyMap.get(id)?.name||"Empresa não encontrada";
const productName=id=>productMap.get(id)?.name||"Produto não encontrado";
const productCategory=p=>p?.productType || "HOSPITALARES CORRELATOS";
const used=p=>usedByProductMap.get(p.id)||0;
const remaining=p=>num(p.initialBalance)-used(p);

function getInvoiceGroupKey(o){
  if(o.invoiceGroupId) return `grp::${o.invoiceGroupId}`;
  return `inv::${o.companyId}::${norm(o.invoice)}::${o.date}::${norm(o.notes||"")}`;
}

function getGroupedInvoices(){
  const groupsMap=new Map();
  for(const o of db.orders){
    const gk=getInvoiceGroupKey(o);
    if(!groupsMap.has(gk)){
      groupsMap.set(gk,{
        groupKey:gk,
        invoiceGroupId:o.invoiceGroupId||null,
        invoice:o.invoice,
        date:o.date,
        companyId:o.companyId,
        notes:o.notes||"",
        items:[],
        totalValue:0
      });
    }
    const g=groupsMap.get(gk);
    g.items.push(o);
    g.totalValue+=num(o.quantity)*num(o.unitPrice);
  }
  return [...groupsMap.values()].sort((a,b)=>{
    const dCmp=String(b.date||"").localeCompare(String(a.date||""));
    if(dCmp!==0) return dCmp;
    return String(b.invoice||"").localeCompare(String(a.invoice||""),"pt-BR");
  });
}

async function save(){
  if(!isAdmin()){
    alert("Apenas o usuário admin pode alterar os dados do sistema.");
    return;
  }
  localStorage.setItem(KEY,JSON.stringify(db));
  renderAll();
  if(excelFileHandle && excelPermissionState==="granted"){
    await writeDBToLinkedExcel();
  }
}

function tab(name){
  if(name==="orders" && isViewer()){
    name="spreadsheet";
  }
  document.querySelectorAll(".tab").forEach(b=>b.classList.toggle("active",b.dataset.tab===name));
  document.querySelectorAll(".tab-panel").forEach(p=>p.classList.toggle("active",p.id===name));
  if(name==="analytics") renderAnalytics();
  if(name==="spreadsheet") renderSpreadsheet();
  if(name==="history") renderOrders();
}
document.querySelectorAll(".tab").forEach(b=>b.addEventListener("click",()=>tab(b.dataset.tab)));

function initTypeSelects(){
  const typeOptions=PRODUCT_TYPES.map(t=>`<option value="${esc(t)}">${esc(t)}</option>`).join("");
  const filterOptions='<option value="">Todos os tipos</option>'+typeOptions;

  $("productType").innerHTML=typeOptions;
  $("batchDefaultType").innerHTML=typeOptions;
  $("productTypeFilter").innerHTML=filterOptions;
  $("sheetTypeFilter").innerHTML=filterOptions;
  $("orderTypeFilter").innerHTML=filterOptions;
  $("historyTypeFilter").innerHTML=filterOptions;
  $("analyticsTypeFilter").innerHTML=filterOptions;
}

function renderStats(){
  $("totalCompanies").textContent=db.companies.length;
  $("totalProducts").textContent=db.products.length;
  $("totalOrders").textContent=db.orders.length;
  $("remainingValue").textContent=money(db.products.reduce((s,p)=>s+Math.max(0,remaining(p))*num(p.unitPrice),0));
}

function refreshSelects(){
  const sortedCompanies=[...db.companies].sort((a,b)=>a.name.localeCompare(b.name,"pt-BR"));
  const companyOpts='<option value="">Selecione uma empresa</option>'+sortedCompanies.map(c=>`<option value="${c.id}">${esc(c.name)}</option>`).join("");
  const oldProdCo=$("productCompany").value;
  const oldOrderCo=$("orderCompany").value;
  const oldBatchCo=$("batchDefaultCompany").value;

  $("productCompany").innerHTML=companyOpts;
  $("orderCompany").innerHTML=companyOpts;
  $("batchDefaultCompany").innerHTML='<option value="">Usar coluna "Empresa" de cada linha (ou criar nova)</option>'+sortedCompanies.map(c=>`<option value="${c.id}">${esc(c.name)}</option>`).join("");

  if(oldProdCo && companyMap.has(oldProdCo)) $("productCompany").value=oldProdCo;
  if(oldOrderCo && companyMap.has(oldOrderCo)) $("orderCompany").value=oldOrderCo;
  if(oldBatchCo && companyMap.has(oldBatchCo)) $("batchDefaultCompany").value=oldBatchCo;

  const oldFilter=$("productCompanyFilter").value;
  $("productCompanyFilter").innerHTML='<option value="">Todas as empresas</option>'+sortedCompanies.map(c=>`<option value="${c.id}">${esc(c.name)}</option>`).join("");
  $("productCompanyFilter").value=oldFilter;

  const oldSheetCo=$("sheetCompanyFilter").value;
  $("sheetCompanyFilter").innerHTML='<option value="">Todas as empresas</option>'+sortedCompanies.map(c=>`<option value="${c.id}">${esc(c.name)}</option>`).join("");
  if(oldSheetCo && companyMap.has(oldSheetCo)) $("sheetCompanyFilter").value=oldSheetCo;

  const oldHistoryCo=$("historyCompanyFilter").value;
  $("historyCompanyFilter").innerHTML='<option value="">Todas as empresas</option>'+sortedCompanies.map(c=>`<option value="${esc(c.id)}">${esc(c.name)}</option>`).join("");
  if(oldHistoryCo && companyMap.has(oldHistoryCo)) $("historyCompanyFilter").value=oldHistoryCo;
}

// ==========================================
// EMPRESAS (COM SELEÇÃO MÚLTIPLA)
// ==========================================
function updateCompanyBulkBar(){
  if(!isAdmin()){
    $("companyBulkBar").style.display="none";
    return;
  }
  const count=selectedCompanies.size;
  $("companyBulkBar").style.display=count?"flex":"none";
  $("companySelectedCount").textContent=`${count} ${count===1?"empresa selecionada":"empresas selecionadas"}`;
  const allBox=$("selectAllCompanies");
  allBox.checked=db.companies.length>0 && db.companies.every(c=>selectedCompanies.has(c.id));
  allBox.indeterminate=count>0 && !allBox.checked;
}

function toggleSelectCompany(id,checked){
  if(!isAdmin()) return;
  if(checked) selectedCompanies.add(id); else selectedCompanies.delete(id);
  renderCompanies();
}

$("selectAllCompanies").onchange=e=>{
  if(!isAdmin()) return;
  if(e.target.checked) db.companies.forEach(c=>selectedCompanies.add(c.id));
  else selectedCompanies.clear();
  renderCompanies();
};

$("btnCancelSelectCompanies").onclick=()=>{
  selectedCompanies.clear();
  renderCompanies();
};

$("btnBulkDeleteCompanies").onclick=()=>{
  if(!isAdmin()) return;
  if(!selectedCompanies.size) return;
  const blocked=[];
  const deletable=[];
  for(const id of selectedCompanies){
    if(db.products.some(p=>p.companyId===id)) blocked.push(companyName(id));
    else deletable.push(id);
  }
  if(!deletable.length){
    alert(`Nenhuma das empresas selecionadas pode ser excluída porque possuem produtos vinculados:\n- ${blocked.join("\n- ")}`);
    return;
  }
  let msg=`Excluir ${deletable.length} ${deletable.length===1?"empresa selecionada":"empresas selecionadas"}?`;
  if(blocked.length){
    msg+=`\n\nAtenção: ${blocked.length} empresa(s) com produtos vinculados serão mantidas (${blocked.join(", ")}).`;
  }
  if(confirm(msg)){
    const delSet=new Set(deletable);
    db.companies=db.companies.filter(c=>!delSet.has(c.id));
    deletable.forEach(id=>selectedCompanies.delete(id));
    save();
  }
};

function renderCompanies(){
  const sorted=[...db.companies].sort((a,b)=>a.name.localeCompare(b.name,"pt-BR"));
  const admin=isAdmin();
  $("companyTable").innerHTML=sorted.map(c=>{
    const checked=admin && selectedCompanies.has(c.id);
    return `<tr class="${checked?"row-selected":""}">
      ${admin?`<td class="col-check"><input type="checkbox" ${checked?"checked":""} onchange="toggleSelectCompany('${c.id}',this.checked)"></td>`:""}
      <td><strong>${esc(c.name)}</strong></td>
      <td>${esc(c.cnpj||"—")}</td>
      <td>${esc(c.contact||"—")}</td>
      <td>${esc(c.notes||"—")}</td>
      ${admin?`<td><div class="actions"><button class="mini edit" onclick="editCompany('${c.id}')">Editar</button><button class="mini delete" onclick="deleteCompany('${c.id}')">Excluir</button></div></td>`:""}
    </tr>`;
  }).join("");
  $("companyEmpty").style.display=db.companies.length?"none":"block";
  updateCompanyBulkBar();
}

$("companyForm").addEventListener("submit",e=>{
  e.preventDefault();
  if(!isAdmin()) return;
  const id=$("companyEditId").value;
  const cleanName=$("companyName").value.trim().replace(/\s+/g," ");
  if(!cleanName){alert("Informe o nome da empresa.");return;}
  const duplicate=db.companies.find(c=>c.id!==id && norm(c.name)===norm(cleanName));
  if(duplicate){alert(`Já existe uma empresa cadastrada com esse nome: "${duplicate.name}".`);return;}
  const item={id:id||uid(),name:cleanName,cnpj:$("companyCnpj").value.trim(),contact:$("companyContact").value.trim(),notes:$("companyNotes").value.trim()};
  if(id)db.companies=db.companies.map(c=>c.id===id?item:c);else db.companies.push(item);
  $("companyForm").reset();$("companyEditId").value="";$("companySaveBtn").textContent="Cadastrar empresa";
  save();
});

function editCompany(id){
  if(!isAdmin()) return;
  const c=companyMap.get(id);if(!c)return;
  $("companyEditId").value=id;$("companyName").value=c.name;$("companyCnpj").value=c.cnpj;$("companyContact").value=c.contact;$("companyNotes").value=c.notes;
  $("companySaveBtn").textContent="Atualizar empresa";tab("companies");
}

function deleteCompany(id){
  if(!isAdmin()) return;
  if(db.products.some(p=>p.companyId===id)){alert("Não é possível excluir: existem produtos vinculados a esta empresa. Exclua ou transfira os produtos primeiro.");return;}
  if(confirm("Excluir esta empresa?")){selectedCompanies.delete(id);db.companies=db.companies.filter(c=>c.id!==id);save();}
}
$("companyClearBtn").onclick=()=>{$("companyForm").reset();$("companyEditId").value="";$("companySaveBtn").textContent="Cadastrar empresa";};

// ==========================================
// PRODUTOS E SALDOS (COM TIPO E SELEÇÃO MÚLTIPLA)
// ==========================================
function getFilteredProducts(){
  const q=norm($("productSearch").value);
  const co=$("productCompanyFilter").value;
  const tp=$("productTypeFilter").value;
  return db.products
    .filter(p=>(!co||p.companyId===co)&&(!tp||productCategory(p)===tp)&&(!q || norm(p.name+" "+companyName(p.companyId)+" "+productCategory(p)+" "+(p.notes||"")).includes(q)))
    .sort((a,b)=>{
      const cCmp=companyName(a.companyId).localeCompare(companyName(b.companyId),"pt-BR");
      return cCmp!==0 ? cCmp : a.name.localeCompare(b.name,"pt-BR");
    });
}

function updateProductBulkBar(visibleList){
  if(!isAdmin()){
    $("productBulkBar").style.display="none";
    return;
  }
  const count=selectedProducts.size;
  $("productBulkBar").style.display=count?"flex":"none";
  $("productSelectedCount").textContent=`${count} ${count===1?"produto selecionado":"produtos selecionados"}`;
  const allBox=$("selectAllProducts");
  allBox.checked=visibleList.length>0 && visibleList.every(p=>selectedProducts.has(p.id));
  allBox.indeterminate=count>0 && !allBox.checked;
}

function toggleSelectProduct(id,checked){
  if(!isAdmin()) return;
  if(checked) selectedProducts.add(id); else selectedProducts.delete(id);
  renderProducts();
}

$("selectAllProducts").onchange=e=>{
  if(!isAdmin()) return;
  const visible=getFilteredProducts();
  if(e.target.checked) visible.forEach(p=>selectedProducts.add(p.id));
  else visible.forEach(p=>selectedProducts.delete(p.id));
  renderProducts();
};

$("btnCancelSelectProducts").onclick=()=>{
  selectedProducts.clear();
  renderProducts();
};

$("btnBulkDeleteProducts").onclick=()=>{
  if(!isAdmin()) return;
  if(!selectedProducts.size) return;
  const blocked=[];
  const deletable=[];
  for(const id of selectedProducts){
    if(db.orders.some(o=>o.productId===id)) blocked.push(productName(id));
    else deletable.push(id);
  }
  if(!deletable.length){
    alert(`Nenhum dos produtos selecionados pode ser excluído porque possuem pedidos no histórico:\n- ${blocked.slice(0,10).join("\n- ")}${blocked.length>10?"\n...":""}`);
    return;
  }
  let msg=`Excluir ${deletable.length} ${deletable.length===1?"produto selecionado":"produtos selecionados"}?`;
  if(blocked.length){
    msg+=`\n\nAtenção: ${blocked.length} produto(s) com pedidos vinculados serão mantidos.`;
  }
  if(confirm(msg)){
    const delSet=new Set(deletable);
    db.products=db.products.filter(p=>!delSet.has(p.id));
    deletable.forEach(id=>selectedProducts.delete(id));
    save();
  }
};

function renderProducts(){
  const list=getFilteredProducts();
  const admin=isAdmin();
  $("productTable").innerHTML=list.map(p=>{
    const rem=remaining(p),low=rem<=num(p.minimum);
    const checked=admin && selectedProducts.has(p.id);
    return `<tr class="${checked?"row-selected":""}">
      ${admin?`<td class="col-check"><input type="checkbox" ${checked?"checked":""} onchange="toggleSelectProduct('${p.id}',this.checked)"></td>`:""}
      <td>${esc(companyName(p.companyId))}</td>
      <td><span class="type-badge">${esc(productCategory(p))}</span></td>
      <td><strong>${esc(p.name)}</strong>${p.notes?`<br><small style="color:#7b8494">${esc(p.notes)}</small>`:""}</td>
      <td>${esc(p.unit)}</td>
      <td>${fmt(p.initialBalance)}</td>
      <td>${fmt(used(p))}</td>
      <td><strong>${fmt(rem)}</strong></td>
      <td>${money(p.unitPrice)}</td>
      <td><strong>${money(Math.max(0,rem)*num(p.unitPrice))}</strong></td>
      <td><span class="pill ${low?"low":"ok"}">${low?"Saldo baixo":"Disponível"}</span></td>
      ${admin?`<td><div class="actions"><button class="mini edit" onclick="editProduct('${p.id}')">Editar</button><button class="mini delete" onclick="deleteProduct('${p.id}')">Excluir</button></div></td>`:""}
    </tr>`;
  }).join("");
  $("productEmpty").style.display=list.length?"none":"block";
  updateProductBulkBar(list);
}
$("productSearch").oninput=renderProducts;
$("productCompanyFilter").onchange=renderProducts;
$("productTypeFilter").onchange=renderProducts;

$("productForm").addEventListener("submit",e=>{
  e.preventDefault();
  if(!isAdmin()) return;
  const id=$("productEditId").value;
  const cleanName=$("productName").value.trim().replace(/\s+/g," ");
  const companyId=$("productCompany").value;
  const productType=$("productType").value || PRODUCT_TYPES[0];
  if(!companyId){alert("Cadastre e selecione uma empresa.");return;}
  if(!cleanName){alert("Informe o nome do produto.");return;}
  const dup=db.products.find(p=>p.id!==id && p.companyId===companyId && norm(p.name)===norm(cleanName));
  if(dup){alert(`O produto "${dup.name}" já está cadastrado para esta empresa.`);return;}
  const item={id:id||uid(),companyId,productType,name:cleanName,unit:$("productUnit").value,initialBalance:num($("initialBalance").value),unitPrice:num($("productUnitPrice").value),minimum:num($("productMinimum").value),notes:$("productNotes").value.trim()};
  if(id && item.initialBalance<used(productMap.get(id))){alert("O saldo inicial não pode ser menor que a quantidade já pedida.");return;}
  if(id)db.products=db.products.map(p=>p.id===id?item:p);else db.products.push(item);
  clearProduct();save();
});

function clearProduct(){$("productForm").reset();$("productEditId").value="";$("productMinimum").value=0;$("productType").value=PRODUCT_TYPES[0];$("productSaveBtn").textContent="Salvar produto";}
$("productClearBtn").onclick=clearProduct;

function editProduct(id){
  if(!isAdmin()) return;
  const p=productMap.get(id);if(!p)return;
  setProductMode("single");
  tab("products");
  $("productEditId").value=id;
  $("productCompany").value=p.companyId;
  $("productType").value=productCategory(p);
  $("productName").value=p.name;
  $("productUnit").value=p.unit;
  $("initialBalance").value=p.initialBalance;
  $("productUnitPrice").value=p.unitPrice;
  $("productMinimum").value=p.minimum;
  $("productNotes").value=p.notes;
  $("productSaveBtn").textContent="Atualizar produto";
}

function deleteProduct(id){
  if(!isAdmin()) return;
  if(db.orders.some(o=>o.productId===id)){alert("Este produto possui pedidos no histórico. Exclua os pedidos vinculados antes de excluir o produto.");return;}
  if(confirm("Excluir este produto?")){selectedProducts.delete(id);db.products=db.products.filter(p=>p.id!==id);save();}
}

// ==========================================
// PLANILHA DE SALDOS POR EMPRESA
// ==========================================
function toggleCompanySheet(companyId){
  if(collapsedCompanies.has(companyId)) collapsedCompanies.delete(companyId);
  else collapsedCompanies.add(companyId);
  renderSpreadsheet();
}

$("btnExpandAllSpreadsheets").onclick=()=>{
  collapsedCompanies.clear();
  renderSpreadsheet();
};

$("btnCollapseAllSpreadsheets").onclick=()=>{
  db.companies.forEach(c=>collapsedCompanies.add(c.id));
  renderSpreadsheet();
};

$("btnPrintSpreadsheet").onclick=()=>{
  window.print();
};

function renderSpreadsheet(){
  const q=normNoAccent($("sheetSearch").value);
  const coFilter=$("sheetCompanyFilter").value;
  const tpFilter=$("sheetTypeFilter").value;
  const stFilter=$("sheetStatusFilter").value;

  const filteredProducts=db.products.filter(p=>{
    const rem=remaining(p);
    const isLow=rem<=num(p.minimum);
    if(coFilter && p.companyId!==coFilter) return false;
    if(tpFilter && productCategory(p)!==tpFilter) return false;
    if(stFilter==="available" && isLow) return false;
    if(stFilter==="low" && !isLow) return false;
    if(stFilter==="with-balance" && rem<=0) return false;
    if(q){
      const hay=normNoAccent(p.name+" "+companyName(p.companyId)+" "+productCategory(p)+" "+(p.notes||"")+" "+(p.unit||""));
      if(!hay.includes(q)) return false;
    }
    return true;
  });

  const groupedByCompany=new Map();
  for(const p of filteredProducts){
    if(!groupedByCompany.has(p.companyId)) groupedByCompany.set(p.companyId,[]);
    groupedByCompany.get(p.companyId).push(p);
  }

  const companyIds=[...groupedByCompany.keys()].sort((a,b)=>companyName(a).localeCompare(companyName(b),"pt-BR"));

  let totalRemVal=0;
  let totalLowCount=0;

  for(const p of filteredProducts){
    const rem=remaining(p);
    totalRemVal+=Math.max(0,rem)*num(p.unitPrice);
    if(rem<=num(p.minimum)) totalLowCount++;
  }

  $("sheetCompanyCount").textContent=companyIds.length;
  $("sheetProductCount").textContent=filteredProducts.length;
  $("sheetRemainingTotal").textContent=money(totalRemVal);
  $("sheetLowCount").textContent=totalLowCount;

  if(!companyIds.length){
    $("spreadsheetContainer").innerHTML="";
    $("spreadsheetEmpty").style.display="block";
    return;
  }

  $("spreadsheetEmpty").style.display="none";

  $("spreadsheetContainer").innerHTML=companyIds.map(coId=>{
    const coObj=companyMap.get(coId);
    const items=[...groupedByCompany.get(coId)].sort((a,b)=>{
      const tCmp=productCategory(a).localeCompare(productCategory(b),"pt-BR");
      return tCmp!==0 ? tCmp : a.name.localeCompare(b.name,"pt-BR");
    });

    let sumInit=0, sumUsed=0, sumRem=0, sumInitVal=0, sumUsedVal=0, sumRemVal=0, lowInCo=0;

    const rowsHtml=items.map(p=>{
      const uQty=used(p);
      const rQty=remaining(p);
      const uPrice=num(p.unitPrice);
      const initVal=num(p.initialBalance)*uPrice;
      const usedVal=uQty*uPrice;
      const remVal=Math.max(0,rQty)*uPrice;
      const isLow=rQty<=num(p.minimum);

      sumInit+=num(p.initialBalance);
      sumUsed+=uQty;
      sumRem+=rQty;
      sumInitVal+=initVal;
      sumUsedVal+=usedVal;
      sumRemVal+=remVal;
      if(isLow) lowInCo++;

      return `<tr>
        <td><span class="type-badge">${esc(productCategory(p))}</span></td>
        <td><strong>${esc(p.name)}</strong></td>
        <td>${esc(p.unit)}</td>
        <td>${fmt(p.initialBalance)}</td>
        <td>${fmt(uQty)}</td>
        <td class="sheet-qty-rem ${isLow?"is-low":""}">${fmt(rQty)}</td>
        <td>${money(uPrice)}</td>
        <td>${money(initVal)}</td>
        <td>${money(usedVal)}</td>
        <td><strong>${money(remVal)}</strong></td>
        <td>${fmt(p.minimum)}</td>
        <td><span class="pill ${isLow?"low":"ok"}">${isLow?"Saldo baixo":"Disponível"}</span></td>
        <td>${esc(p.notes||"—")}</td>
      </tr>`;
    }).join("");

    const isCollapsed=collapsedCompanies.has(coId);
    const metaParts=[];
    if(coObj?.cnpj) metaParts.push(`CNPJ: ${coObj.cnpj}`);
    if(coObj?.contact) metaParts.push(`Contato: ${coObj.contact}`);
    metaParts.push(`${items.length} ${items.length===1?"produto":"produtos"}`);
    if(lowInCo>0) metaParts.push(`${lowInCo} com saldo baixo`);

    return `<article class="company-sheet-card">
      <div class="company-sheet-header">
        <div class="company-sheet-title-wrap">
          <button type="button" class="btn btn-light" style="padding:6px 10px;" onclick="toggleCompanySheet('${coId}')">${isCollapsed?"+ Mostrar":"− Ocultar"}</button>
          <h3 class="company-sheet-title">${esc(companyName(coId))}</h3>
          <span class="company-sheet-meta">${esc(metaParts.join(" • "))}</span>
        </div>
        <div class="company-sheet-totals">
          <span>Saldo restante (R$): <strong>${money(sumRemVal)}</strong></span>
          <span>Valor já pedido (R$): <strong>${money(sumUsedVal)}</strong></span>
        </div>
      </div>
      <div class="table-wrap" style="display:${isCollapsed?"none":"block"};">
        <table class="sheet-table">
          <thead>
            <tr>
              <th>Tipo</th>
              <th>Produto</th>
              <th>Unidade</th>
              <th>Saldo inicial</th>
              <th>Qtd. pedida</th>
              <th>Saldo restante</th>
              <th>Vlr. unitário</th>
              <th>Vlr. inicial</th>
              <th>Vlr. pedido</th>
              <th>Saldo restante (R$)</th>
              <th>Mínimo</th>
              <th>Situação</th>
              <th>Observações</th>
            </tr>
          </thead>
          <tbody>
            ${rowsHtml}
            <tr class="sheet-subtotal-row">
              <td colspan="3">TOTAL — ${esc(companyName(coId))}</td>
              <td>${fmt(sumInit)}</td>
              <td>${fmt(sumUsed)}</td>
              <td>${fmt(sumRem)}</td>
              <td>—</td>
              <td>${money(sumInitVal)}</td>
              <td>${money(sumUsedVal)}</td>
              <td>${money(sumRemVal)}</td>
              <td colspan="3">${lowInCo} ${lowInCo===1?"item em alerta":"itens em alerta"}</td>
            </tr>
          </tbody>
        </table>
      </div>
    </article>`;
  }).join("");
}

$("sheetSearch").oninput=renderSpreadsheet;
$("sheetCompanyFilter").onchange=renderSpreadsheet;
$("sheetTypeFilter").onchange=renderSpreadsheet;
$("sheetStatusFilter").onchange=renderSpreadsheet;

// ==========================================
// CADASTRO RÁPIDO DE PRODUTOS EM LOTE
// ==========================================
function setProductMode(mode){
  if(!isAdmin()) return;
  const isBatch=mode==="batch";
  $("singleProductSection").style.display=isBatch?"none":"block";
  $("batchProductSection").style.display=isBatch?"block":"none";
  $("btnModeSingle").classList.toggle("active-mode",!isBatch);
  $("btnModeBatch").classList.toggle("active-mode",isBatch);
}
$("btnModeSingle").onclick=()=>setProductMode("single");
$("btnModeBatch").onclick=()=>setProductMode("batch");
$("btnBackToSingle").onclick=()=>setProductMode("single");

function updateBatchCounter(){
  const lines=$("batchInput").value.split(/\r?\n/).filter(l=>l.trim().length>0);
  $("batchLineCounter").textContent=`${lines.length} ${lines.length===1?"linha preenchida":"linhas preenchidas"}`;
}
$("batchInput").addEventListener("input",updateBatchCounter);

$("btnBatchClear").onclick=()=>{
  $("batchInput").value="";
  $("batchFeedback").style.display="none";
  updateBatchCounter();
};

function parseNumberBR(raw){
  if(raw===undefined || raw===null) return NaN;
  let s=String(raw).trim().replace(/^R\$\s*/i,"").replace(/\s+/g,"");
  if(!s) return NaN;
  if(s.includes(",") && s.includes(".")){
    if(s.lastIndexOf(",")>s.lastIndexOf(".")){
      s=s.replace(/\./g,"").replace(",",".");
    }else{
      s=s.replace(/,/g,"");
    }
  }else if(s.includes(",")){
    s=s.replace(",",".");
  }
  const n=Number(s);
  return Number.isFinite(n) ? n : NaN;
}

function isHeaderRow(cols){
  const c0=norm(cols[0]||"");
  const c1=norm(cols[1]||"");
  const c3=norm(cols[3]||"");
  const headerTerms0=["empresa","fornecedor","razão social","razao social"];
  const headerTerms1=["produto","nome do produto","item","descrição","descricao","material"];
  const headerTerms3=["saldo","saldo inicial","quantidade","qtd"];
  return (headerTerms0.includes(c0) && headerTerms1.includes(c1)) || (headerTerms1.includes(c1) && headerTerms3.includes(c3));
}

function isHeaderRowWithoutCompany(cols){
  const c0=norm(cols[0]||"");
  const c2=norm(cols[2]||"");
  const headerTerms0=["produto","nome do produto","item","descrição","descricao","material"];
  const headerTerms2=["saldo","saldo inicial","quantidade","qtd"];
  return headerTerms0.includes(c0) && headerTerms2.includes(c2);
}

function parseBatchLines(text){
  const rawLines=text.split(/\r?\n/);
  const nonEmptyLines=[];
  rawLines.forEach((line,idx)=>{
    if(line.trim().length>0) nonEmptyLines.push({lineNumber:idx+1,raw:line});
  });

  if(!nonEmptyLines.length) return null;

  const selectedCompanyId=$("batchDefaultCompany").value;
  const selectedCompanyObj=selectedCompanyId?companyMap.get(selectedCompanyId):null;
  const defaultBatchType=$("batchDefaultType").value || PRODUCT_TYPES[0];

  const validItems=[];
  const ignoredRows=[];
  const newCompaniesMap=new Map();
  const existingCompaniesByNorm=new Map(db.companies.map(c=>[norm(c.name),c]));
  const existingProductsKeys=new Set(db.products.map(p=>`${p.companyId}::${norm(p.name)}`));
  const batchProductsKeys=new Set();

  let startIndex=0;
  const firstCols=nonEmptyLines[0].raw.includes("\t") ? nonEmptyLines[0].raw.split("\t") : nonEmptyLines[0].raw.split(";");
  if(isHeaderRow(firstCols) || (selectedCompanyObj && isHeaderRowWithoutCompany(firstCols))){
    startIndex=1;
  }

  const totalFound=nonEmptyLines.length - startIndex;

  for(let i=startIndex;i<nonEmptyLines.length;i++){
    const {lineNumber,raw}=nonEmptyLines[i];
    const separator=raw.includes("\t") ? "\t" : ";";
    const cols=raw.split(separator).map(c=>c.trim());

    let compRaw="", prodRaw="", unitRaw="", rawInit="", rawPrice="", rawMin="", notesRaw="", typeRaw="";

    if(selectedCompanyObj){
      const firstIsSelectedCompany = norm(cols[0]||"")===norm(selectedCompanyObj.name);
      if(firstIsSelectedCompany && cols.length>=6){
        compRaw=selectedCompanyObj.name;
        prodRaw=(cols[1]||"").replace(/\s+/g," ");
        unitRaw=(cols[2]||"Unidade").replace(/\s+/g," ");
        rawInit=cols[3];
        rawPrice=cols[4];
        rawMin=cols[5];
        notesRaw=(cols[6]||"").trim();
        typeRaw=(cols[7]||"").trim();
      }else{
        if(cols.length<4){
          ignoredRows.push({lineNumber,reason:`Colunas insuficientes (${cols.length} encontradas; mínimo de 4 obrigatórias: Produto, Unidade, Saldo inicial, Valor unitário).`});
          continue;
        }
        compRaw=selectedCompanyObj.name;
        prodRaw=(cols[0]||"").replace(/\s+/g," ");
        unitRaw=(cols[1]||"Unidade").replace(/\s+/g," ");
        rawInit=cols[2];
        rawPrice=cols[3];
        rawMin=cols[4];
        notesRaw=(cols[5]||"").trim();
        typeRaw=(cols[6]||"").trim();
      }
    }else{
      if(cols.length<5){
        ignoredRows.push({lineNumber,reason:`Colunas insuficientes (${cols.length} encontradas; mínimo de 5 obrigatórias: Empresa, Produto, Unidade, Saldo inicial, Valor unitário).`});
        continue;
      }
      compRaw=(cols[0]||"").replace(/\s+/g," ");
      prodRaw=(cols[1]||"").replace(/\s+/g," ");
      unitRaw=(cols[2]||"Unidade").replace(/\s+/g," ");
      rawInit=cols[3];
      rawPrice=cols[4];
      rawMin=cols[5];
      notesRaw=(cols[6]||"").trim();
      typeRaw=(cols[7]||"").trim();
    }

    const initBal=parseNumberBR(rawInit);
    const unitPrice=parseNumberBR(rawPrice);
    const minBal=rawMin!==undefined && String(rawMin).trim()!=="" ? parseNumberBR(rawMin) : 0;

    if(!compRaw){
      ignoredRows.push({lineNumber,reason:"Nome da empresa em branco (selecione uma empresa acima ou informe na 1ª coluna)."});
      continue;
    }
    if(!prodRaw){
      ignoredRows.push({lineNumber,reason:"Nome do produto em branco."});
      continue;
    }
    if(Number.isNaN(initBal) || initBal<0){
      ignoredRows.push({lineNumber,reason:`Saldo inicial inválido ("${rawInit}").`});
      continue;
    }
    if(Number.isNaN(unitPrice) || unitPrice<0){
      ignoredRows.push({lineNumber,reason:`Valor unitário inválido ("${rawPrice}").`});
      continue;
    }
    if(Number.isNaN(minBal) || minBal<0){
      ignoredRows.push({lineNumber,reason:`Saldo mínimo inválido ("${rawMin}").`});
      continue;
    }

    let companyObj=selectedCompanyObj;
    if(!companyObj){
      const cNorm=norm(compRaw);
      companyObj=existingCompaniesByNorm.get(cNorm) || newCompaniesMap.get(cNorm);
      if(!companyObj){
        companyObj={id:uid(),name:compRaw,cnpj:"",contact:"",notes:"Cadastrada via lote"};
        newCompaniesMap.set(cNorm,companyObj);
      }
    }

    const pKey=`${companyObj.id}::${norm(prodRaw)}`;
    if(existingProductsKeys.has(pKey)){
      ignoredRows.push({lineNumber,reason:`Produto "${prodRaw}" já está cadastrado para a empresa "${companyObj.name}".`});
      continue;
    }
    if(batchProductsKeys.has(pKey)){
      ignoredRows.push({lineNumber,reason:`Produto "${prodRaw}" repetido dentro da própria lista para "${companyObj.name}".`});
      continue;
    }

    batchProductsKeys.add(pKey);
    validItems.push({
      id:uid(),
      companyId:companyObj.id,
      productType:typeRaw ? normalizeProductType(typeRaw) : defaultBatchType,
      name:prodRaw,
      unit:unitRaw||"Unidade",
      initialBalance:initBal,
      unitPrice:unitPrice,
      minimum:minBal,
      notes:notesRaw
    });
  }

  return {
    totalFound,
    validItems,
    ignoredRows,
    newCompanies:Array.from(newCompaniesMap.values()),
    headerIgnored:startIndex===1
  };
}

let pendingBatchData=null;

$("btnBatchSubmit").onclick=()=>{
  if(!isAdmin()) return;
  const rawText=$("batchInput").value;
  if(!rawText.trim()){
    alert("Cole os dados dos produtos na caixa de texto antes de cadastrar.");
    $("batchInput").focus();
    return;
  }

  const parsed=parseBatchLines(rawText);
  if(!parsed || parsed.totalFound<=0){
    alert("Nenhuma linha de produto válida foi encontrada além do cabeçalho.");
    return;
  }

  pendingBatchData=parsed;
  $("mTotalFound").textContent=parsed.totalFound;
  $("mValidCount").textContent=parsed.validItems.length;
  $("mNewCompanies").textContent=parsed.newCompanies.length;
  $("mErrorCount").textContent=parsed.ignoredRows.length;

  if(parsed.newCompanies.length){
    $("mNewCompaniesList").style.display="block";
    $("mNewCompaniesList").innerHTML=`<strong>Empresas novas que serão criadas automaticamente:</strong><ul>${parsed.newCompanies.map(c=>`<li>${esc(c.name)}</li>`).join("")}</ul>`;
  }else{
    $("mNewCompaniesList").style.display="none";
  }

  if(parsed.ignoredRows.length){
    $("mErrorsList").style.display="block";
    $("mErrorsList").innerHTML=`<strong>Linhas que serão ignoradas (${parsed.ignoredRows.length}):</strong><ul>${parsed.ignoredRows.map(e=>`<li><strong>Linha ${e.lineNumber}:</strong> ${esc(e.reason)}</li>`).join("")}</ul>`;
  }else{
    $("mErrorsList").style.display="none";
  }

  $("mConfirmBtn").disabled=parsed.validItems.length===0;
  $("mConfirmBtn").style.opacity=parsed.validItems.length===0?"0.5":"1";
  $("batchModal").style.display="flex";
};

$("mCancelBtn").onclick=()=>{
  $("batchModal").style.display="none";
  pendingBatchData=null;
};

$("mConfirmBtn").onclick=async ()=>{
  if(!isAdmin()) return;
  if(!pendingBatchData || !pendingBatchData.validItems.length) return;

  const {validItems,newCompanies,ignoredRows}=pendingBatchData;
  if(newCompanies.length) db.companies.push(...newCompanies);
  db.products.push(...validItems);

  $("batchModal").style.display="none";
  $("batchInput").value="";
  updateBatchCounter();
  await save();

  const fb=$("batchFeedback");
  fb.style.display="block";
  fb.className="batch-feedback "+(ignoredRows.length?"warning":"success");
  let html=`<strong>Cadastro em lote concluído!</strong> ${validItems.length} ${validItems.length===1?"produto cadastrado":"produtos cadastrados"} com sucesso`;
  if(newCompanies.length) html+=` e ${newCompanies.length} ${newCompanies.length===1?"nova empresa criada":"novas empresas criadas"}`;
  html+=".";

  if(ignoredRows.length){
    html+=`<br><strong>${ignoredRows.length} ${ignoredRows.length===1?"linha foi ignorada":"linhas foram ignoradas"}:</strong><ul>${ignoredRows.map(e=>`<li><strong>Linha ${e.lineNumber}:</strong> ${esc(e.reason)}</li>`).join("")}</ul>`;
  }
  fb.innerHTML=html;
  pendingBatchData=null;
};

// ==========================================
// PEDIDOS E NOTAS FISCAIS (PESQUISA DENTRO DA CAIXA DE PRODUTO)
// ==========================================
function draftReservedQty(productId){
  return draftOrderItems.filter(it=>it.productId===productId).reduce((s,it)=>s+num(it.quantity),0);
}

function availableForDraft(p){
  return remaining(p) - draftReservedQty(p.id);
}

function getMatchingOrderProducts(){
  const co=$("orderCompany").value;
  const typeFilter=$("orderTypeFilter").value;
  const searchQuery=normNoAccent($("orderProductSearch").value);
  const selectedObj=selectedOrderProductId ? productMap.get(selectedOrderProductId) : null;
  const selectedLabel=selectedObj ? `${selectedObj.name} [${productCategory(selectedObj)}]` : "";
  const effectiveQuery=(selectedObj && normNoAccent($("orderProductSearch").value)===normNoAccent(selectedLabel))
    ? ""
    : searchQuery;

  return db.products
    .filter(p=>{
      if(p.companyId!==co) return false;
      if(typeFilter && productCategory(p)!==typeFilter) return false;
      if(effectiveQuery){
        const hay=normNoAccent(p.name+" "+productCategory(p)+" "+(p.notes||""));
        if(!hay.includes(effectiveQuery)) return false;
      }
      return true;
    })
    .sort((a,b)=>a.name.localeCompare(b.name,"pt-BR"));
}

function renderOrderProductDropdown(matches, forceOpen=false){
  const dropdown=$("orderProductDropdown");
  const co=$("orderCompany").value;
  if(!co){
    dropdown.style.display="none";
    dropdown.innerHTML="";
    return;
  }
  if(!matches.length){
    dropdown.innerHTML=`<div class="product-option-empty">Nenhum produto encontrado para este filtro.</div>`;
    if(forceOpen || $("orderProductSearch").value.trim()) dropdown.style.display="block";
    return;
  }
  dropdown.innerHTML=matches.map(p=>{
    const active=p.id===selectedOrderProductId ? "active" : "";
    return `<div class="product-option-item ${active}" onmousedown="pickOrderProduct('${p.id}')">
      <div class="product-option-main">${esc(p.name)} <span class="type-badge">${esc(productCategory(p))}</span></div>
      <div class="product-option-sub">Saldo disponível: <strong>${fmt(availableForDraft(p))}</strong> ${esc(p.unit)} • Valor unit.: ${money(p.unitPrice)}</div>
    </div>`;
  }).join("");
  if(forceOpen){
    dropdown.style.display="block";
  }
}

function pickOrderProduct(productId){
  const p=productMap.get(productId);
  if(!p) return;
  selectedOrderProductId=p.id;
  $("orderProductSearch").value=`${p.name} [${productCategory(p)}]`;
  $("orderPrice").value=p.unitPrice;
  $("orderProductDropdown").style.display="none";
  updateOrderTotals();
}

function refreshOrderProducts(openDropdown=false){
  const co=$("orderCompany").value;
  const searchInput=$("orderProductSearch");
  const matches=getMatchingOrderProducts();

  $("orderProductMatchCount").textContent=matches.length;
  $("orderProductDatalist").innerHTML=matches
    .map(p=>`<option value="${esc(p.name)} [${esc(productCategory(p))}]"></option>`)
    .join("");

  if(!co){
    selectedOrderProductId="";
    searchInput.placeholder="Selecione primeiro a empresa";
    $("orderProductDropdown").style.display="none";
    updateOrderTotals();
    return;
  }

  searchInput.placeholder=matches.length
    ? "Digite o nome do produto ou clique na seta..."
    : "Nenhum produto encontrado";

  if(selectedOrderProductId && !matches.some(m=>m.id===selectedOrderProductId)){
    selectedOrderProductId="";
  }

  if(!selectedOrderProductId && matches.length===1 && searchInput.value.trim()){
    selectedOrderProductId=matches[0].id;
    $("orderPrice").value=matches[0].unitPrice;
  }else if(selectedOrderProductId){
    const p=productMap.get(selectedOrderProductId);
    if(p && !$("orderPrice").value) $("orderPrice").value=p.unitPrice;
  }

  renderOrderProductDropdown(matches, openDropdown);
  updateOrderTotals();
}

$("orderCompany").onchange=()=>{
  if(draftOrderItems.length && draftOrderItems[0].companyId !== $("orderCompany").value){
    if(!confirm("Trocar a empresa vai limpar os itens já adicionados nesta nota. Deseja continuar?")){
      $("orderCompany").value=draftOrderItems[0].companyId;
      return;
    }
    draftOrderItems=[];
    renderDraftOrderItems();
  }
  selectedOrderProductId="";
  $("orderProductSearch").value="";
  $("orderPrice").value="";
  refreshOrderProducts(false);
};

$("orderTypeFilter").onchange=()=>{
  refreshOrderProducts(Boolean($("orderCompany").value));
};

$("orderProductSearch").addEventListener("input",()=>{
  const val=normNoAccent($("orderProductSearch").value);
  if(selectedOrderProductId){
    const cur=productMap.get(selectedOrderProductId);
    const curLabel=cur ? normNoAccent(`${cur.name} [${productCategory(cur)}]`) : "";
    if(val!==curLabel){
      selectedOrderProductId="";
    }
  }
  if(!val){
    selectedOrderProductId="";
    $("orderPrice").value="";
  }
  refreshOrderProducts(Boolean($("orderCompany").value));
});

$("orderProductSearch").addEventListener("focus",()=>{
  if($("orderCompany").value){
    refreshOrderProducts(true);
  }
});

$("orderProductSearch").addEventListener("blur",()=>{
  setTimeout(()=>{
    const dd=$("orderProductDropdown");
    if(dd) dd.style.display="none";
  },160);
});

$("btnToggleProductList").onclick=()=>{
  if(!$("orderCompany").value){
    alert("Selecione primeiro uma empresa.");
    return;
  }
  const dd=$("orderProductDropdown");
  const isOpen=dd.style.display==="block";
  if(isOpen){
    dd.style.display="none";
  }else{
    refreshOrderProducts(true);
    $("orderProductSearch").focus();
  }
};

function resolveSelectedProduct(){
  if(selectedOrderProductId && productMap.has(selectedOrderProductId)){
    return productMap.get(selectedOrderProductId);
  }
  const rawVal=normNoAccent($("orderProductSearch").value);
  if(!rawVal) return null;
  const co=$("orderCompany").value;
  const candidates=db.products.filter(p=>p.companyId===co);
  const exact=candidates.find(p=>
    normNoAccent(p.name)===rawVal ||
    normNoAccent(`${p.name} [${productCategory(p)}]`)===rawVal
  );
  if(exact) return exact;
  const partial=candidates.filter(p=>normNoAccent(p.name).includes(rawVal));
  if(partial.length===1) return partial[0];
  return null;
}

function updateOrderTotals(){
  const itemSub=num($("orderQuantity").value)*num($("orderPrice").value);
  $("orderItemSubtotal").value=money(itemSub);
  const listTotal=draftOrderItems.reduce((s,it)=>s+num(it.quantity)*num(it.unitPrice),0);
  $("orderTotal").textContent=money(listTotal + itemSub);
}
["orderQuantity","orderPrice"].forEach(id=>$(id).oninput=updateOrderTotals);

function renderDraftOrderItems(){
  $("draftOrderItemsTable").innerHTML=draftOrderItems.map((it,idx)=>{
    const p=productMap.get(it.productId);
    return `<tr>
      <td><span class="type-badge">${esc(productCategory(p))}</span></td>
      <td><strong>${esc(productName(it.productId))}</strong></td>
      <td>${esc(p?.unit||"Unidade")}</td>
      <td>${fmt(it.quantity)}</td>
      <td>${money(it.unitPrice)}</td>
      <td><strong>${money(num(it.quantity)*num(it.unitPrice))}</strong></td>
      <td><button type="button" class="mini delete" onclick="removeDraftOrderItem(${idx})">Remover</button></td>
    </tr>`;
  }).join("");
  $("draftOrderItemsEmpty").style.display=draftOrderItems.length?"none":"block";
  $("draftItemsCount").textContent=`${draftOrderItems.length} ${draftOrderItems.length===1?"item adicionado na nota":"itens adicionados na nota"}`;
  updateOrderTotals();
}

function removeDraftOrderItem(index){
  draftOrderItems.splice(index,1);
  renderDraftOrderItems();
  refreshOrderProducts(false);
}

function tryAddCurrentItemToDraft(silentIfEmpty=false){
  if(!isAdmin()) return false;
  const p=resolveSelectedProduct();
  const qty=num($("orderQuantity").value);
  if(!p){
    if(!silentIfEmpty) alert("Digite ou escolha um produto válido da empresa selecionada.");
    return false;
  }
  if(qty<=0){
    if(!silentIfEmpty) alert("Informe uma quantidade maior que zero.");
    return false;
  }
  const avail=availableForDraft(p);
  if(qty>avail){
    alert(`Saldo insuficiente para "${p.name}". Saldo disponível: ${fmt(avail)} ${p.unit}.`);
    return false;
  }
  const unitPrice=$("orderPrice").value!=="" ? num($("orderPrice").value) : num(p.unitPrice);
  const existing=draftOrderItems.find(it=>it.productId===p.id && num(it.unitPrice)===unitPrice);
  if(existing){
    existing.quantity=num(existing.quantity)+qty;
  }else{
    draftOrderItems.push({
      companyId:p.companyId,
      productId:p.id,
      quantity:qty,
      unitPrice:unitPrice
    });
  }
  selectedOrderProductId="";
  $("orderProductSearch").value="";
  $("orderQuantity").value="";
  $("orderPrice").value="";
  $("orderItemSubtotal").value=money(0);
  $("orderProductDropdown").style.display="none";
  renderDraftOrderItems();
  refreshOrderProducts(false);
  return true;
}

$("btnAddOrderItem").onclick=()=>tryAddCurrentItemToDraft(false);

$("orderClearBtn").onclick=()=>{
  $("orderForm").reset();
  selectedOrderProductId="";
  $("orderProductSearch").value="";
  $("orderProductDropdown").style.display="none";
  draftOrderItems=[];
  renderDraftOrderItems();
  $("orderProductSearch").placeholder="Selecione primeiro a empresa";
  $("orderProductMatchCount").textContent="0";
  $("orderItemSubtotal").value=money(0);
  $("orderTotal").textContent=money(0);
};

$("orderForm").addEventListener("submit",async e=>{
  e.preventDefault();
  if(!isAdmin()) return;
  const co=$("orderCompany").value;
  const invoice=$("invoiceNumber").value.trim();
  const date=$("invoiceDate").value;
  const notes=$("orderNotes").value.trim();

  if(!co){alert("Selecione uma empresa.");return;}
  if(!invoice || !date){alert("Informe o número e a data da nota fiscal.");return;}

  if($("orderProductSearch").value.trim() || num($("orderQuantity").value)>0){
    const added=tryAddCurrentItemToDraft(false);
    if(!added) return;
  }

  if(!draftOrderItems.length){
    alert("Adicione pelo menos um produto à nota fiscal antes de registrar.");
    return;
  }

  for(const it of draftOrderItems){
    const p=productMap.get(it.productId);
    if(!p || num(it.quantity)>remaining(p)){
      alert(`Saldo insuficiente para o produto "${productName(it.productId)}". Revise os itens da nota.`);
      return;
    }
  }

  const batchGroupId=uid();
  for(const it of draftOrderItems){
    db.orders.push({
      id:uid(),
      invoiceGroupId:batchGroupId,
      companyId:it.companyId,
      productId:it.productId,
      invoice,
      date,
      quantity:num(it.quantity),
      unitPrice:num(it.unitPrice),
      notes
    });
  }

  draftOrderItems=[];
  selectedOrderProductId="";
  $("orderForm").reset();
  $("orderProductSearch").value="";
  $("orderProductDropdown").style.display="none";
  renderDraftOrderItems();
  $("orderProductSearch").placeholder="Selecione primeiro a empresa";
  $("orderProductMatchCount").textContent="0";
  $("orderItemSubtotal").value=money(0);
  $("orderTotal").textContent=money(0);
  await save();
  tab("history");
});

// ==========================================
// HISTÓRICO DE PEDIDOS (ORGANIZADO POR NOTAS DE PEDIDOS)
// ==========================================
function getFilteredInvoiceGroups(){
  const q=norm($("orderSearch").value);
  const co=$("historyCompanyFilter").value;
  const month=$("dateFilter").value;
  const tp=$("historyTypeFilter").value;
  const allGroups=getGroupedInvoices();
  const result=[];

  for(const g of allGroups){
    if(co && g.companyId!==co) continue;
    if(month && !String(g.date||"").startsWith(month)) continue;
    const coLabel=companyName(g.companyId);

    const matchingItems=g.items.filter(o=>{
      const p=productMap.get(o.productId);
      const pType=productCategory(p);
      const pName=productName(o.productId);
      if(tp && pType!==tp) return false;
      if(q){
        const hay=norm(g.invoice+" "+coLabel+" "+pName+" "+pType+" "+(g.notes||"")+" "+(o.notes||""));
        if(!hay.includes(q)) return false;
      }
      return true;
    });

    if(matchingItems.length>0){
      const shownItems=(q || tp) ? matchingItems : g.items;
      const shownTotal=shownItems.reduce((s,x)=>s+num(x.quantity)*num(x.unitPrice),0);
      result.push({
        ...g,
        items:shownItems,
        allItemsCount:g.items.length,
        shownTotal
      });
    }
  }
  return result;
}

function updateOrderBulkBar(){
  if(!isAdmin()){
    $("orderBulkBar").style.display="none";
    return;
  }
  const count=selectedInvoiceGroups.size;
  $("orderBulkBar").style.display=count?"flex":"none";
  $("orderSelectedCount").textContent=`${count} ${count===1?"nota selecionada":"notas selecionadas"}`;
}

function toggleSelectInvoiceGroup(groupKey,checked){
  if(!isAdmin()) return;
  if(checked) selectedInvoiceGroups.add(groupKey);
  else selectedInvoiceGroups.delete(groupKey);
  renderOrders();
}

function toggleCollapseInvoiceGroup(groupKey){
  if(collapsedInvoiceGroups.has(groupKey)) collapsedInvoiceGroups.delete(groupKey);
  else collapsedInvoiceGroups.add(groupKey);
  renderOrders();
}

$("btnExpandAllNotes").onclick=()=>{
  collapsedInvoiceGroups.clear();
  renderOrders();
};

$("btnCollapseAllNotes").onclick=()=>{
  getGroupedInvoices().forEach(g=>collapsedInvoiceGroups.add(g.groupKey));
  renderOrders();
};

$("btnCancelSelectOrders").onclick=()=>{
  selectedInvoiceGroups.clear();
  renderOrders();
};

$("btnBulkDeleteOrders").onclick=()=>{
  if(!isAdmin()) return;
  if(!selectedInvoiceGroups.size) return;
  const groupsToRemove=getGroupedInvoices().filter(g=>selectedInvoiceGroups.has(g.groupKey));
  const orderIdsToRemove=new Set(groupsToRemove.flatMap(g=>g.items.map(o=>o.id)));
  if(!orderIdsToRemove.size) return;

  if(confirm(`Excluir / estornar ${groupsToRemove.length} ${groupsToRemove.length===1?"nota selecionada":"notas selecionadas"} (${orderIdsToRemove.size} ${orderIdsToRemove.size===1?"item":"itens"})?\nAs quantidades serão devolvidas automaticamente ao saldo dos produtos.`)){
    db.orders=db.orders.filter(o=>!orderIdsToRemove.has(o.id));
    selectedInvoiceGroups.clear();
    save();
  }
};

function renderOrders(){
  const groups=getFilteredInvoiceGroups();
  const admin=isAdmin();
  $("invoiceHistoryContainer").innerHTML=groups.map(g=>{
    const isSelected=admin && selectedInvoiceGroups.has(g.groupKey);
    const isCollapsed=collapsedInvoiceGroups.has(g.groupKey);
    const dateFmt=g.date ? g.date.split("-").reverse().join("/") : "—";

    const itemsRows=g.items.map(o=>{
      const p=productMap.get(o.productId);
      const subVal=num(o.quantity)*num(o.unitPrice);
      return `<tr>
        <td><span class="type-badge">${esc(productCategory(p))}</span></td>
        <td><strong>${esc(productName(o.productId))}</strong></td>
        <td>${esc(p?.unit||"Unidade")}</td>
        <td>${fmt(o.quantity)}</td>
        <td>${money(o.unitPrice)}</td>
        <td><strong>${money(subVal)}</strong></td>
        ${admin?`<td><button type="button" class="mini delete" onclick="deleteOrder('${o.id}')">Estornar item</button></td>`:""}
      </tr>`;
    }).join("");

    return `<article class="invoice-card ${isSelected?"row-selected":""}">
      <div class="invoice-card-header">
        <div class="invoice-card-left">
          ${admin?`<input type="checkbox" ${isSelected?"checked":""} onchange="toggleSelectInvoiceGroup('${esc(g.groupKey)}',this.checked)" title="Selecionar nota">`:""}
          <button type="button" class="btn btn-light" style="padding:5px 9px;" onclick="toggleCollapseInvoiceGroup('${esc(g.groupKey)}')">${isCollapsed?"+ Itens":"− Itens"}</button>
          <div>
            <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
              <h3 class="invoice-title">Nota Fiscal Nº ${esc(g.invoice)}</h3>
              <span class="invoice-meta">• ${esc(companyName(g.companyId))} • Data: <strong>${esc(dateFmt)}</strong> • ${g.items.length} ${g.items.length===1?"produto":"produtos"}</span>
            </div>
            ${g.notes?`<div class="invoice-notes-line">Obs.: ${esc(g.notes)}</div>`:""}
          </div>
        </div>
        <div class="invoice-card-right">
          <span class="invoice-total-pill">Total da nota: <strong>${money(g.shownTotal)}</strong></span>
          ${admin?`<button type="button" class="mini delete" onclick="deleteInvoiceGroup('${esc(g.groupKey)}')">Estornar nota</button>`:""}
        </div>
      </div>
      <div class="table-wrap" style="display:${isCollapsed?"none":"block"};">
        <table class="mini-table">
          <thead>
            <tr>
              <th>Tipo</th>
              <th>Produto</th>
              <th>Unidade</th>
              <th>Quantidade</th>
              <th>Valor unitário</th>
              <th>Subtotal</th>
              ${admin?`<th>Ação</th>`:""}
            </tr>
          </thead>
          <tbody>${itemsRows}</tbody>
        </table>
      </div>
    </article>`;
  }).join("");

  $("orderEmpty").style.display=groups.length?"none":"block";
  updateOrderBulkBar();
}
$("orderSearch").oninput=renderOrders;
$("historyCompanyFilter").onchange=renderOrders;
$("dateFilter").onchange=renderOrders;
$("historyTypeFilter").onchange=renderOrders;

function deleteOrder(id){
  if(!isAdmin()) return;
  const o=db.orders.find(x=>x.id===id);
  if(o&&confirm(`Estornar o item "${productName(o.productId)}" da nota ${o.invoice}? A quantidade ${fmt(o.quantity)} será devolvida ao saldo do produto.`)){
    db.orders=db.orders.filter(x=>x.id!==id);
    save();
  }
}

function deleteInvoiceGroup(groupKey){
  if(!isAdmin()) return;
  const g=getGroupedInvoices().find(x=>x.groupKey===groupKey);
  if(!g) return;
  if(confirm(`Estornar toda a Nota Fiscal Nº ${g.invoice} (${g.items.length} ${g.items.length===1?"item":"itens"})? As quantidades serão devolvidas ao saldo dos produtos.`)){
    const idsSet=new Set(g.items.map(o=>o.id));
    selectedInvoiceGroups.delete(groupKey);
    db.orders=db.orders.filter(o=>!idsSet.has(o.id));
    save();
  }
}

// ==========================================
// VISÃO GRÁFICA (CHARTS + RESUMO EXECUTIVO)
// ==========================================
const chartInstances={};

function renderAnalytics(){
  if(!window.Chart) return;
  const selectedType=$("analyticsTypeFilter").value;
  const filteredProds=db.products.filter(p=>!selectedType || productCategory(p)===selectedType);

  let initVal=0, usedVal=0, remVal=0, lowStockCount=0, okStockCount=0;
  const byCompany=new Map();
  const byType=new Map(PRODUCT_TYPES.map(t=>[t,{count:0,initVal:0,usedVal:0,remVal:0,lowCount:0}]));

  for(const p of filteredProds){
    const uQty=used(p);
    const rQty=remaining(p);
    const pInitVal=num(p.initialBalance)*num(p.unitPrice);
    const pUsedVal=uQty*num(p.unitPrice);
    const pRemVal=Math.max(0,rQty)*num(p.unitPrice);
    const isLow=rQty<=num(p.minimum);

    initVal+=pInitVal;
    usedVal+=pUsedVal;
    remVal+=pRemVal;
    if(isLow){lowStockCount++;}else{okStockCount++;}

    const cName=companyName(p.companyId);
    const cAcc=byCompany.get(cName)||{remVal:0,usedVal:0};
    cAcc.remVal+=pRemVal;
    cAcc.usedVal+=pUsedVal;
    byCompany.set(cName,cAcc);

    const tName=productCategory(p);
    const tAcc=byType.get(tName)||{count:0,initVal:0,usedVal:0,remVal:0,lowCount:0};
    tAcc.count+=1;
    tAcc.initVal+=pInitVal;
    tAcc.usedVal+=pUsedVal;
    tAcc.remVal+=pRemVal;
    if(isLow) tAcc.lowCount+=1;
    byType.set(tName,tAcc);
  }

  $("kpiInitialValue").textContent=money(initVal);
  $("kpiUsedValue").textContent=money(usedVal);
  $("kpiRemainingValue").textContent=money(remVal);
  $("kpiLowStockCount").textContent=lowStockCount;

  const typesToShow=selectedType ? [selectedType] : PRODUCT_TYPES;
  $("analyticsTypeSummaryTable").innerHTML=typesToShow.map(t=>{
    const d=byType.get(t)||{count:0,initVal:0,usedVal:0,remVal:0,lowCount:0};
    return `<tr>
      <td><span class="type-badge">${esc(t)}</span></td>
      <td><strong>${d.count}</strong></td>
      <td>${money(d.initVal)}</td>
      <td>${money(d.usedVal)}</td>
      <td><strong>${money(d.remVal)}</strong></td>
      <td>${d.lowCount>0?`<span class="pill low">${d.lowCount}</span>`:`<span class="pill ok">0</span>`}</td>
    </tr>`;
  }).join("");

  function upsertChart(key, canvasId, config){
    if(chartInstances[key]){
      chartInstances[key].destroy();
    }
    const ctx=$(canvasId);
    if(!ctx) return;
    chartInstances[key]=new Chart(ctx, config);
  }

  const sortedCompanies=[...byCompany.entries()]
    .sort((a,b)=>(b[1].remVal+b[1].usedVal)-(a[1].remVal+a[1].usedVal))
    .slice(0,10);

  upsertChart("byCompany","chartByCompany",{
    type:"bar",
    data:{
      labels:sortedCompanies.map(([name])=>name),
      datasets:[
        {label:"Saldo Restante (R$)",data:sortedCompanies.map(([,v])=>Number(v.remVal.toFixed(2))),backgroundColor:"#51427a",borderRadius:5},
        {label:"Valor Já Pedido (R$)",data:sortedCompanies.map(([,v])=>Number(v.usedVal.toFixed(2))),backgroundColor:"#c9e83b",borderRadius:5}
      ]
    },
    options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:"top"}}}
  });

  upsertChart("byType","chartByType",{
    type:"bar",
    data:{
      labels:typesToShow,
      datasets:[
        {label:"Saldo Restante (R$)",data:typesToShow.map(t=>Number((byType.get(t)?.remVal||0).toFixed(2))),backgroundColor:"#6b5a9b",borderRadius:5}
      ]
    },
    options:{responsive:true,maintainAspectRatio:false,indexAxis:"y",plugins:{legend:{display:false}}}
  });

  upsertChart("countByType","chartCountByType",{
    type:"doughnut",
    data:{
      labels:typesToShow,
      datasets:[
        {data:typesToShow.map(t=>byType.get(t)?.count||0),backgroundColor:["#51427a","#7c69b5","#9e8fd0","#c9e83b","#3d742c","#2b6cb0"]}
      ]
    },
    options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:"right"}}}
  });

  upsertChart("stockStatus","chartStockStatus",{
    type:"pie",
    data:{
      labels:["Disponível (acima do mínimo)","Saldo baixo / no mínimo"],
      datasets:[
        {data:[okStockCount,lowStockCount],backgroundColor:["#3d742c","#d92d20"]}
      ]
    },
    options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:"bottom"}}}
  });
}

$("analyticsTypeFilter").onchange=renderAnalytics;

function renderAll(){
  rebuildIndexes();
  refreshSelects();
  renderCompanies();
  renderProducts();
  renderOrders();
  renderStats();
  refreshOrderProducts(false);
  if($("spreadsheet")?.classList.contains("active")) renderSpreadsheet();
  if($("analytics")?.classList.contains("active")) renderAnalytics();
}

// ==========================================
// EXPORTAR CÓPIA AVULSA / IMPORTAR EXCEL COMPLETO
// ==========================================
function exportExcel(){
  if(!window.XLSX){alert("A biblioteca Excel precisa de internet para carregar.");return;}
  const wb=buildWorkbookFromDB();
  XLSX.writeFile(wb,"controle_pedidos_saude_completo.xlsx");
}

function importExcel(file){
  if(!isAdmin()){
    alert("Apenas o usuário admin pode importar planilhas para alterar os dados do sistema.");
    return;
  }
  if(!window.XLSX){alert("A biblioteca Excel precisa de internet para carregar.");return;}
  const reader=new FileReader();reader.onload=async e=>{try{
    const wb=XLSX.read(e.target.result,{type:"array"});
    const hasFullStructure=wb.SheetNames.includes("Empresas") && wb.SheetNames.includes("Produtos") && wb.SheetNames.includes("Pedidos");

    if(hasFullStructure && confirm("Este arquivo contém a estrutura completa (Empresas, Produtos e Pedidos).\nDeseja substituir os dados atuais pelos desta planilha? (Clique em Cancelar para apenas mesclar novos produtos)")){
      db=parseWorkbookToDB(wb);
      await save();
      alert(`Banco de dados carregado: ${db.companies.length} empresas, ${db.products.length} produtos e ${db.orders.length} itens de pedidos.`);
      return;
    }

    const ws=wb.Sheets[wb.SheetNames.includes("Produtos")?"Produtos":wb.SheetNames[0]];
    const rows=XLSX.utils.sheet_to_json(ws,{defval:""});
    if(!rows.length){alert("A planilha não possui linhas.");return;}
    const newCompanies=[],newProducts=[];
    const existingProdKeys=new Set(db.products.map(p=>`${p.companyId}::${norm(p.name)}`));
    let skippedDup=0;
    rows.forEach(r=>{
      const co=String(r.Empresa||"").trim().replace(/\s+/g," ");
      const name=String(r.Produto||"").trim().replace(/\s+/g," ");
      if(!co||!name)return;
      let c=db.companies.find(x=>norm(x.name)===norm(co))||newCompanies.find(x=>norm(x.name)===norm(co));
      if(!c){c={id:uid(),name:co,cnpj:"",contact:"",notes:""};newCompanies.push(c);}
      const key=`${c.id}::${norm(name)}`;
      if(existingProdKeys.has(key)){skippedDup++;return;}
      existingProdKeys.add(key);
      const rawType=r.Tipo||r.Categoria||r["Tipo de produto"]||"";
      newProducts.push({id:uid(),companyId:c.id,productType:normalizeProductType(rawType),name,unit:r.Unidade||"Unidade",initialBalance:num(r["Saldo inicial"]??r["Saldo disponível"]),unitPrice:num(r["Valor unitário"]??r["Valor unitário (R$)"]),minimum:num(r["Saldo mínimo"]),notes:String(r.Observações||"")});
    });
    if(!newProducts.length){alert(skippedDup?"Todos os produtos da planilha já estavam cadastrados.":"Não encontrei linhas com Empresa e Produto.");return;}
    db.companies.push(...newCompanies);db.products.push(...newProducts);await save();
    alert(`Importados ${newProducts.length} produtos.${skippedDup?` (${skippedDup} duplicados ignorados).`:""}`);
  }catch(err){alert("Não foi possível ler essa planilha.");}};reader.readAsArrayBuffer(file);
}

$("exportBtn").onclick=exportExcel;
$("importBtn").onclick=()=>$("fileInput").click();
$("fileInput").onchange=e=>{if(e.target.files[0])importExcel(e.target.files[0]);e.target.value="";};

initTypeSelects();
renderDraftOrderItems();
const initialSession=getSavedSession();
if(initialSession){
  showAppScreen(initialSession);
}else{
  showLoginScreen();
}
