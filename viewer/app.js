// ---------- OUTLAWS · M365 Lake viewer ----------
const state = {
  accounts: [], accountId: null, source: null, folderId: null,
  itemId: null, items: [], query: "", searchAll: false,
  sort: "new", offset: 0, limit: 200, hasMore: false,
  sfTrail: [],   // records left behind by following a link, for "Back to <name>"
};

// Inline line-icons (feather-ish), stroke uses currentColor.
const I = (p) => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${p}</svg>`;
const ICONS = {
  search: I(`<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3"/>`),
  "chevron-left": I(`<path d="m15 18-6-6 6-6"/>`),
  refresh: I(`<path d="M3 12a9 9 0 0 1 15-6.7L21 8"/><path d="M21 3v5h-5"/><path d="M21 12a9 9 0 0 1-15 6.7L3 16"/><path d="M3 21v-5h5"/>`),
  folder: I(`<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2Z"/>`),
  paperclip: I(`<path d="M21 11.5 12 20a5 5 0 0 1-7-7l9-9a3.5 3.5 0 0 1 5 5l-9 9a1.8 1.8 0 0 1-2.5-2.5l8-8"/>`),
  check: I(`<path d="M20 6 9 17l-5-5"/>`),
  copy: I(`<rect x="9" y="9" width="12" height="12" rx="2"/><path d="M5 15V5a2 2 0 0 1 2-2h10"/>`),
  external: I(`<path d="M15 3h6v6"/><path d="M10 14 21 3"/><path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"/>`),
  inbox: I(`<path d="M22 12h-6l-2 3h-4l-2-3H2"/><path d="M5 5h14l3 7v6a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1v-6Z"/>`),
  // sources
  outlook: I(`<rect x="2" y="4" width="20" height="16" rx="2"/><path d="m2 7 10 6 10-6"/>`),
  onedrive: I(`<path d="M7 18a4 4 0 0 1 .5-8 5.5 5.5 0 0 1 10.6 1.4A3.6 3.6 0 0 1 18 18Z"/>`),
  teams_chat: I(`<path d="M21 12a8 8 0 0 1-11.5 7.2L3 21l1.8-6.5A8 8 0 1 1 21 12Z"/>`),
  contacts: I(`<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="8" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.9"/><path d="M16 4a4 4 0 0 1 0 7.8"/>`),
  calendar: I(`<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/>`),
  lists: I(`<path d="M8 6h13M8 12h13M8 18h13"/><path d="M3 6h.01M3 12h.01M3 18h.01"/>`),
  todo: I(`<path d="M9 11l3 3L22 4"/><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/>`),
  copilot: I(`<path d="M12 3v4M12 17v4M3 12h4M17 12h4M6 6l2.5 2.5M15.5 15.5 18 18M18 6l-2.5 2.5M8.5 15.5 6 18"/><circle cx="12" cy="12" r="3"/>`),
  onenote: I(`<path d="M5 3h12l4 4v14a1 1 0 0 1-1 1H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z"/><path d="M17 3v4h4"/><path d="M8 8v8l4-5v5"/>`),
  notebook: I(`<path d="M5 3h12l4 4v14a1 1 0 0 1-1 1H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2Z"/><path d="M17 3v4h4"/><path d="M8 8v8l4-5v5"/>`),
  sharepoint: I(`<circle cx="18" cy="5" r="3"/><circle cx="6" cy="12" r="3"/><circle cx="18" cy="19" r="3"/><path d="M8.6 13.5l6.8 4M15.4 6.5l-6.8 4"/>`),
  teams_channels: I(`<path d="M4 9h16M4 15h16M10 3 8 21M16 3l-2 18"/>`),
  salesforce: I(`<path d="M9.5 17a4 4 0 0 1-.6-7.95 5 5 0 0 1 9.3-1.2A3.5 3.5 0 0 1 18 17Z"/><path d="M7 20h10"/>`),
  forms: I(`<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8Z"/><path d="M14 2v6h6M9 13h6M9 17h3"/>`),
  bookings: I(`<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/><path d="m9 16 2 2 4-4"/>`),
  planner: I(`<rect x="3" y="3" width="18" height="18" rx="2"/><path d="M7 7h4v10H7zM13 7h4v6h-4z"/>`),
  // file types — each a distinct glyph (color comes from a .fi-* class)
  file: I(`<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8Z"/><path d="M14 2v6h6"/>`),
  fileText: I(`<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8Z"/><path d="M14 2v6h6M8 13h8M8 16h8M8 10h2"/>`),
  fileDoc: I(`<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8Z"/><path d="M14 2v6h6M8 13h8M8 16h8M8 10h2"/>`),
  fileSheet: I(`<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 9.5h18M3 14.5h18M9 4v16M15 4v16"/>`),
  fileSlides: I(`<rect x="3" y="4" width="18" height="13" rx="2"/><path d="M12 17v3M8.5 20h7"/><path d="M6.8 12l3-3 2 2 4.4-4.4"/>`),
  filePdf: I(`<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8Z"/><path d="M14 2v6h6"/><rect x="7" y="12.5" width="10" height="5.2" rx="1"/>`),
  fileImage: I(`<rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="8.5" cy="9.5" r="1.7"/><path d="m4 18 5-5 3 3 2-2 6 6"/>`),
  fileZip: I(`<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8Z"/><path d="M14 2v6h6"/><path d="M10.5 3h1.5M12 5h1.5M10.5 7h1.5M12 9h1.5M10.5 11h3v3a1.5 1.5 0 0 1-3 0Z"/>`),
  event: I(`<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/><circle cx="12" cy="15" r="2.3"/>`),
  message: I(`<path d="M21 12a8 8 0 0 1-11.5 7.2L3 21l1.8-6.5A8 8 0 1 1 21 12Z"/>`),
  user: I(`<circle cx="12" cy="8" r="4"/><path d="M4 21a8 8 0 0 1 16 0"/>`),
};
// ext -> [icon key, color class]
const EXT_META = {
  pdf:["filePdf","fi-pdf"], doc:["fileDoc","fi-doc"], docx:["fileDoc","fi-doc"], rtf:["fileDoc","fi-doc"], odt:["fileDoc","fi-doc"],
  xls:["fileSheet","fi-xls"], xlsx:["fileSheet","fi-xls"], xlsm:["fileSheet","fi-xls"], csv:["fileSheet","fi-xls"], tsv:["fileSheet","fi-xls"],
  ppt:["fileSlides","fi-ppt"], pptx:["fileSlides","fi-ppt"],
  png:["fileImage","fi-img"], jpg:["fileImage","fi-img"], jpeg:["fileImage","fi-img"], gif:["fileImage","fi-img"], webp:["fileImage","fi-img"], svg:["fileImage","fi-img"], bmp:["fileImage","fi-img"], heic:["fileImage","fi-img"],
  zip:["fileZip","fi-zip"], rar:["fileZip","fi-zip"], "7z":["fileZip","fi-zip"], tar:["fileZip","fi-zip"], gz:["fileZip","fi-zip"],
  txt:["fileText","fi-txt"], md:["fileText","fi-txt"], json:["fileText","fi-txt"], log:["fileText","fi-txt"],
};
function fileMeta(name){ const m=/\.([a-z0-9]+)\s*$/i.exec(name||""); return EXT_META[(m?m[1]:"").toLowerCase()] || ["file","fi-gen"]; }
// colored, wrapped file icon (<span class="fi fi-xxx">svg</span>)
function fileTag(name){ const [k,cls]=fileMeta(name); return `<span class="fi ${cls}">${ICONS[k]}</span>`; }
// Leading icon for an item row, by source / type / filename.
function itemIcon(it){
  const s = it.source || state.source;
  if (s==="onedrive" || s==="lists") return fileTag(it.subject);
  if (s==="outlook") return ICONS.mail || ICONS.outlook;
  if (s==="copilot") return ICONS.copilot;
  if (s==="todo") return (it.raw_meta && it.raw_meta.completed) ? ICONS.check : ICONS.todo;
  if (s==="calendar") return ICONS.event;
  if (s==="teams_chat") return ICONS.message;
  if (s==="contacts") return ICONS.user;
  if (s==="onenote") return ICONS.notebook;
  return srcIcon(s);
}
const SOURCE_META = {
  outlook:{l:"Outlook",i:"outlook"}, onedrive:{l:"OneDrive",i:"onedrive"},
  teams_chat:{l:"Teams chat",i:"teams_chat"}, contacts:{l:"Contacts",i:"contacts"},
  calendar:{l:"Calendar",i:"calendar"}, lists:{l:"Lists",i:"lists"},
  todo:{l:"To Do",i:"todo"}, copilot:{l:"Copilot",i:"copilot"},
  onenote:{l:"OneNote",i:"onenote"},
  sharepoint:{l:"SharePoint",i:"sharepoint"}, teams_channels:{l:"Teams channels",i:"teams_channels"},
  salesforce:{l:"Salesforce",i:"salesforce"},
  forms:{l:"Forms",i:"forms"}, bookings:{l:"Bookings",i:"bookings"}, planner:{l:"Planner",i:"planner"},
};
const ORDER = ["outlook","onedrive","teams_chat","contacts","calendar","lists","todo","copilot","onenote","sharepoint","teams_channels","salesforce","forms","bookings","planner"];

const $ = (s) => document.querySelector(s);
const el = (tag, cls, html) => { const e = document.createElement(tag); if (cls) e.className = cls; if (html != null) e.innerHTML = html; return e; };
const esc = (s) => String(s ?? "").replace(/[&<>"']/g, c => ({ "&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;" }[c]));
const srcLabel = (s) => (SOURCE_META[s]?.l) || s;
const srcIcon = (s) => ICONS[SOURCE_META[s]?.i] || ICONS.folder;

function fmt(ts){ if(!ts) return ""; const d=new Date(ts); if(isNaN(d.getTime())) return String(ts);
  return d.toLocaleString([], {dateStyle:"medium",timeStyle:"short"}); }
function fmtShort(ts){ if(!ts) return ""; const d=new Date(ts);
  if(isNaN(d.getTime())) return String(ts).length>12 ? String(ts).slice(0,12) : String(ts);
  const n=new Date();
  return d.toDateString()===n.toDateString() ? d.toLocaleTimeString([],{hour:"2-digit",minute:"2-digit"}) : d.toLocaleDateString([],{month:"short",day:"numeric"}); }
function humanBytes(n){ if(!n) return ""; const u=["B","KB","MB","GB"]; let i=0; while(n>=1024&&i<u.length-1){n/=1024;i++;} return `${n.toFixed(n>=100||i===0?0:1)} ${u[i]}`; }
function setIcons(root=document){ root.querySelectorAll("[data-icon]").forEach(e=>{ if(!e.dataset.done){ e.innerHTML=ICONS[e.dataset.icon]||""; e.dataset.done="1"; } }); }
function debounce(fn,ms){ let t; return (...a)=>{ clearTimeout(t); t=setTimeout(()=>fn(...a),ms); }; }

async function api(path, params){
  const url = new URL(path, location.origin);
  if (params) for (const [k,v] of Object.entries(params)) if (v!=null && v!=="") url.searchParams.set(k,v);
  const r = await fetch(url, { headers:{Accept:"application/json"} });
  if (!r.ok) throw new Error(`${path} -> ${r.status}`);
  return r.json();
}

// A browser can hold an index.html from before the no-store headers existed,
// and then quietly runs an old app.js for ever. Ask the server which build it
// has; if it is not this one, reload once, and if that does not take, say so
// rather than letting the user chase a bug that was fixed days ago.
const BUILD = (() => {
  try { return new URL(import.meta.url).searchParams.get("v") || "0"; }
  catch (e) { return "0"; }
})();
(async () => {
  try {
    const r = await fetch("/version", { cache: "no-store" });
    const v = String((await r.json()).v);
    const stamp = document.getElementById("build-stamp");
    if (stamp) stamp.textContent = "build " + v;
    if (v === BUILD || v === "0") return;
    const key = "m365-reloaded-for-" + v;
    if (!sessionStorage.getItem(key)){
      sessionStorage.setItem(key, "1");
      location.reload();
      return;
    }
    showFatal("Stale page", `your browser is running build ${BUILD}, the server has ${v}. `
      + `A reload did not pick it up - clear this site's cache.`);
  } catch (e) { /* server not reachable; the panes report that themselves */ }
})();

// An uncaught error anywhere used to vanish into the console, leaving a blank
// pane and no way to tell a bug from an empty result. Put it on the page.
function showFatal(what, err){
  const msg = (err && (err.stack || err.message)) || String(err);
  let bar = document.getElementById("fatal");
  if (!bar){ bar = document.createElement("div"); bar.id = "fatal"; document.body.appendChild(bar); }
  bar.textContent = what + ": " + msg;
  bar.style.display = "block";
}
window.addEventListener("error", e => showFatal("Script error", e.error || e.message));
window.addEventListener("unhandledrejection", e => showFatal("Unhandled promise", e.reason));

// ---------- Accounts ----------
async function loadAccounts(initial=false){
  const { accounts } = await api("/accounts");
  state.accounts = accounts;
  const sel = $("#account-select");
  const prev = sel.value;
  sel.innerHTML = "";
  for (const a of accounts){
    const o = el("option"); o.value = a.account_id; o.textContent = `${a.display_name} · ${a.item_count}`; sel.appendChild(o);
  }
  if (!accounts.length){
    $("#source-tabs").innerHTML = "";
    $("#folders").innerHTML = "";
    $("#items").innerHTML = `<div class="empty">No companies yet. Run <code>m365-lake login &lt;company&gt;</code> then <code>m365-lake scrape &lt;company&gt;</code>.</div>`;
    $("#reading").innerHTML = "";
    return;
  }
  if (!state.accountId || !accounts.find(a=>a.account_id===state.accountId)) state.accountId = accounts[0].account_id;
  sel.value = state.accountId;
  if (initial || prev !== state.accountId){
    // Open the first source that has items so the panes aren't empty on load.
    const sources = curAcct()?.sources || {};
    state.source = ORDER.find(s => (sources[s]||0) > 0) || null;
    state.folderId = null; state.itemId = null; state.offset = 0;
    renderSourceTabs();
    renderDashboard();              // overview shown in the reading pane until an item is picked
    if (state.source) await loadFolders();
    else $("#items").innerHTML = `<div class="empty">No items yet — run <code>m365-lake scrape ${esc(state.accountId)}</code>.</div>`;
  } else {
    renderSourceTabs();
  }
}

function curAcct(){ return state.accounts.find(a=>a.account_id===state.accountId); }

function renderSourceTabs(){
  const sources = curAcct()?.sources || {};
  const nav = $("#source-tabs"); nav.innerHTML = "";
  for (const s of ORDER){
    const count = sources[s] || 0;
    if (count===0 && !["outlook","onedrive","teams_chat","calendar","todo","copilot","lists","contacts"].includes(s)) continue;
    const btn = el("button");
    btn.innerHTML = `${srcIcon(s)}<span>${srcLabel(s)}</span><span class="count">${count}</span>`;
    if (state.source===s) btn.classList.add("active");
    btn.disabled = count===0;
    btn.onclick = () => { state.source=s; state.folderId=null; state.itemId=null; state.offset=0; state.query=$("#search").value.trim(); renderSourceTabs(); renderDashboard(); loadFolders(); };
    nav.appendChild(btn);
  }
}

// ---------- Folders ----------
async function loadFolders(){
  if (!state.accountId || !state.source){ $("#folders").innerHTML=""; return; }
  const { folders } = await api("/folders", { account_id:state.accountId, source:state.source });
  const box = $("#folders"); box.innerHTML = "";
  if (isSf()){ renderSfTabs(box, folders); await loadItems(); return; }
  box.appendChild(el("div","f-head",`${srcLabel(state.source)} folders`));
  const mk = (id, name, path, count, active, iconSvg) => {
    const d = el("div","folder"+(active?" active":""));
    d.innerHTML = `<span class="f-ico">${iconSvg||ICONS.folder}</span><span class="f-name" title="${esc(path||name)}">${esc(name)}</span>${count!=null?`<span class="f-count">${count}</span>`:""}`;
    d.onclick = () => { state.folderId=id; state.itemId=null; state.offset=0; loadFolders(); loadItems(); };
    return d;
  };
  box.appendChild(mk(null,"All items","entire source",null,!state.folderId, ICONS.inbox));
  for (const f of folders) box.appendChild(mk(f.folder_id, f.name, f.full_path, f.item_count||0, state.folderId===f.folder_id, ICONS.folder));
  await loadItems();
}

// ---------- Items ----------
async function fetchItems(){
  if (state.searchAll && state.query){
    const sources = Object.keys(curAcct()?.sources||{}).filter(s=>(curAcct().sources[s]||0)>0);
    const batches = await Promise.all(sources.map(s =>
      api("/items",{account_id:state.accountId,source:s,q:state.query,limit:60})
        .then(r=>r.items.map(it=>({...it,source:s}))).catch(()=>[])));
    let merged = batches.flat();
    merged.sort((a,b)=>(b.received_at||"").localeCompare(a.received_at||""));
    state.hasMore = false;
    return merged;
  }
  const r = await api("/items",{ account_id:state.accountId, source:state.source,
    folder_id:state.folderId||"", q:state.query||"", limit:state.limit, offset:state.offset });
  state.hasMore = r.items.length >= state.limit;
  return r.items;
}

async function loadItems(append=false){
  if (!state.accountId || (!state.source && !state.searchAll)) return;
  const box = $("#items");
  syncSfMode(false);          // same reason: the list is hidden while a record is open
  if (!append) box.innerHTML = `<div class="loading">Loading…</div>`;
  let items;
  try { items = await fetchItems(); }
  catch(e){ box.innerHTML = `<div class="empty">Error: ${esc(e.message)}</div>`; return; }

  if (append) state.items = state.items.concat(items);
  else state.items = items;

  if (state.sort==="old") state.items.sort((a,b)=>(a.received_at||"").localeCompare(b.received_at||""));
  else if (state.sort==="az") state.items.sort((a,b)=>(a.subject||"").localeCompare(b.subject||""));

  syncSfMode(false);
  box.innerHTML = "";
  const head = el("div","list-head");
  const scope = state.searchAll && state.query ? "all sources" : srcLabel(state.source);
  head.innerHTML = `<span>${state.items.length} item${state.items.length===1?"":"s"} · ${esc(scope)}</span>`;
  const sort = el("button","sort"); sort.textContent = {new:"Newest",old:"Oldest",az:"A–Z"}[state.sort];
  sort.onclick = () => { state.sort = state.sort==="new"?"old":state.sort==="old"?"az":"new"; loadItems(); };
  head.appendChild(sort); box.appendChild(head);

  if (!state.items.length){ box.appendChild(el("div","empty","No items.")); return; }

  if (isSf()) box.appendChild(renderSfTable(state.items));
  else for (const it of state.items) box.appendChild(renderItemRow(it));

  if (state.hasMore && !state.searchAll){
    const more = el("div","load-more",`Load more…`);
    more.onclick = () => { state.offset += state.limit; loadItems(true); };
    box.appendChild(more);
  }
}

function renderItemRow(it){
  const meta = it.raw_meta || {};
  const done = it.item_type==="todo_task" && meta.completed;
  const d = el("div","item"+(state.itemId===it.item_id?" active":"")+(done?" done":""));
  const showSrc = state.searchAll && state.query;
  const subj = it.subject || "(no subject)";
  const who = it.sender_name || it.sender_address || "";
  d.innerHTML = `
    <span class="lead">${itemIcon(it)}</span>
    <div class="content">
      <div class="row1"><span class="subject">${esc(subj)}</span><span class="when">${esc(fmtShort(it.received_at))}</span></div>
      <div class="meta">
        ${showSrc?`<span class="pill">${srcIcon(it.source)}${esc(srcLabel(it.source))}</span>`:""}
        ${who?`<span>${esc(who)}</span>`:""}
        ${it.has_attachments?`<span class="pill" data-icon="paperclip" title="has attachments"></span>`:""}
      </div>
      ${it.snippet?`<div class="snippet">${it.snippet}</div>`:""}
    </div>`;
  d.onclick = () => {
    state.itemId = it.item_id; if (showSrc) state.source = it.source;
    document.querySelectorAll("#items .item.active").forEach(n=>n.classList.remove("active"));
    d.classList.add("active");
    loadItem(it.source||state.source, it.item_id);
  };
  setIcons(d);
  return d;
}

// ---------- Reading pane ----------
async function loadItem(source, itemId){
  const box = $("#reading");
  // Show the pane BEFORE writing anything into it. In Salesforce mode the
  // reading pane is display:none until sf-open, so every early return below
  // painted its message into a hidden element: a blank screen, no error on the
  // page and nothing in the console either, because the throw was caught.
  syncSfMode(true);
  box.innerHTML = `<div class="loading">Loading…</div>`;
  let item;
  try { ({ item } = await api("/item",{ account_id:state.accountId, source, item_id:itemId })); }
  catch(e){ box.innerHTML = `<div class="empty">Error: ${esc(e.message)}</div>`; return; }
  if (!item){
    box.innerHTML = `<div class="pane-pad"><div class="empty">That record is not in the lake
      (source <code>${esc(source)}</code>, id <code>${esc(itemId)}</code>).</div></div>`;
    return;
  }
  box.innerHTML = "";
  // A throw in a renderer used to leave the pane blank with nothing in the UI
  // to say why - the error only reached the console. Show it instead.
  try {
    box.appendChild(renderItem(item, source));
  } catch (err) {
    console.error("render failed", err);
    box.innerHTML = `<div class="pane-pad"><div class="empty">Could not render this record:
      <br><code>${esc(err && err.message || String(err))}</code></div></div>`;
  }
  syncSfMode(true);
  setIcons(box);
  // re-mark the row active
  document.querySelectorAll("#items .item").forEach(n=>n.classList.remove("active"));
  const rows = [...document.querySelectorAll("#items .item")];
  const idx = state.items.findIndex(x=>x.item_id===itemId);
  if (idx>=0 && rows[idx]) rows[idx].classList.add("active");
}

function renderItem(item, source){
  if (source === "salesforce") return renderSfRecord(item, source);
  const meta = item.raw_meta || {};
  const wrap = el("div","pane-pad");
  const title = item.subject || "(no subject)";
  wrap.appendChild(el("h1", null, esc(title)));

  // meta line
  const bits = [];
  bits.push(`<span><span class="k">Source</span> <b>${esc(srcLabel(source))}</b></span>`);
  if (item.sender_name || item.sender_address) bits.push(`<span><span class="k">From</span> <b>${esc(item.sender_name||item.sender_address)}</b></span>`);
  if (item.received_at) bits.push(`<span><span class="k">When</span> <b>${esc(fmt(item.received_at))}</b></span>`);
  if (meta.list) bits.push(`<span><span class="k">List</span> <b>${esc(meta.list)}</b></span>`);
  if (source==="todo") bits.push(`<span><span class="k">Status</span> <b>${meta.completed?"✓ Completed":"Open"}</b></span>`);
  if (meta.message_count!=null) bits.push(`<span><span class="k">Messages</span> <b>${meta.message_count}</b></span>`);
  wrap.appendChild(el("div","rmeta", bits.join("")));

  // toolbar
  const tb = el("div","toolbar");
  const copyBtn = el("button","tbtn",`<span data-icon="copy"></span>Copy text`);
  copyBtn.onclick = () => navigator.clipboard?.writeText(item.body_text||"").then(()=>{ copyBtn.innerHTML=`<span data-icon="check"></span>Copied`; setIcons(copyBtn); });
  tb.appendChild(copyBtn);
  if (meta.url){ const a = el("a","tbtn"); a.href=meta.url; a.target="_blank"; a.rel="noopener"; a.innerHTML=`<span data-icon="external"></span>Open original`; tb.appendChild(a); }
  wrap.appendChild(tb);

  // attachments
  const atts = item.attachments || [];
  if (atts.length){
    const ab = el("div","attachments");
    for (const a of atts){
      const href = a.blob_sha256 ? `/blob/${a.blob_sha256}?filename=${encodeURIComponent(a.filename)}&content_type=${encodeURIComponent(a.content_type||"")}` : a.source_url;
      const sz = a.byte_size?`<span class="sz">${humanBytes(a.byte_size)}</span>`:"";
      const fi = fileTag(a.filename);
      if (href){ const c=el("a","chip"); c.href=href; c.target="_blank"; c.rel="noopener"; c.innerHTML=`${fi}${esc(a.filename)}${sz}`; ab.appendChild(c); }
      else ab.appendChild(el("span","chip",`${fi}${esc(a.filename)}${sz}`));
    }
    wrap.appendChild(ab);
    // inline-preview images
    for (const a of atts){ if ((a.content_type||"").startsWith("image/") && a.blob_sha256){
      const img = el("img"); img.className="att-preview"; img.loading="lazy";
      img.src=`/blob/${a.blob_sha256}?filename=${encodeURIComponent(a.filename)}&content_type=${encodeURIComponent(a.content_type)}`; wrap.appendChild(img);
    }}
  }

  // body — rich per type
  if (Array.isArray(meta.messages) && meta.messages.length){
    wrap.appendChild(renderChat(meta.messages));
  } else if (source==="todo"){
    wrap.appendChild(renderTask(item, meta));
  } else {
    wrap.appendChild(el("div","body", esc(item.body_text||"(no text captured)")));
  }
  return wrap;
}

function renderChat(messages){
  const c = el("div","chat");
  for (const m of messages){
    const who = m.role==="user" ? "You" : (m.role==="copilot"?"Copilot":(m.role||""));
    const b = el("div","bubble "+(m.role==="user"?"user":"bot"));
    b.innerHTML = `<div class="who">${esc(who)}</div>${esc(m.text||"")}`;
    c.appendChild(b);
  }
  return c;
}
function renderTask(item, meta){
  const t = el("div","tasks");
  const row = el("div","task"+(meta.completed?" done":""));
  row.innerHTML = `<span class="box">${meta.completed?ICONS.check:""}</span><span class="t-title">${esc(item.subject||"")}</span>`+
    `${(meta.columns&&meta.columns.length>1)?`<span class="t-cols">${esc(meta.columns.slice(1).join(" · "))}</span>`:""}`;
  t.appendChild(row);
  return t;
}

// ---------- Dashboard ----------
function renderDashboard(){
  const acc = curAcct(); if (!acc){ $("#reading").innerHTML=""; return; }
  const sources = acc.sources || {};
  const box = $("#reading");
  const cards = ORDER.filter(s=>SOURCE_META[s]).map(s=>{
    const n = sources[s]||0;
    return `<div class="card ${n?"":"empty-c"}" data-src="${s}">
      <div class="c-ico">${srcIcon(s)}</div>
      <div class="c-num">${n}</div><div class="c-label">${esc(srcLabel(s))}</div></div>`;
  }).join("");
  const total = acc.item_count||0;
  const active = Object.values(sources).filter(n=>n>0).length;
  box.innerHTML = `<div class="dash">
    <h2>${esc(acc.display_name)}</h2>
    <div class="sub">Local Microsoft 365 warehouse · last scraped ${esc(fmt(acc.last_scraped_at)||"never")}</div>
    <div class="cards">${cards}</div>
    <div class="totals">
      <div class="t"><span class="n">${total}</span><span class="l">total items</span></div>
      <div class="t"><span class="n">${active}</span><span class="l">active sources</span></div>
    </div>
  </div>`;
  box.querySelectorAll(".card[data-src]").forEach(c=>{
    const s = c.dataset.src; if (!(sources[s]>0)) return;
    c.onclick = () => { state.source=s; state.folderId=null; state.itemId=null; state.offset=0; renderSourceTabs(); loadFolders(); };
  });
}

// ---------- Events ----------
function goHome(){ state.itemId=null; document.querySelectorAll("#items .item.active").forEach(n=>n.classList.remove("active")); renderDashboard(); }
$("#brand-home").onclick = goHome;
$("#brand-home").onkeydown = (e) => { if (e.key==="Enter"||e.key===" "){ e.preventDefault(); goHome(); } };
$("#account-select").onchange = (e) => { state.accountId=e.target.value; loadAccounts(); };
$("#refresh").onclick = async () => { const b=$("#refresh"); b.classList.add("spin"); try{ await loadAccounts(); renderSourceTabs(); if(state.source) await loadFolders(); else renderDashboard(); } finally{ setTimeout(()=>b.classList.remove("spin"),400); } };
$("#search").addEventListener("input", debounce((e)=>{ state.query=e.target.value.trim(); state.offset=0; loadItems(); }, 220));
$("#search-all").onchange = (e) => { state.searchAll=e.target.checked; state.offset=0; loadItems(); };

document.addEventListener("keydown",(e)=>{
  if (e.key==="/" && document.activeElement!==$("#search")){ e.preventDefault(); $("#search").focus(); return; }
  if (document.activeElement===$("#search")){ if(e.key==="Escape"){ $("#search").value=""; state.query=""; $("#search").blur(); loadItems(); } return; }
  if (e.key==="j" || e.key==="k"){
    const idx = state.items.findIndex(x=>x.item_id===state.itemId);
    let n = e.key==="j" ? idx+1 : idx-1; n = Math.max(0, Math.min(state.items.length-1, n));
    const it = state.items[n]; if (it){ state.itemId=it.item_id; loadItem(it.source||state.source, it.item_id);
      const rows=[...document.querySelectorAll("#items .item")]; rows[n]?.scrollIntoView({block:"nearest"}); }
  }
});

setIcons();
loadAccounts(true).catch(err => { $("#items").innerHTML = `<div class="empty">Could not load: ${esc(err.message)}</div>`; });
setInterval(()=>loadAccounts().catch(()=>{}), 20000);


/* ---------- Salesforce: match Lightning's layout (colours unchanged) ----------
   A Salesforce list is a dense data table with a row counter and one column per
   field, and a record is a two-column page: details on the left, related lists
   down the right. The generic mail-style row and single body column hide that
   shape, which makes checking a scrape against the org needlessly hard. */

function isSf(){ return state.source === "salesforce" && !(state.searchAll && state.query); }

function syncSfMode(open){
  const m = document.querySelector("main");
  m.classList.toggle("sf", isSf());
  m.classList.toggle("sf-open", isSf() && !!open);
}

const SF_MAX_COLS = 12;

// A record reached by following a link was never in a list view, so it has no
// list columns - only the fields from its own page. Use those where columns
// are missing, so it still fills the table.
function sfCells(it){
  const m = it.raw_meta || {};
  const cells = Object.assign({}, m.fields || {}, m.columns || {});
  // Records listed before the scraper learned this carry "Edit Phone" for a
  // blank Phone - the inline-edit button's label, not a value.
  for (const [k, val] of Object.entries(cells)){
    const tail = "Edit " + k;
    if (val === tail) cells[k] = "";
    else if (typeof val === "string" && val.endsWith(" " + tail)) cells[k] = val.slice(0, -tail.length - 1).trim();
  }
  return cells;
}

function sfColumns(items){
  const seen = [];
  const listCols = items.some(it => it.raw_meta && it.raw_meta.columns
                                    && Object.keys(it.raw_meta.columns).length);
  for (const it of items){
    const m = it.raw_meta || {};
    const cols = (listCols ? m.columns : m.fields) || {};
    for (const k of Object.keys(cols)) if (!seen.includes(k)) seen.push(k);
    if (seen.length >= SF_MAX_COLS) break;
  }
  return seen.slice(0, SF_MAX_COLS);
}

function renderSfTable(items){
  const cols = sfColumns(items);
  const wrap = el("div","sf-grid");
  const t = el("table","sf-table");

  const thead = el("thead");
  const hr = el("tr");
  hr.appendChild(el("th","sf-num",""));
  hr.appendChild(el("th",null,`<span>${esc(cols.length ? "Name" : "Record")}</span>`));
  for (const c of cols.slice(1)) hr.appendChild(el("th",null,`<span>${esc(c)}</span>`));
  thead.appendChild(hr); t.appendChild(thead);

  const tb = el("tbody");
  items.forEach((it, i) => {
    const cells = sfCells(it);
    const tr = el("tr", state.itemId===it.item_id ? "active" : "");
    tr.appendChild(el("td","sf-num", String(i+1)));
    const name = it.subject || cells[cols[0]] || "(no name)";
    tr.appendChild(el("td","sf-link",
      `<a href="#">${esc(name)}</a>${it.has_attachments?`<span class="sf-clip" data-icon="paperclip"></span>`:""}`));
    for (const c of cols.slice(1)){
      const td = el("td", null, esc(cells[c] ?? ""));
      td.title = cells[c] ?? "";
      tr.appendChild(td);
    }
    tr.onclick = (e) => {
      e.preventDefault();
      state.itemId = it.item_id;
      state.sfTrail = [];
      document.querySelectorAll(".sf-table tr.active").forEach(n=>n.classList.remove("active"));
      tr.classList.add("active");
      loadItem(it.source || state.source, it.item_id);
    };
    tb.appendChild(tr);
  });
  t.appendChild(tb);
  wrap.appendChild(t);
  setIcons(wrap);
  return wrap;
}

/* A record page: object + name on top, fields by section on the left, related
   lists on the right - the arrangement Salesforce itself uses. */
function renderSfRecord(item, source){
  const meta = item.raw_meta || {};
  const wrap = el("div","sf-rec");

  const trail = state.sfTrail || [];
  const prev = trail[trail.length - 1];
  const back = el("button","sf-back",
    `<span data-icon="chevron-left"></span>${prev ? "Back to " + esc(prev.name) : "Back to list"}`);
  back.onclick = () => {
    if (prev){
      state.sfTrail = trail.slice(0, -1);
      state.itemId = prev.id;
      loadItem("salesforce", prev.id);
      return;
    }
    state.itemId = null;
    syncSfMode(false);
    document.querySelectorAll(".sf-table tr.active").forEach(n=>n.classList.remove("active"));
  };
  wrap.appendChild(back);

  const head = el("div","sf-head");
  head.innerHTML =
    `<div class="sf-obj">${esc(meta.object || item.item_type || "Record")}</div>
     <h1>${esc(item.subject || "(no name)")}</h1>`;
  const key = [];
  for (const k of ["Territory","Region","Phone","Email","Specialty","Status","Type"]){
    const v = (meta.fields || {})[k];
    if (v) key.push(`<span><i>${esc(k)}</i>${esc(v)}</span>`);
  }
  if (key.length) head.appendChild(el("div","sf-keyfields", key.join("")));
  if (meta.record_url){
    const a = el("a","sf-open-link"); a.href = meta.record_url; a.target="_blank"; a.rel="noopener";
    a.innerHTML = `<span data-icon="external"></span>Open in Salesforce`;
    head.appendChild(a);
  }
  wrap.appendChild(head);

  const cols = el("div","sf-cols");
  const left = el("div","sf-detail");
  const right = el("div","sf-related");

  let sections = meta.sections || sfSectionsFromBody(item.body_text, meta);
  if (!sections.length && meta.fields && Object.keys(meta.fields).length){
    sections = [{ title: "Details", fields: Object.entries(meta.fields) }];
  }
  if (sections.length){
    for (const sec of sections){
      const box = el("div","sf-section");
      box.appendChild(el("h2", null, esc(sec.title || "Details")));
      const grid = el("div","sf-fields");
      for (const [lab, val] of sec.fields){
        const f = el("div","sf-field");
        f.innerHTML = `<div class="sf-lab">${esc(lab)}</div><div class="sf-val">${esc(val)}</div>`;
        grid.appendChild(f);
      }
      box.appendChild(grid);
      left.appendChild(box);
    }
  } else if (meta.deep){
    // Opened, but laid out unlike a normal record page (Users, Events), so no
    // fields were read. Say that - "list view only" would be false - and leave
    // out the raw body, which only repeats the related lists beside it.
    const kind = esc(sfTabLabel({ folder_id: meta.object || item.folder_id || "Record", name: "" }));
    left.appendChild(el("div","sf-nodetail",
      `This page was opened, but ${kind} pages lay their fields out differently from other `
      + `records, so its fields have not been read yet.`
      + ((meta.related || []).length ? " What it links to is on the right." : "")));
  } else {
    left.appendChild(el("div","sf-nodetail",
      "No record detail stored yet — this record came from the list view only. "
      + "Run the scrape with <code>--deep</code> to open its page."));
    if (item.body_text) left.appendChild(el("div","body", esc(item.body_text)));
  }

  const atts = item.attachments || [];
  if (atts.length){
    const box = el("div","sf-section");
    box.appendChild(el("h2", null, `Files (${atts.length})`));
    const ab = el("div","attachments");
    for (const a of atts){
      // Local copy only. source_url is Salesforce's download link - following
      // it would leave the lake, which is the one thing these links must not do.
      const href = sfBlobHref(a);
      const sz = a.byte_size ? `<span class="sz">${humanBytes(a.byte_size)}</span>` : "";
      const chip = href ? el("a","chip") : el("span","chip");
      if (href){ chip.href = href; chip.target="_blank"; chip.rel="noopener"; }
      chip.innerHTML = `${fileTag(a.filename)}${esc(a.filename)}${sz}`;
      ab.appendChild(chip);
    }
    box.appendChild(ab);
    left.appendChild(box);
  }

  for (const rel of (meta.related || [])){
    const card = el("div","sf-relcard");
    const mark = rel.truncated ? "+" : "";
    card.appendChild(el("h3", null,
      `${esc(rel.name)} <span class="sf-count">(${esc(String(rel.count ?? 0))}${mark})</span>`));
    const rows = rel.rows || [];
    if (rows.length){
      const ul = el("ul");
      for (const r of rows) ul.appendChild(sfRelatedRow(r, item, meta));
      card.appendChild(ul);
    } else {
      card.appendChild(el("div","sf-empty","No records"));
    }
    if (rel.truncated && rel.view_all){
      // Labelled for what it is: the rows above are all that were saved, and
      // this one link deliberately leaves for Salesforce.
      const a = el("a","sf-viewall"); a.href = rel.view_all; a.target="_blank"; a.rel="noopener";
      a.innerHTML = `${rows.length} of ${esc(String(rel.count ?? 0))}+ saved · full list in Salesforce <span data-icon="external"></span>`;
      card.appendChild(a);
    }
    right.appendChild(card);
  }

  cols.appendChild(left);
  if (right.childNodes.length) cols.appendChild(right);
  wrap.appendChild(cols);
  setIcons(wrap);
  sfResolveRefs(wrap, item);
  return wrap;
}

/* Records scraped before sections were stored still carry them in body_text,
   which this module wrote - so read them back rather than forcing a re-scrape. */
function sfSectionsFromBody(body, meta){
  if (!body) return [];
  const relNames = new Set((meta.related || []).map(r => r.name));
  const out = [];
  let cur = null;
  for (const raw of String(body).split("\n")){
    const line = raw.trim();
    const h = /^##\s+(.*)$/.exec(line);
    if (h){
      const title = h[1].replace(/\s*\(\d+\+?\)\s*$/, "").trim();
      cur = relNames.has(title) ? null : { title, fields: [] };
      if (cur) out.push(cur);
      continue;
    }
    if (!cur || !line || line.startsWith("- ")) continue;
    const i = line.indexOf(": ");
    if (i > 0) cur.fields.push([line.slice(0, i), line.slice(i + 2)]);
  }
  return out.filter(s => s.fields.length);
}


// ---------- Salesforce: tab bar ----------
// Salesforce has no folder tree: its objects sit in a tab bar across the top
// ("Accounts & Facilities", "Contacts", ...). In Salesforce mode the folders
// aside is laid out as that bar.
const SF_LABELS = { Account:"Accounts", Contact:"Contacts", Lead:"Leads",
  Opportunity:"Opportunities", Case:"Cases", Task:"Tasks", User:"Users", Event:"Events" };

function sfTabLabel(f){
  // The scraper stores the org's own tab label as the folder name. Data from
  // before that stored the API name, so fall back to the usual plural.
  if (f.name && f.name !== f.folder_id) return f.name;
  return SF_LABELS[f.folder_id] || f.folder_id.replace(/__c$/, "").replace(/_/g, " ");
}

function renderSfTabs(box, folders){
  box.innerHTML = "";
  const bar = el("nav","sf-tabs");
  bar.setAttribute("aria-label", "Salesforce objects");
  if (!state.folderId && folders.length) state.folderId = folders[0].folder_id;
  for (const f of folders){
    const t = el("button", "sf-tab" + (state.folderId === f.folder_id ? " active" : ""));
    t.dataset.folder = f.folder_id;
    t.innerHTML = `<span>${esc(sfTabLabel(f))}</span><span class="sf-tab-n">${f.item_count || 0}</span>`;
    t.onclick = () => {
      state.folderId = f.folder_id; state.itemId = null; state.offset = 0; state.sfTrail = [];
      renderSfTabs(box, folders);
      loadItems();
    };
    bar.appendChild(t);
  }
  box.appendChild(bar);
}

// ---------- Salesforce: links that stay in the lake ----------
// Every related row points at a Salesforce record by id. Open the copy stored
// here; never send the click to Salesforce.
const SF_REF = /\/lightning\/r\/(?:([A-Za-z0-9_]+)\/)?([a-zA-Z0-9]{15,18})\/view/;

function sfRef(url){
  const m = SF_REF.exec(url || "");
  return m ? { obj: m[1] || "", id: m[2] } : null;
}

function sfIsFile(ref){ return !!ref && (ref.obj === "ContentDocument" || ref.id.startsWith("069")); }

function sfBlobHref(a){
  return a && a.blob_sha256
    ? `/blob/${a.blob_sha256}?filename=${encodeURIComponent(a.filename)}&content_type=${encodeURIComponent(a.content_type || "")}`
    : null;
}

// The downloaded copy of a related file. New scrapes record the document id in
// the attachment's source_url; older ones only have the stored file title.
function sfFileFor(docId, rowName, item, meta){
  const atts = (item.attachments || []).filter(a => a.blob_sha256);
  let hit = atts.find(a => (a.source_url || "").includes(docId));
  if (hit) return hit;
  const f = (meta.files || []).find(x => x.document_id === docId);
  const title = (f && f.title) || rowName || "";
  hit = atts.find(a => {
    const stem = (a.filename || "").replace(/\.[^.]+$/, "");
    return stem && title.startsWith(stem);
  });
  if (hit) return hit;
  if (atts.length === 1 && (meta.files || []).length === 1) return atts[0];
  return null;
}

function sfRelatedRow(r, item, meta){
  const li = el("li");
  const ref = sfRef(r.url);
  if (sfIsFile(ref)){
    const a = sfFileFor(ref.id, r.name, item, meta);
    if (a){
      li.innerHTML = `<a class="sf-file" href="${esc(sfBlobHref(a))}" target="_blank" rel="noopener"
        title="Saved copy">${fileTag(a.filename)}${esc(a.filename)}</a>`;
    } else {
      li.innerHTML = `<span class="sf-missing" title="This file was not downloaded">${esc(r.name)}</span>`;
    }
  } else if (ref){
    // Resolved by sfResolveRefs once the lake says whether it has this record.
    li.innerHTML = `<span class="sf-ref" data-id="${esc(ref.id)}">${esc(r.name)}</span>`;
  } else {
    li.innerHTML = `<span class="sf-missing">${esc(r.name)}</span>`;
  }
  return li;
}

async function sfResolveRefs(wrap, item){
  const spans = [...wrap.querySelectorAll(".sf-ref[data-id]")];
  if (!spans.length) return;
  const ids = [...new Set(spans.map(s => s.dataset.id))];
  // In batches: a record can list hundreds of related rows, and one GET with
  // every id would pass the server's ~8KB request-line limit - failing quietly
  // as "nothing is saved".
  const known = new Set();
  for (let i = 0; i < ids.length; i += 100){
    try {
      const r = await api("/known", { account_id: state.accountId, source: "salesforce",
                                      ids: ids.slice(i, i + 100).join(",") });
      for (const id of (r.known || [])) known.add(id);
    } catch (e) { /* leave that batch unlinked rather than guess */ }
  }
  for (const sp of spans){
    const id = sp.dataset.id;
    if (known.has(id)){
      const a = el("a", "sf-local", sp.innerHTML);
      a.href = "#"; a.title = "Open the saved record";
      a.onclick = (e) => {
        e.preventDefault();
        state.sfTrail = (state.sfTrail || []).concat([{ id: item.item_id, name: item.subject || "record" }]);
        state.itemId = id;
        loadItem("salesforce", id);
      };
      sp.replaceWith(a);
    } else {
      sp.className = "sf-missing";
      sp.title = "Not saved yet - the record scrape picks it up on its next run";
    }
  }
}
