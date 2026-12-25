/* ===========================================================
   ClassFlow · 《信息系统分析与设计》课堂悬浮条
   功能：名单导入 / 考勤状态标记 / 选课名单.json 生成 · 弹幕 · 练习入口
   依赖：无（原生 JS）；样式见 style.css 末尾 ClassFlow 段
   =========================================================== */
(function(){
  "use strict";

  var STORE_KEY  = "isad_classflow_roster_v1";
  var SESSION_KEY = "isad_classflow_prompted_v1";
  var ROSTER_URL = "../%E9%80%89%E8%AF%BE%E5%90%8D%E5%8D%95.json";
  var REPO_FILE = "选课名单.json";
  var XLSX_LIB = "../vendor/xlsx.full.min.js";
  var DB_NAME = "isad-classflow";
  var GH_API = "https://api.github.com/repos/DSDH-Python/ISAD";
  var GH_BRANCH = "main";
  var GH_TOKEN_KEY = "isad_classflow_github_token_v1";
  var STATUS = ["正常", "请假", "缺勤", "迟到", "早退", "其他"];
  var STATUS_CODE = {"正常":"normal", "请假":"leave", "缺勤":"absent", "迟到":"late", "早退":"early", "其他":"other"};
  var SEEDS = [
    "欢迎来到《信息系统分析与设计》课堂",
    "ClassFlow 弹幕已开启，请文明发言",
    "有疑问可以课后在课程仓库提 Issue",
    "第 1—9 章实验共用同一项目主线",
    "记得保存学习进度与练习证据"
  ];

  var state = {
    roster: {课程:"信息系统分析与设计", 更新时间:"", 学生:[]},
    modal: null,
    lastFocus: null,
    toastTimer: null,
    danmakuOn: false,
    danmakuTimer: null,
    rosterView: {filter:"全部", keyword:""},
    importParsed: null,   /* A1：当前预览的解析结果，供模式切换后重算 */
    importSource: "",     /* A1：来源标记 paste / file / xlsx */
    importNote: "",       /* A1：来源相关的行号口径提示 */
    qmeta: {},           /* A4：题目元信息缓存（题干/选项/标准答案），key 为题目 id */
    qmetaOrder: [],      /* A4：缓存写入顺序，便于限长淘汰 */
    stats: null,         /* A4：当前统计上下文，供导出与刷新使用 */
    xlsxPromise: null,
    githubToken: "",
    live: {dmStop:null, qStop:null, lastDm:0, lastQ:0, currentQ:0, dmList:[]}
  };

  function cloud(){ return window.ClassFlowCloud || null; }

  /* ---------------- 通用工具 ---------------- */
  function esc(v){
    return String(v == null ? "" : v)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
  }
  function trim(v){ return String(v == null ? "" : v).trim(); }
  function byId(id){ return document.getElementById(id); }
  function baseHref(){
    try { return decodeURIComponent(location.pathname).indexOf("html教材") > -1 ? "" : "../html教材/"; }
    catch(e){ return ""; }
  }
  function isHomepage(){
    return /index\.html$/.test(location.pathname) && decodeURIComponentSafe(location.pathname).indexOf("html教材") > -1;
  }
  function decodeURIComponentSafe(s){
    try { return decodeURIComponent(s); } catch(e){ return s; }
  }
  function toast(msg, type){
    var t = byId("cfToast");
    if(!t){
      t = document.createElement("div");
      t.id = "cfToast";
      t.className = "cf-toast";
      t.setAttribute("role", "status");
      t.setAttribute("aria-live", "polite");
      document.body.appendChild(t);
    }
    t.textContent = msg;
    t.className = "cf-toast show" + (type ? " " + type : "");
    clearTimeout(state.toastTimer);
    state.toastTimer = setTimeout(function(){ t.className = "cf-toast"; }, 3200);
  }

  /* ---------------- 名单解析 ---------------- */
  function detectDelimiter(line){
    var s = String(line || "");
    var tabs = (s.match(/\t/g) || []).length;
    var commas = (s.match(/,/g) || []).length;
    var cn = (s.match(/，/g) || []).length;
    var semi = (s.match(/;/g) || []).length;
    var best = null, max = 0;
    if(tabs > max){ best = "\t"; max = tabs; }
    if(commas > max){ best = ","; max = commas; }
    if(cn > max){ best = "，"; max = cn; }
    if(semi > max){ best = ";"; max = semi; }
    return best;
  }
  function parseCsvLine(line){
    var out = [], cur = "", quoted = false;
    for(var i = 0; i < line.length; i++){
      var c = line.charAt(i);
      if(c === '"'){
        if(quoted && line.charAt(i + 1) === '"'){ cur += '"'; i++; }
        else quoted = !quoted;
      }else if(c === "," && !quoted){
        out.push(cur.trim()); cur = "";
      }else cur += c;
    }
    out.push(cur.trim());
    return out;
  }
  function splitLine(line, delim){
    if(delim === null) return line.trim().split(/\s{2,}/).map(trim);
    if(delim === ",") return parseCsvLine(line);
    return line.split(delim).map(trim);
  }
  function pick(o, keys){
    for(var i = 0; i < keys.length; i++){
      var v = o[keys[i]];
      if(v !== undefined && v !== null && v !== "") return v;
    }
    return "";
  }
  function normalizeData(data){
    var arr = Array.isArray(data) ? data : ((data && (data.学生 || data.students || data.data)) || []);
    if(!Array.isArray(arr)) return [];
    return arr.map(function(o){
      return {
        序号: pick(o, ["序号", "no", "NO", "index", "order"]),
        学号: pick(o, ["学号", "studentId", "student_id", "sid", "id", "ID"]),
        姓名: pick(o, ["姓名", "name", "Name"]),
        专业: pick(o, ["专业", "major", "Major", "院系"]),
        状态: pick(o, ["状态", "status", "statusText"]),
        备注: pick(o, ["备注", "note", "remark"])
      };
    });
  }
  function parseRosterText(text){
    var raw = String(text == null ? "" : text);
    var t = raw.trim();
    if(!t) return {header:[], rows:[], hasHeader:false, rowMeta:[]};
    if(t.charAt(0) === "[" || t.charAt(0) === "{"){
      var data;
      try { data = JSON.parse(t); }
      catch(e){ throw new Error("JSON 解析失败：" + e.message); }
      var arr = normalizeData(data);
      if(!arr.length) throw new Error("JSON 中没有读到学生记录");
      var keys = ["序号", "学号", "姓名", "专业", "状态", "备注"];
      return {
        header: keys,
        rows: arr.map(function(s){ return keys.map(function(k){ return s[k] || ""; }); }),
        hasHeader: true,
        json: true,
        /* JSON 没有物理行号，统一显示「第 N 条记录」（N 从 1 开始） */
        rowMeta: arr.map(function(_, i){ return {no:i + 1, kind:"record"}; })
      };
    }
    /* 行号口径：先按换行 split 保留原始下标，再过滤空行；物理行号 = 原始下标 + 1。
       有表头时首条数据落在第 2 行，无表头时首条数据就是第 1 行，不做统一 +1 偏移。
       .xlsx 来源先经 sheet_to_csv({blankrows:false}) 转换，原始空行已丢失，
       只能按转换后内容计行（预览区会显式提示）。 */
    var rawLines = raw.split(/\r?\n/);
    var picked = [];
    for(var i = 0; i < rawLines.length; i++){
      if(rawLines[i].trim()) picked.push({text:rawLines[i], no:i + 1});
    }
    var lines = picked.map(function(p){ return p.text; });
    var delim = detectDelimiter(lines[0]);
    var matrix = lines.map(function(l){ return splitLine(l, delim); });
    var width = 0;
    matrix.forEach(function(r){ if(r.length > width) width = r.length; });
    if(width > 12) width = 12;
    matrix.forEach(function(r){ while(r.length < width) r.push(""); });
    var hasHeader = matrix[0].some(function(c){
      return /学号|姓名|专业|序号|student|name|major|^id$|^no\.?$/i.test(trim(c));
    });
    var header = hasHeader ? matrix[0].slice(0, width) : [];
    if(!hasHeader){ for(var k = 0; k < width; k++) header.push("第" + (k + 1) + "列"); }
    var rows = hasHeader ? matrix.slice(1) : matrix;
    var metas = hasHeader ? picked.slice(1) : picked;
    return {
      header:header,
      rows:rows,
      hasHeader:hasHeader,
      delimiter:delim,
      rowMeta: metas.map(function(p){ return {no:p.no, kind:"line"}; })
    };
  }
  function guessMapping(parsed){
    var g = {};
    var patterns = {
      学号: /学号|student\s*id|^id$|^sno$|^no\./i,
      姓名: /姓名|名字|^name$/i,
      专业: /专业|major|院系/i,
      状态: /状态|考勤|status/i,
      备注: /备注|说明|note|remark/i,
      序号: /序号|^no\.?$|编号|index|序/i
    };
    ["学号", "姓名", "专业", "状态", "备注", "序号"].forEach(function(k){
      for(var i = 0; i < parsed.header.length; i++){
        if(g[k] === undefined && patterns[k].test(trim(parsed.header[i]))) g[k] = i;
      }
    });
    if(!parsed.hasHeader){
      if(parsed.header.length >= 4){ g.序号 = 0; g.学号 = 1; g.姓名 = 2; g.专业 = 3; }
      else if(parsed.header.length === 3){ g.学号 = 0; g.姓名 = 1; g.专业 = 2; }
      else if(parsed.header.length === 2){ g.学号 = 0; g.姓名 = 1; }
    }
    return g;
  }

  /* ---------------- 存取与 JSON ---------------- */
  function loadLocal(){
    try {
      var raw = localStorage.getItem(STORE_KEY);
      var data = raw ? JSON.parse(raw) : null;
      return data && Array.isArray(data.学生) ? data : null;
    } catch(e){ return null; }
  }
  function saveLocal(){
    try {
      localStorage.setItem(STORE_KEY, JSON.stringify(state.roster));
      return true;
    } catch(e){
      toast("本机存储不可用，状态可能无法保留", "warn");
      return false;
    }
  }
  function hasRoster(){ return state.roster.学生.length > 0; }
  function rosterJson(){
    return JSON.stringify({
      课程: state.roster.课程 || "信息系统分析与设计",
      更新时间: state.roster.更新时间 || "",
      学生: state.roster.学生.map(function(s){
        return {
          序号: Number(s.序号) || 0,
          学号: String(s.学号 || ""),
          姓名: String(s.姓名 || ""),
          专业: String(s.专业 || ""),
          状态: STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常",
          备注: String(s.备注 || "")
        };
      })
    }, null, 2);
  }
  function downloadJson(text){
    try {
      var blob = new Blob([text], {type:"application/json;charset=utf-8"});
      var url = URL.createObjectURL(blob);
      var a = document.createElement("a");
      a.href = url;
      a.download = "选课名单.json";
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(function(){ URL.revokeObjectURL(url); }, 1500);
      return true;
    } catch(e){ return false; }
  }
  /* ---- 导出到仓库：绑定目录后可一键写入 ---- */
  function openDb(){
    return new Promise(function(resolve, reject){
      if(!window.indexedDB){ reject(new Error("浏览器不支持目录记忆")); return; }
      var req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = function(){ req.result.createObjectStore("settings"); };
      req.onsuccess = function(){ resolve(req.result); };
      req.onerror = function(){ reject(req.error || new Error("数据库打开失败")); };
    });
  }
  function getRepoHandle(){
    return openDb().then(function(db){
      return new Promise(function(resolve, reject){
        var req = db.transaction("settings", "readonly").objectStore("settings").get("repoDir");
        req.onsuccess = function(){ resolve(req.result || null); };
        req.onerror = function(){ reject(req.error); };
      });
    }).catch(function(){ return null; });
  }
  function setRepoHandle(handle){
    return openDb().then(function(db){
      return new Promise(function(resolve, reject){
        var tx = db.transaction("settings", "readwrite");
        tx.objectStore("settings").put(handle, "repoDir");
        tx.oncomplete = function(){ resolve(true); };
        tx.onerror = function(){ reject(tx.error); };
      });
    }).catch(function(){ return false; });
  }
  function canWrite(handle){
    if(!handle || !handle.queryPermission) return Promise.resolve(false);
    return handle.queryPermission({mode:"readwrite"}).then(function(p){ return p === "granted"; }).catch(function(){ return false; });
  }
  function askWrite(handle){
    if(!handle || !handle.requestPermission) return Promise.resolve(false);
    return handle.requestPermission({mode:"readwrite"}).then(function(p){ return p === "granted"; }).catch(function(){ return false; });
  }
  function writeToDir(handle, text){
    return handle.getFileHandle(REPO_FILE, {create:true})
      .then(function(fh){ return fh.createWritable(); })
      .then(function(w){ return w.write(text).then(function(){ return w.close(); }); });
  }
  function updateRepoState(){
    var el = byId("cfRepoState");
    if(!el) return;
    if(!window.showDirectoryPicker){ el.textContent = "本地目录：当前浏览器不支持直接写入，可使用下载方式。"; return; }
    getRepoHandle().then(function(h){
      if(!h){ el.textContent = "本地目录：尚未绑定，点「写入本地目录」时选择 ISAD 仓库根目录。"; return; }
      canWrite(h).then(function(ok){
        el.textContent = ok ? "本地目录：已绑定，可一键写入 " + REPO_FILE + "。" : "本地目录：已绑定，写入时会请求重新授权。";
      });
    });
  }
  function saveToRepo(forcePick){
    var text = rosterJson();
    if(!hasRoster()){ openImport(); return; }
    if(!window.showDirectoryPicker){
      downloadJson(text);
      toast("当前浏览器不支持直接写入目录，已下载 " + REPO_FILE);
      return;
    }
    getRepoHandle().then(function(handle){
      if(forcePick || !handle) return null;
      return canWrite(handle).then(function(ok){
        if(ok) return handle;
        return askWrite(handle).then(function(ok2){ return ok2 ? handle : null; });
      });
    }).then(function(handle){
      if(handle) return handle;
      return window.showDirectoryPicker({id:"isad-repo", mode:"readwrite"}).then(function(picked){
        return setRepoHandle(picked).then(function(){ return picked; });
      });
    }).then(function(handle){
      if(!handle) return;
      return writeToDir(handle, text).then(function(){
        toast("已写入仓库目录：" + REPO_FILE);
        updateRepoState();
      });
    }).catch(function(e){
      if(e && e.name === "AbortError"){ toast("已取消导出", "warn"); return; }
      downloadJson(text);
      toast("直接写入失败，已改为下载 JSON", "warn");
    });
  }
  function loadXlsxLib(){
    if(window.XLSX) return Promise.resolve(window.XLSX);
    if(state.xlsxPromise) return state.xlsxPromise;
    state.xlsxPromise = new Promise(function(resolve, reject){
      var s = document.createElement("script");
      s.src = XLSX_LIB;
      s.onload = function(){ window.XLSX ? resolve(window.XLSX) : reject(new Error("解析库未就绪")); };
      s.onerror = function(){ state.xlsxPromise = null; reject(new Error("解析库加载失败")); };
      document.head.appendChild(s);
    });
    return state.xlsxPromise;
  }
  function loadFromRepo(silent){
    return fetch(ROSTER_URL + "?t=" + Date.now(), {cache:"no-store"})
      .then(function(r){ if(!r.ok) throw new Error("HTTP " + r.status); return r.json(); })
      .then(function(data){
        var arr = normalizeData(data);
        if(!arr.length) throw new Error("仓库名单为空");
        state.roster.学生 = arr.map(function(s, i){
          return {
            序号: s.序号 || (i + 1),
            学号: trim(s.学号),
            姓名: trim(s.姓名),
            专业: trim(s.专业),
            状态: STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常",
            备注: trim(s.备注)
          };
        });
        state.roster.更新时间 = (data && data.更新时间) || new Date().toLocaleString("zh-CN");
        saveLocal();
        refreshRosterRows();
        if(!silent) toast("已从仓库载入 " + arr.length + " 人");
        return arr.length;
      })
      .catch(function(e){
        if(!silent) toast("读取仓库名单失败：" + e.message, "warn");
        throw e;
      });
  }

  /* ---------------- 上传到线上仓库（GitHub Contents API） ---------------- */
  function toBase64(str){
    if(window.TextEncoder){
      var bytes = new TextEncoder().encode(str), bin = "";
      for(var i = 0; i < bytes.length; i += 0x8000){
        bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
      }
      return btoa(bin);
    }
    return btoa(unescape(encodeURIComponent(str)));
  }
  function ghHeaders(token){
    return {
      "Authorization": "Bearer " + token,
      "Accept": "application/vnd.github+json",
      "X-GitHub-Api-Version": "2022-11-28",
      "Content-Type": "application/json"
    };
  }
  function ghPath(){ return encodeURIComponent(REPO_FILE); }
  function getOnlineSha(token){
    return fetch(GH_API + "/contents/" + ghPath() + "?ref=" + GH_BRANCH, {headers:ghHeaders(token)})
      .then(function(r){
        if(r.status === 200) return r.json().then(function(j){ return j.sha || null; });
        if(r.status === 404) return null;
        if(r.status === 401) throw new Error("令牌无效或已过期");
        if(r.status === 403) throw new Error("没有访问权限或请求过于频繁");
        throw new Error("HTTP " + r.status);
      });
  }
  function putOnline(token, text, sha){
    var payload = {message:"ClassFlow: 更新选课名单", content:toBase64(text), branch:GH_BRANCH};
    if(sha) payload.sha = sha;
    return fetch(GH_API + "/contents/" + ghPath(), {
      method:"PUT", headers:ghHeaders(token), body:JSON.stringify(payload)
    }).then(function(r){
      return r.json().then(function(j){
        var failed = (typeof r.status === "number") ? (r.status >= 400) : !r.ok;
        if(failed) throw new Error(j.message || ("HTTP " + (r.status || "")));
        return j;
      });
    });
  }
  function getToken(){
    if(state.githubToken) return state.githubToken;
    try { return sessionStorage.getItem(GH_TOKEN_KEY) || ""; } catch(e){ return ""; }
  }
  function openUploadModal(){
    var token = getToken();
    var body =
      '<p class="cf-sub">将当前名单直接提交到线上仓库 <code>DSDH-Python/ISAD</code> → <code>' + REPO_FILE + '</code>（<code>' + GH_BRANCH + '</code> 分支）。</p>' +
      '<label class="cf-field"><span>GitHub Personal Access Token</span>' +
        '<input type="password" id="cfToken" autocomplete="off" spellcheck="false" placeholder="ghp_… 或 github_pat_…" value="' + esc(token) + '">' +
      '</label>' +
      '<label class="cf-check"><input type="checkbox" id="cfRememberToken"' + (token ? " checked" : "") + '> 本次会话记住令牌（只存于浏览器会话，不写入本地文件）</label>' +
      '<p class="cf-sub">令牌需对该仓库有 Contents 写权限：经典 token 勾选 <code>repo</code>；fine-grained token 授予该仓库 <code>Contents: write</code>。' +
        '<a href="https://github.com/settings/tokens/new?scopes=repo&description=ISAD%20ClassFlow" target="_blank" rel="noopener noreferrer">创建令牌 →</a></p>' +
      '<p class="cf-sub" id="cfUploadStatus">令牌只用于调用 GitHub API，不会随名单内容上传。</p>';
    var foot =
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">取消</button>' +
      '<button type="button" class="cf-btn" data-cf-modal="doUpload">上传并提交</button>';
    openModal("上传到线上仓库", body, foot);
  }
  function performUpload(){
    var input = byId("cfToken");
    var token = input ? input.value.trim() : "";
    if(!token){ toast("请输入 GitHub 令牌", "warn"); return; }
    state.githubToken = token;
    try {
      if(byId("cfRememberToken").checked) sessionStorage.setItem(GH_TOKEN_KEY, token);
      else sessionStorage.removeItem(GH_TOKEN_KEY);
    } catch(e){}
    var status = byId("cfUploadStatus");
    status.textContent = "正在检查线上文件…";
    var text = rosterJson();
    getOnlineSha(token).then(function(sha){
      status.textContent = "正在提交到 GitHub…";
      return putOnline(token, text, sha);
    }).then(function(res){
      var url = res.html_url || ("https://github.com/DSDH-Python/ISAD/blob/" + GH_BRANCH + "/" + ghPath());
      status.innerHTML = '✓ 已上传并提交 · <a href="' + esc(url) + '" target="_blank" rel="noopener noreferrer">查看线上文件 →</a>';
      status.className = "cf-sub cf-ok-inline";
      toast("已上传到线上仓库");
    }).catch(function(e){
      var msg = (e && e.message) || "未知错误";
      if(msg.indexOf("fetch") > -1 || msg.indexOf("Failed") > -1) msg = "网络请求失败，请检查网络后重试";
      status.textContent = "上传失败：" + msg;
      status.className = "cf-sub";
      toast("上传失败：" + msg, "warn");
    });
  }

  /* ---------------- 悬浮条 ---------------- */
  function initDock(){
    if(byId("cfDock")) return;
    var dock = document.createElement("aside");
    dock.id = "cfDock";
    dock.className = "cf-dock";
    dock.setAttribute("aria-label", "ClassFlow 课堂工具");
    dock.innerHTML =
      '<div class="cf-tools" id="cfTools" hidden>' +
        '<button type="button" class="cf-tool" data-cf="roster"><span class="cf-ico">名</span><span>名单</span></button>' +
        '<button type="button" class="cf-tool" data-cf="live"><span class="cf-ico">互</span><span>互动</span></button>' +
        '<button type="button" class="cf-tool" data-cf="danmaku" aria-pressed="false"><span class="cf-ico">弹</span><span>弹幕</span></button>' +
        '<button type="button" class="cf-tool" data-cf="practice"><span class="cf-ico">练</span><span>练习</span></button>' +
        '<button type="button" class="cf-tool" data-cf="export" title="上传到线上仓库（GitHub）"><span class="cf-ico">云</span><span>上传</span></button>' +
      '</div>' +
      '<button type="button" class="cf-toggle" id="cfToggle" aria-expanded="false" aria-controls="cfTools" aria-label="展开 ClassFlow 课堂工具">' +
        '<span class="cf-mark">CF</span><span class="cf-name">ClassFlow</span><span class="cf-arrow" aria-hidden="true">›</span>' +
      '</button>';
    document.body.appendChild(dock);

    byId("cfToggle").addEventListener("click", function(){
      var tools = byId("cfTools");
      var open = tools.hidden;
      tools.hidden = !open;
      dock.classList.toggle("open", open);
      this.setAttribute("aria-expanded", String(open));
      this.setAttribute("aria-label", (open ? "收起" : "展开") + " ClassFlow 课堂工具");
      if(open && !hasRoster() && isHomepage()){
        var prompted = false;
        try { prompted = sessionStorage.getItem(SESSION_KEY) === "1"; } catch(e){}
        if(!prompted){
          try { sessionStorage.setItem(SESSION_KEY, "1"); } catch(e){}
          openImport();
        }
      }
    });

    dock.addEventListener("click", function(e){
      var btn = e.target.closest ? e.target.closest(".cf-tool") : null;
      if(!btn) return;
      var action = btn.getAttribute("data-cf");
      if(action === "roster"){ hasRoster() ? openRoster() : openImport(); }
      else if(action === "live") openLiveEntry();
      else if(action === "danmaku") toggleDanmaku(btn);
      else if(action === "practice") openPractice();
      else if(action === "export") openUploadModal();
    });
  }

  /* ---------------- 弹窗 ---------------- */
  function ensureModal(){
    if(state.modal) return state.modal;
    var m = document.createElement("div");
    m.className = "cf-modal";
    m.id = "cfModal";
    m.hidden = true;
    m.setAttribute("role", "dialog");
    m.setAttribute("aria-modal", "true");
    m.setAttribute("aria-labelledby", "cfModalTitle");
    m.innerHTML =
      '<div class="cf-modal-card">' +
        '<header class="cf-modal-head"><h3 class="cf-modal-title" id="cfModalTitle"></h3>' +
        '<button type="button" class="cf-modal-close" data-cf-modal="close" aria-label="关闭弹窗">×</button></header>' +
        '<div class="cf-modal-body"></div><footer class="cf-modal-foot"></footer>' +
      '</div>';
    document.body.appendChild(m);
    state.modal = m;
    m.addEventListener("click", function(e){
      if(e.target === m) closeModal();
    });
    m.querySelector(".cf-modal-close").addEventListener("click", closeModal);
    document.addEventListener("keydown", function(e){
      if(!state.modal || state.modal.hidden) return;
      if(e.key === "Escape"){ closeModal(); return; }
      if(e.key !== "Tab") return;
      var f = state.modal.querySelectorAll('button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), a[href]');
      if(!f.length) return;
      var first = f[0], last = f[f.length - 1];
      if(e.shiftKey && document.activeElement === first){ e.preventDefault(); last.focus(); }
      else if(!e.shiftKey && document.activeElement === last){ e.preventDefault(); first.focus(); }
    });
    return m;
  }
  function wireFoot(){
    var foot = state.modal.querySelector(".cf-modal-foot");
    function handle(e){
      var b = e.target.closest ? e.target.closest("[data-cf-modal]") : null;
      if(!b) return;
      var a = b.getAttribute("data-cf-modal");
      if(a === "close") closeModal();
      else if(a === "liveEnter") enterLive();
      else if(a === "liveSwitch"){ cloud().clearIdentity(); stopLiveSync(); closeModal(); openLiveEntry(); }
      else if(a === "livePublish"){
        var stem = byId("cfQStem"), opts = byId("cfQOpts"), ans = byId("cfQAnswer");
        if(!stem || !stem.value.trim()){ toast("请输入题干", "warn"); return; }
        var list = opts.value.split(/\r?\n/).map(function(x){ return x.trim(); }).filter(Boolean);
        if(list.length < 2){ toast("至少填写两个选项", "warn"); return; }
        cloud().publishQuestion({stem:stem.value, options:list, answer_index:ans.value}).then(function(){
          toast("题目已发布给学生端"); stem.value = ""; opts.value = ""; refreshTeacherList();
        }).catch(function(err){ toast(err.message, "warn"); });
      }
      else if(a === "liveSend") sendLive();
      else if(a === "liveBack") openTeacherPanel(liveIdentity());
      else if(a === "save") openUploadModal();
      else if(a === "doUpload") performUpload();
      else if(a === "localSave") saveToRepo();
      else if(a === "download"){ downloadJson(rosterJson()); toast("已下载 选课名单.json"); }
      else if(a === "roster") openRoster();
      else if(a === "import") openImport();
      else if(a === "reload") loadFromRepo(false).catch(function(){});
      else if(a === "rebind") saveToRepo(true);  /* 本地目录备用路径 */
      else if(a === "send"){
        var input = byId("cfDanmakuText");
        if(input && input.value.trim()){ shoot(input.value.trim()); input.value = ""; input.focus(); }
        else toast("请输入弹幕内容", "warn");
      }
      else if(a === "stop"){
        var dockBtn = document.querySelector('#cfDock [data-cf="danmaku"]');
        closeModal();
        toggleDanmaku(dockBtn);
      }
      else if(a === "clear"){
        if(confirm("确定清空本机名单吗？仓库中的 JSON 文件不会被删除。")){
          state.roster.学生 = [];
          state.roster.更新时间 = "";
          saveLocal();
          closeModal();
          toast("名单已清空");
        }
      }
    }
    foot.onclick = handle;
    var mb = state.modal.querySelector(".cf-modal-body");
    if(mb) mb.addEventListener("click", handle);
  }
  function openModal(title, bodyHtml, footHtml){
    var m = ensureModal();
    state.lastFocus = document.activeElement;
    m.querySelector(".cf-modal-title").textContent = title;
    var oldBody = m.querySelector(".cf-modal-body");
    var freshBody = oldBody.cloneNode(false);
    oldBody.parentNode.replaceChild(freshBody, oldBody);
    freshBody.innerHTML = bodyHtml;
    m.querySelector(".cf-modal-foot").innerHTML = footHtml || "";
    m.hidden = false;
    document.body.classList.add("cf-lock");
    wireFoot();
    var f = m.querySelector(".cf-modal-body button, .cf-modal-body input, .cf-modal-body textarea, .cf-modal-body select");
    if(f) f.focus();
    return m;
  }
  function closeModal(){
    if(!state.modal || state.modal.hidden) return;
    state.modal.hidden = true;
    document.body.classList.remove("cf-lock");
    if(state.lastFocus && typeof state.lastFocus.focus === "function") state.lastFocus.focus();
    state.lastFocus = null;
  }

  /* ---------------- 名单导入校验与汇总（新增纯函数，预览与导入共用同一套判定） ----------------
     行号口径：
       - 文本：先按换行 split 保留原始下标，再过滤空行；物理行号 = 原始下标 + 1。
         有表头时首条数据落在第 2 行，无表头时首条数据就是第 1 行，不做统一 +1 偏移。
       - JSON：没有物理行号，统一显示「第 N 条记录」（N 从 1 开始）。
       - .xlsx：先经 sheet_to_csv({blankrows:false}) 转换，原始空行已丢失，
         只能按转换后内容计行，预览区会显式提示。
     判重口径：
       - replace：只对本次文件内判重。
       - append：先对现有名单学号建集合，再对本次文件判重。
       - 同一学号第一次出现判为有效，后续重复行跳过并记录来源行号；空学号不参与判重。 */
  function rosterRowLabel(meta){
    if(!meta) return "";
    return meta.kind === "record" ? ("第 " + meta.no + " 条记录") : ("第 " + meta.no + " 行");
  }
  function projectRosterRows(parsed, mapping){
    var rows = (parsed && parsed.rows) || [];
    var metas = (parsed && parsed.rowMeta) || [];
    var out = [];
    for(var i = 0; i < rows.length; i++){
      var row = rows[i] || [];
      var meta = metas[i] || {no:i + 1, kind:"line"};
      out.push({
        index: i,
        rowNo: meta.no,
        rowLabel: rosterRowLabel(meta),
        sid: mapping.学号 !== undefined ? trim(row[mapping.学号]) : "",
        name: mapping.姓名 !== undefined ? trim(row[mapping.姓名]) : "",
        major: mapping.专业 !== undefined ? trim(row[mapping.专业]) : "",
        status: mapping.状态 !== undefined ? trim(row[mapping.状态]) : "",
        remark: mapping.备注 !== undefined ? trim(row[mapping.备注]) : "",
        seq: mapping.序号 !== undefined ? trim(row[mapping.序号]) : ""
      });
    }
    return out;
  }
  function validateRoster(rows, opts){
    opts = opts || {};
    var idMapped = opts.idMapped !== false;
    var mode = opts.mode || "replace";
    var existing = opts.existingIds || {};
    var valid = [], invalid = [], duplicates = [];
    var seen = {};
    for(var i = 0; i < rows.length; i++){
      var r = rows[i];
      if(idMapped){
        /* 已映射学号列：空值、含非数字字符、位数不在 8-12 位，一律判为问题行 */
        if(!r.sid){
          invalid.push({row:r, reason:"学号缺失", tag:"缺失"});
          continue;
        }
        if(!/^\d+$/.test(r.sid)){
          invalid.push({row:r, reason:"学号含非数字字符", tag:"格式非法"});
          continue;
        }
        if(r.sid.length < 8 || r.sid.length > 12){
          invalid.push({row:r, reason:"学号位数应为 8-12 位（当前 " + r.sid.length + " 位）", tag:"格式非法"});
          continue;
        }
      }else if(!r.name){
        /* 未映射学号列：不校验学号，但姓名为空时该行无可导入内容 */
        invalid.push({row:r, reason:"姓名为空（未映射学号列）", tag:"缺失"});
        continue;
      }
      if(idMapped && r.sid){
        if(mode === "append" && existing[r.sid]){
          duplicates.push({row:r, reason:"与现有名单学号重复", tag:"重复"});
          continue;
        }
        if(seen[r.sid]){
          duplicates.push({row:r, reason:"与" + seen[r.sid] + "学号重复", tag:"重复"});
          continue;
        }
        seen[r.sid] = r.rowLabel;
      }
      valid.push(r);
    }
    return {valid:valid, invalid:invalid, duplicates:duplicates};
  }
  function buildImportSummary(result){
    result = result || {};
    var added = result.added || 0;
    var items = result.skipItems || [];
    return {
      added: added,
      skipped: items.length,
      total: result.total || 0,
      summaryText: "成功 " + added + " 行 / 跳过 " + items.length + " 行",
      skipItems: items
    };
  }
  function readImportMapping(root){
    var mapping = {};
    var scope = root || byId("cfPreview");
    if(!scope) return mapping;
    var sels = scope.querySelectorAll("select[data-col]");
    Array.prototype.forEach.call(sels, function(s){
      if(s.value) mapping[s.value] = parseInt(s.getAttribute("data-col"), 10);
    });
    return mapping;
  }
  function readImportMode(){
    var checked = document.querySelector('input[name="cfMode"]:checked');
    return checked ? checked.value : "replace";
  }
  function existingRosterIds(){
    var ids = {};
    (state.roster.学生 || []).forEach(function(s){
      var k = String(s.学号 || "");
      if(k) ids[k] = true;
    });
    return ids;
  }

  /* ---------------- 导入名单 ---------------- */
  function openImport(){
    var body =
      '<p class="cf-sub">支持 Excel 复制粘贴（制表符分隔）、<b>.xls / .xlsx</b> 工作簿、CSV / TSV / TXT / JSON 文件；首行可以是表头。导入后生成 <code>选课名单.json</code>。</p>' +
      '<label class="cf-field"><span>粘贴名单</span><textarea id="cfInput" rows="8" spellcheck="false" placeholder="序号,学号,姓名,专业&#10;1,2503408001,张三,信息资源管理&#10;2,2503408002,李四,图书馆学"></textarea></label>' +
      '<label class="cf-field"><span>或选择文件（.xls / .xlsx / .csv / .tsv / .txt / .json）</span><input type="file" id="cfFile" accept=".xls,.xlsx,.csv,.tsv,.txt,.json,text/csv,application/json,application/vnd.ms-excel,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"></label>' +
      '<p class="cf-sub" id="cfRepoState"></p>' +
      '<div id="cfPreview" class="cf-preview" hidden></div>';
    var foot =
      '<label class="cf-check"><input type="radio" name="cfMode" value="replace" checked> 替换现有名单</label>' +
      '<label class="cf-check"><input type="radio" name="cfMode" value="append"' + (hasRoster() ? "" : " disabled") + '> 追加到现有名单</label>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">取消</button>' +
      '<button type="button" class="cf-btn" id="cfParse">解析并预览</button>';
    var m = openModal("导入选课名单", body, foot);
    updateRepoState();

    /* A1：来源与预览态复位 */
    state.importParsed = null;
    state.importSource = "paste";
    state.importNote = "";

    /* A1：切换 replace / append 会改变判重口径，需实时重算预览 */
    Array.prototype.forEach.call(document.querySelectorAll('input[name="cfMode"]'), function(radio){
      radio.addEventListener("change", function(){
        if(state.importParsed) refreshPreview(state.importParsed);
      });
    });

    /* A1：手工粘贴时按粘贴文本计行 */
    byId("cfInput").addEventListener("input", function(){
      state.importSource = "paste";
      state.importNote = "";
    });

    byId("cfFile").addEventListener("change", function(e){
      var file = e.target.files && e.target.files[0];
      if(!file) return;
      var name = file.name.toLowerCase();
      var reader = new FileReader();
      if(/\.(xls|xlsx)$/.test(name)){
        reader.onload = function(){
          loadXlsxLib().then(function(XLSX){
            var wb = XLSX.read(new Uint8Array(reader.result), {type:"array"});
            var sheet = wb.SheetNames[0];
            if(!sheet) throw new Error("工作簿中没有工作表");
            var csv = XLSX.utils.sheet_to_csv(wb.Sheets[sheet], {blankrows:false});
            byId("cfInput").value = csv;
            /* A1：xlsx 转换后原始空行已丢失，行号只能按转换后内容计 */
            state.importSource = "xlsx";
            state.importNote = "行号按转换后内容计行：.xlsx 转为 CSV 时已跳过空行，无法还原 Excel 原始行号。";
            toast("已读取工作表“" + sheet + "”，请点击“解析并预览”");
          }).catch(function(err){
            toast("Excel 读取失败：" + err.message + "；可另存为 CSV 后导入", "warn");
          });
        };
        reader.onerror = function(){ toast("文件读取失败", "warn"); };
        reader.readAsArrayBuffer(file);
        return;
      }
      reader.onload = function(){
        byId("cfInput").value = String(reader.result || "");
        /* A1：文本类文件保留原始行结构，行号与文件实际行号一致 */
        state.importSource = "file";
        state.importNote = "";
        toast("文件已读入，请点击“解析并预览”");
      };
      reader.onerror = function(){ toast("文件读取失败", "warn"); };
      reader.readAsText(file, "UTF-8");
    });
    byId("cfParse").addEventListener("click", function(){
      var text = byId("cfInput").value;
      if(!text.trim()){ toast("请先粘贴名单或选择文件", "warn"); return; }
      var parsed;
      try { parsed = parseRosterText(text); }
      catch(err){ toast(err.message, "warn"); return; }
      if(!parsed.rows.length){ toast("没有读到数据行", "warn"); return; }
      renderPreview(parsed);
    });
  }
  function renderPreview(parsed){
    var box = byId("cfPreview");
    if(!box) return;
    state.importParsed = parsed;
    var guess = guessMapping(parsed);
    var keys = ["序号", "学号", "姓名", "专业", "状态", "备注"];
    var selects = parsed.header.map(function(h, i){
      return "<td>" +
        '<select data-col="' + i + '" aria-label="第' + (i + 1) + '列映射">' +
        '<option value="">不使用</option>' +
        keys.map(function(k){ return '<option value="' + k + '"' + (guess[k] === i ? " selected" : "") + '>' + k + "</option>"; }).join("") +
        "</select></td>";
    }).join("");
    /* thead 两行均带一个行号占位列，保证下方数据列与源列对齐 */
    var head = '<tr><th class="cf-pv-lineno"></th>' + selects + "</tr>" +
      '<tr><th class="cf-pv-lineno">行号</th>' + parsed.header.map(function(h){ return "<th>" + esc(h) + "</th>"; }).join("") + "</tr>";
    box.innerHTML =
      '<div class="cf-preview-head">识别到 ' + parsed.rows.length + " 行 · 请在第一行下拉框确认列对应关系（下方预览前 8 行）</div>" +
      '<div class="cf-table-scroll"><table class="cf-table cf-preview-table"><thead>' + head + '</thead><tbody id="cfPvBody"></tbody></table></div>' +
      '<div id="cfPvSum"></div>' +
      '<button type="button" class="cf-btn" id="cfConfirm">确认导入</button>';
    box.hidden = false;

    /* A1：只重绘 tbody 与汇总区，thead 的映射下拉及其事件保持不变 */
    Array.prototype.forEach.call(box.querySelectorAll("select[data-col]"), function(sel){
      sel.addEventListener("change", function(){ refreshPreview(parsed); });
    });
    byId("cfConfirm").addEventListener("click", function(){ confirmImport(parsed); });
    refreshPreview(parsed);
    box.scrollIntoView({behavior:"smooth", block:"nearest"});
  }
  function refreshPreview(parsed){
    var box = byId("cfPreview");
    if(!box || !parsed) return;
    var body = byId("cfPvBody"), sumBox = byId("cfPvSum");
    if(!body || !sumBox) return;

    /* 始终从当前 DOM 读取映射与模式（兜底规则与 confirmImport 保持一致） */
    var mapping = readImportMapping(box);
    var mode = readImportMode();
    if(mode === "append" && !hasRoster()) mode = "replace";
    var rows = projectRosterRows(parsed, mapping);
    var vr = validateRoster(rows, {
      idMapped: mapping.学号 !== undefined,
      mode: mode,
      existingIds: existingRosterIds()
    });

    var issMap = {};
    vr.invalid.forEach(function(p){ issMap[p.row.index] = {kind:"bad", tag:p.tag, reason:p.reason}; });
    vr.duplicates.forEach(function(p){ issMap[p.row.index] = {kind:"dup", tag:p.tag, reason:p.reason}; });
    var issueCol = mapping.学号 !== undefined ? mapping.学号 : (mapping.姓名 !== undefined ? mapping.姓名 : 0);

    var html = rows.slice(0, 8).map(function(r){
      var iss = issMap[r.index];
      var cells = (parsed.rows[r.index] || []).map(function(c, j){
        var txt = esc(c);
        if(mapping.专业 !== undefined && j === mapping.专业 && !trim(c)){
          txt = '<span class="cf-pv-miss">未填写</span>';
        }
        if(iss && j === issueCol){
          /* 表格内直接写明完整原因：与第 x 行重复 / 学号含非数字字符 / 学号位数应为 8-12 位 / 学号缺失 */
          txt += ' <span class="cf-pv-tag cf-pv-tag-' + (iss.kind === "dup" ? "dup" : "bad") + '" title="' + esc(iss.reason) + '">' + esc(iss.reason) + "</span>";
        }
        return "<td>" + txt + "</td>";
      }).join("");
      var cls = iss ? ' class="cf-pv-row cf-pv-' + (iss.kind === "dup" ? "dup" : "bad") + '"' : "";
      return "<tr" + cls + '><td class="cf-pv-lineno">' + esc(r.rowLabel) + "</td>" + cells + "</tr>";
    }).join("");
    body.innerHTML = html;

    var skipItems = vr.invalid.concat(vr.duplicates).map(function(p){
      return {rowNo:p.row.rowNo, label:p.row.rowLabel, reason:p.reason, tag:p.tag};
    }).sort(function(a, b){ return a.rowNo - b.rowNo; });
    var summ = buildImportSummary({added:vr.valid.length, total:rows.length, skipItems:skipItems});

    var s = '<div class="cf-sum"><div class="cf-sum-title">' + esc(summ.summaryText) + "</div>";
    s += '<div class="cf-sum-line">共解析 ' + rows.length + " 行" +
      (rows.length > 8 ? "（表格仅预览前 8 行，问题行在下方明细中完整列出）" : "") + "</div>";
    if(mapping.学号 === undefined){
      s += '<div class="cf-sum-line">未映射学号列，按姓名导入，未进行学号格式校验。</div>';
    }
    if(state.importNote) s += '<div class="cf-pv-note">' + esc(state.importNote) + "</div>";
    if(skipItems.length){
      s += '<details class="cf-sum-detail"><summary>查看跳过明细（' + skipItems.length + " 行）</summary>" +
        '<ul class="cf-sum-list">' + skipItems.map(function(it){
          return '<li class="cf-sum-item">' + esc(it.label + "：" + it.reason) + "</li>";
        }).join("") + "</ul></details>";
    }
    s += "</div>";
    sumBox.innerHTML = s;
  }
  function confirmImport(parsed){
    /* A1：始终从当前 DOM 重新读取列映射与导入模式 */
    var mapping = readImportMapping(byId("cfPreview"));
    if(mapping.学号 === undefined && mapping.姓名 === undefined){
      toast("请至少指定“学号”或“姓名”列", "warn"); return;
    }
    var mode = readImportMode();
    if(mode === "append" && !hasRoster()) mode = "replace";

    /* A1：预览与导入共用同一套校验，保证预览结论与导入结果一致 */
    var rows = projectRosterRows(parsed, mapping);
    var vr = validateRoster(rows, {
      idMapped: mapping.学号 !== undefined,
      mode: mode,
      existingIds: existingRosterIds()
    });

    var list = mode === "append" ? state.roster.学生.slice() : [];
    var added = 0;
    vr.valid.forEach(function(r){
      list.push({
        序号: r.seq || (list.length + 1),
        /* 已映射学号列时 r.sid 必为合法学号；未映射时沿用「—序号」兜底 */
        学号: r.sid || ("—" + (list.length + 1)),
        姓名: r.name || "（未填）",
        /* A1：专业为空（trim 后）统一写入「未填写」，只作用于本次导入 */
        专业: r.major || "未填写",
        状态: STATUS.indexOf(r.status) > -1 ? r.status : "正常",
        备注: r.remark
      });
      added++;
    });

    var skipItems = vr.invalid.concat(vr.duplicates).map(function(p){
      return {rowNo:p.row.rowNo, label:p.row.rowLabel, reason:p.reason, tag:p.tag};
    }).sort(function(a, b){ return a.rowNo - b.rowNo; });
    var summary = buildImportSummary({added:added, total:rows.length, skipItems:skipItems});

    /* A1：只有 0 条有效行时才阻止写入；问题行是逐行跳过，不是整批阻止 */
    if(!added){
      toast("没有可导入的有效行，请检查列映射" +
        (skipItems.length ? "（" + skipItems.map(function(it){ return it.label + " " + it.reason; }).join("；") + "）" : ""),
        "warn");
      return;
    }
    list.forEach(function(s, i){ s.序号 = i + 1; });
    state.roster.学生 = list;
    state.roster.更新时间 = new Date().toLocaleString("zh-CN");
    saveLocal();
    var json = rosterJson();
    downloadJson(json);
    showImportSuccess(summary, json);
  }
  function showImportSuccess(summary, json){
    var m = state.modal;
    var summ = summary || buildImportSummary({added:0, total:0, skipItems:[]});
    m.querySelector(".cf-modal-title").textContent = "导入完成";
    /* A1：导入结果给出「成功 N 行 / 跳过 M 行」与可展开的跳过明细 */
    var skipHtml = "";
    if(summ.skipItems.length){
      skipHtml = '<details class="cf-sum-detail"><summary>查看跳过明细（' + summ.skipItems.length + " 行）</summary>" +
        '<ul class="cf-sum-list">' + summ.skipItems.map(function(it){
          return '<li class="cf-sum-item">' + esc(it.label + "：" + it.reason) + "</li>";
        }).join("") + "</ul></details>";
    }
    m.querySelector(".cf-modal-body").innerHTML =
      '<div class="cf-ok"><b>✓ ' + esc(summ.summaryText) + "</b>" +
      "<p>已生成 <code>选课名单.json</code>，包含序号、学号、姓名、专业（另含状态、备注），并自动下载了一份。</p>" +
      skipHtml +
      '<p class="cf-sub">点击下方「上传到线上仓库」，用有写权限的 GitHub 令牌即可把 <code>选课名单.json</code> 直接提交到线上仓库；也可写入本地目录或下载后手动提交。</p></div>' +
      '<pre class="cf-json-preview">' + esc(json.slice(0, 1200)) + (json.length > 1200 ? "\n…" : "") + "</pre>";
    m.querySelector(".cf-modal-foot").innerHTML =
      '<button type="button" class="cf-btn" data-cf-modal="save">上传到线上仓库</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="localSave">写入本地目录</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="download">重新下载 JSON</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="roster">查看全班名单</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭</button>';
    wireFoot();
  }

  /* ---------------- 全班名单与考勤状态 ---------------- */
  function statsHtml(){
    var c = {全部:state.roster.学生.length};
    STATUS.forEach(function(s){ c[s] = 0; });
    state.roster.学生.forEach(function(s){
      var k = STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常";
      c[k]++;
    });
    var keys = ["全部"].concat(STATUS);
    return '<div class="cf-stats">' + keys.map(function(k){
      return '<span class="cf-stat">' + k + " <b>" + c[k] + "</b></span>";
    }).join("") + "</div>";
  }
  function rowsHtml(){
    var kw = state.rosterView.keyword.toLowerCase();
    var filter = state.rosterView.filter;
    var rows = [];
    state.roster.学生.forEach(function(s, i){
      if(filter !== "全部" && (STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常") !== filter) return;
      var hay = [s.序号, s.学号, s.姓名, s.专业, s.备注].join(" ").toLowerCase();
      if(kw && hay.indexOf(kw) < 0) return;
      rows.push({i:i, s:s});
    });
    if(!rows.length) return '<tr><td colspan="6" class="cf-empty">没有符合条件的学生</td></tr>';
    return rows.map(function(r){
      var s = r.s, st = STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常";
      return "<tr>" +
        "<td>" + esc(s.序号) + "</td>" +
        "<td>" + esc(s.学号) + "</td>" +
        "<td><b>" + esc(s.姓名) + "</b></td>" +
        "<td>" + esc(s.专业) + "</td>" +
        '<td><select class="cf-status cf-s-' + STATUS_CODE[st] + '" data-status="' + r.i + '" aria-label="' + esc(s.姓名) + '的考勤状态">' +
          STATUS.map(function(k){ return '<option value="' + k + '"' + (k === st ? " selected" : "") + ">" + k + "</option>"; }).join("") +
        "</select></td>" +
        '<td><input class="cf-remark" data-remark="' + r.i + '" value="' + esc(s.备注) + '" placeholder="备注" aria-label="' + esc(s.姓名) + '的备注"></td>' +
      "</tr>";
    }).join("");
  }
  function refreshRosterRows(){
    var m = state.modal;
    if(!m || m.hidden) return;
    var body = m.querySelector(".cf-modal-body");
    var tbody = byId("cfRosterRows");
    if(!body || !tbody) return;
    tbody.innerHTML = rowsHtml();
    var stats = byId("cfStats");
    if(stats) stats.innerHTML = statsHtml();
    Array.prototype.forEach.call(body.querySelectorAll(".cf-chip"), function(chip){
      chip.classList.toggle("on", chip.getAttribute("data-filter") === state.rosterView.filter);
    });
  }
  function openRoster(){
    state.rosterView = {filter:"全部", keyword:""};
    var body =
      '<div id="cfStats">' + statsHtml() + "</div>" +
      '<div class="cf-toolbar"><input id="cfSearch" class="cf-search" type="search" placeholder="搜索学号 / 姓名 / 专业" aria-label="搜索名单">' +
      '<div class="cf-chips">' + ["全部"].concat(STATUS).map(function(k){
        return '<button type="button" class="cf-chip' + (k === "全部" ? " on" : "") + '" data-filter="' + k + '">' + k + "</button>";
      }).join("") + "</div></div>" +
      '<div class="cf-table-scroll"><table class="cf-table"><thead><tr>' +
        "<th>序号</th><th>学号</th><th>姓名</th><th>专业</th><th>状态</th><th>备注</th>" +
      "</tr></thead><tbody id=\"cfRosterRows\">" + rowsHtml() + "</tbody></table></div>" +
      '<p class="cf-sub" id="cfRepoState"></p>' +
      '<p class="cf-sub">状态与备注保存在本机浏览器；上传到线上仓库后全班可见。更新时间：' + esc(state.roster.更新时间 || "—") + "</p>";
    var foot =
      '<button type="button" class="cf-btn" data-cf-modal="save">上传到线上仓库</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="localSave">写入本地目录</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="download">下载 JSON</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="rebind">换本地目录</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="reload">从仓库载入</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="import">重新导入</button>' +
      '<button type="button" class="cf-btn danger" data-cf-modal="clear">清空名单</button>';
    var m = openModal("全班名单 · 考勤标记", body, foot);
    updateRepoState();
    var mb = m.querySelector(".cf-modal-body");
    mb.addEventListener("input", function(e){
      if(e.target.id === "cfSearch"){
        state.rosterView.keyword = e.target.value.trim();
        refreshRosterRows();
      }
      if(e.target.matches && e.target.matches("[data-remark]")){
        var i = parseInt(e.target.getAttribute("data-remark"), 10);
        if(state.roster.学生[i]){
          state.roster.学生[i].备注 = e.target.value;
          state.roster.更新时间 = new Date().toLocaleString("zh-CN");
          saveLocal();
        }
      }
    });
    mb.addEventListener("change", function(e){
      if(!e.target.matches || !e.target.matches("[data-status]")) return;
      var i = parseInt(e.target.getAttribute("data-status"), 10);
      var s = state.roster.学生[i];
      if(!s) return;
      s.状态 = e.target.value;
      s.备注 = s.备注 || "";
      state.roster.更新时间 = new Date().toLocaleString("zh-CN");
      saveLocal();
      e.target.className = "cf-status cf-s-" + (STATUS_CODE[s.状态] || "other");
      refreshRosterRows();
      toast(s.姓名 + " 已标记为“" + s.状态 + "”");
    });
    mb.addEventListener("click", function(e){
      var chip = e.target.closest ? e.target.closest("[data-filter]") : null;
      if(!chip) return;
      state.rosterView.filter = chip.getAttribute("data-filter");
      refreshRosterRows();
    });
  }

  /* ---------------- 云端师生互动 ---------------- */
  function hasCloud(){ return !!cloud(); }
  function liveIdentity(){ return hasCloud() ? cloud().getIdentity() : null; }

  function openLiveEntry(){
    if(!hasCloud()){ toast("互动模块未加载", "warn"); return; }
    var id = liveIdentity();
    if(id){ openLivePanel(); return; }
    var body =
      '<p class="cf-sub">输入课堂号与昵称即可进入；同一课堂号内学生弹幕与答题实时汇聚到教师端（约 2 秒同步）。</p>' +
      '<label class="cf-field"><span>身份</span><select id="cfLiveRole">' +
        '<option value="student">学生（发弹幕 / 答题）</option>' +
        '<option value="teacher">教师（发布题目 / 管理弹幕）</option>' +
      '</select></label>' +
      '<label class="cf-field"><span>课堂号</span><input id="cfLiveRoom" type="text" maxlength="24" value="' + esc(cloud().config.defaultRoom) + '" placeholder="ISAD"></label>' +
      '<label class="cf-field"><span>昵称 / 姓名</span><input id="cfLiveName" type="text" maxlength="40" placeholder="例如：张三"></label>' +
      '<div id="cfTeacherGate" hidden><label class="cf-field"><span>教师口令</span><input id="cfTeacherCode" type="password" autocomplete="off" placeholder="教师演示口令"></label>' +
      '<p class="cf-sub">教师口令仅用于本机切换演示角色，不写入云端、不作安全鉴权。</p></div>';
    var foot =
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">取消</button>' +
      '<button type="button" class="cf-btn" data-cf-modal="liveEnter">进入课堂</button>';
    openModal("进入课堂互动", body, foot);
    var role = byId("cfLiveRole");
    role.addEventListener("change", function(){ byId("cfTeacherGate").hidden = role.value !== "teacher"; });
  }
  function enterLive(){
    var role = byId("cfLiveRole").value;
    var room = byId("cfLiveRoom").value.trim();
    var name = byId("cfLiveName").value.trim();
    if(!name){ toast("请输入昵称", "warn"); return; }
    if(role === "teacher" && !cloud().checkTeacherCode(byId("cfTeacherCode").value)){
      toast("教师口令不正确", "warn"); return;
    }
    cloud().setIdentity(role, room, name);
    startLiveSync();
    openLivePanel();
    toast("已进入课堂：" + (room || cloud().config.defaultRoom));
  }
  function stopLiveSync(){
    if(state.live.dmStop){ state.live.dmStop(); state.live.dmStop = null; }
    if(state.live.qStop){ state.live.qStop(); state.live.qStop = null; }
  }
  function startLiveSync(){
    stopLiveSync();
    var id = liveIdentity();
    if(!id || !hasCloud()) return;
    state.live.lastDm = 0;
    state.live.lastQ = 0;
    state.live.dmStop = cloud().poll(function(){
      return cloud().fetchDanmaku(state.live.lastDm).then(function(rows){
        if(!rows.length) return;
        rows.forEach(function(r){
          state.live.lastDm = Math.max(state.live.lastDm, r.id);
          if(r.visible !== false && (id.role === "teacher" || r.nickname !== id.nickname)) shoot(r.content);
        });
        if(id.role === "teacher") refreshTeacherList();
      });
    });
    state.live.qStop = cloud().poll(function(){
      return cloud().fetchQuestions(state.live.lastQ).then(function(rows){
        if(!rows.length) return;
        rows.forEach(function(r){ state.live.lastQ = Math.max(state.live.lastQ, r.id); });
        if(id.role === "student") showIncomingQuestion(rows[rows.length - 1]);
        else refreshTeacherList();
      });
    });
  }
  function refreshTeacherList(){
    var m = state.modal;
    if(!m || m.hidden) return;
    var box = byId("cfLiveDmList");
    if(box){
      cloud().fetchDanmaku(0, 100).then(function(rows){
        box.innerHTML = rows.length ? rows.slice().reverse().map(function(r){
          return '<div class="cf-dm-row"><span class="cf-dm-nick">' + esc(r.nickname) + "</span>" +
            '<span class="cf-dm-text">' + esc(r.content) + "</span>" +
            (r.visible !== false ? '<button type="button" class="cf-dm-hide" data-hide="' + r.id + '">隐藏</button>' : '<span class="cf-dm-hidden">已隐藏</span>') +
            "</div>";
        }).join("") : '<div class="cf-empty">暂无弹幕</div>';
      }).catch(function(){});
    }
    var qbox = byId("cfLiveQuestionList");
    if(qbox){
      cloud().fetchQuestions(0, {withAnswer:true}).then(function(rows){
        cacheQMeta(rows);   /* A4：暂存题干/选项/标准答案，统计时优先取缓存 */
        qbox.innerHTML = rows.length ? rows.slice().reverse().map(function(r){
          var opts = parseOptions(r.options);
          return '<div class="cf-q-row"><b>#' + r.id + " " + esc(r.stem) + "</b>" +
            '<span class="cf-sub">' + opts.map(function(o, i){ return "ABCD"[i] + ". " + esc(o); }).join(" · ") + "</span>" +
            '<button type="button" class="cf-btn ghost" data-stats="' + r.id + '">答题统计</button>' +
            '<button type="button" class="cf-btn ghost" data-withdraw="' + r.id + '">撤回</button></div>';
        }).join("") : '<div class="cf-empty">暂无已发布题目</div>';
      }).catch(function(){});
    }
  }
  function parseOptions(raw){
    if(Array.isArray(raw)) return raw;
    try { var a = JSON.parse(raw || "[]"); return Array.isArray(a) ? a : []; } catch(e){ return []; }
  }
  function openLivePanel(){
    var id = liveIdentity();
    if(!id) return openLiveEntry();
    if(id.role === "teacher") openTeacherPanel(id);
    else openStudentPanel(id);
  }
  function openTeacherPanel(id){
    var body =
      '<div class="cf-live-head"><span class="cf-badge teacher">教师端</span> 课堂 ' + esc(id.room || cloud().config.defaultRoom) + ' · ' + esc(id.nickname) +
      ' <button type="button" class="cf-btn ghost" data-cf-modal="liveSwitch">切换身份</button></div>' +
      '<h4 class="cf-h4">发布随堂题</h4>' +
      '<label class="cf-field"><span>题干</span><textarea id="cfQStem" rows="2" maxlength="500" placeholder="例如：需求分析阶段的核心产出是什么？"></textarea></label>' +
      '<label class="cf-field"><span>选项（每行一个，A/B/C/D）</span><textarea id="cfQOpts" rows="4" placeholder="需求规格说明书&#10;项目计划&#10;测试报告&#10;用户手册"></textarea></label>' +
      '<label class="cf-field"><span>正确答案</span><select id="cfQAnswer"><option value="0">A</option><option value="1">B</option><option value="2">C</option><option value="3">D</option></select></label>' +
      '<button type="button" class="cf-btn" data-cf-modal="livePublish">发布题目</button>' +
      '<h4 class="cf-h4">弹幕管理</h4><div id="cfLiveDmList" class="cf-live-list"><div class="cf-empty">加载中…</div></div>' +
      '<h4 class="cf-h4">已发布题目</h4><div id="cfLiveQuestionList" class="cf-live-list"><div class="cf-empty">加载中…</div></div>';
    var foot = '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭</button>';
    openModal("课堂互动 · 教师端", body, foot);
    refreshTeacherList();
    var mb = state.modal.querySelector(".cf-modal-body");
    mb.addEventListener("click", function(e){
      var t = e.target;
      if(t.matches && t.matches("[data-hide]")){
        cloud().hideDanmaku(t.getAttribute("data-hide")).then(function(){ toast("已隐藏该弹幕"); refreshTeacherList(); }).catch(function(err){ toast(err.message, "warn"); });
      }
      if(t.matches && t.matches("[data-withdraw]")){
        cloud().withdrawQuestion(t.getAttribute("data-withdraw")).then(function(){ toast("题目已撤回"); refreshTeacherList(); }).catch(function(err){ toast(err.message, "warn"); });
      }
      if(t.matches && t.matches("[data-stats]")) showStats(t.getAttribute("data-stats"));
    });
  }
  /* ---------------- A4 答题统计：口径计算、渲染与 CSV 导出 ----------------
     口径约定（与 D4 §3.3 / §1.5.8 一致）：
       - total  = 接口返回的作答记录总数（fetchAnswers 单题上限 500 条）
       - valid  = choice 归一后落在 0–3 的记录数，是占比与正确率的唯一分母
       - invalid= total − valid，UI 与 CSV 单列，不稀释占比
       - 正确率 = (choice == answer_index 的有效作答数) / valid
     answer_index 的来源优先级：
       ① refreshTeacherList 缓存的题目列表（含 answer_index 的 fetchQuestions）
       ② fetchQuestionById 兜底
       ③ 都取不到 → 显示「未设置标准答案」，正确率留空，不报错
  ------------------------------------------------------------------ */
  function statChoiceIndex(v){
    if(v === null || v === undefined || v === "") return -1;
    var n = Number(v);
    if(!isFinite(n)) return -1;
    if(Math.floor(n) !== n) return -1;
    if(n < 0 || n > 3) return -1;
    return n;
  }
  /* 从题目元信息取标准答案下标；缺字段或非法一律返回 null（不返回 0，0 是合法答案 A） */
  function statAnswerIndex(meta){
    if(!meta) return null;
    var raw = meta.answer_index;
    if(raw === null || raw === undefined || raw === "") return null;
    var n = Number(raw);
    if(!isFinite(n) || Math.floor(n) !== n) return -1;
    if(n < 0 || n > 3) return -1;
    return n;
  }
  function cacheQMeta(rows){
    if(!rows || !rows.length) return;
    rows.forEach(function(r){
      if(!r || r.id === undefined || r.id === null) return;
      var key = String(r.id);
      if(!state.qmeta[key]) state.qmetaOrder.push(key);
      state.qmeta[key] = {id:r.id, stem:r.stem, options:r.options, answer_index:r.answer_index};
    });
    while(state.qmetaOrder.length > 200){
      var old = state.qmetaOrder.shift();
      delete state.qmeta[old];
    }
  }
  function cachedQMeta(qid){
    return state.qmeta[String(qid)] || null;
  }
  /* 取题目元信息：缓存优先，接口兜底；取不到返回 null（不抛错） */
  function resolveQMeta(qid){
    var hit = cachedQMeta(qid);
    if(hit) return Promise.resolve(hit);
    var c = cloud();
    if(!c || typeof c.fetchQuestionById !== "function") return Promise.resolve(null);
    return c.fetchQuestionById(qid).then(function(rows){
      if(!rows || !rows.length) return null;
      cacheQMeta(rows);
      return state.qmeta[String(qid)] || null;
    }).catch(function(){ return null; });
  }
  function computeStats(rows, answerIndex){
    var counts = [0, 0, 0, 0];
    var total = 0, valid = 0, invalid = 0, correct = 0;
    (rows || []).forEach(function(r){
      total++;
      var c = statChoiceIndex(r ? r.choice : null);
      if(c < 0){ invalid++; return; }
      counts[c]++;
      valid++;
      if(answerIndex !== null && answerIndex >= 0 && c === answerIndex) correct++;
    });
    var rate = null;
    if(valid > 0 && answerIndex !== null && answerIndex >= 0) rate = correct / valid;
    return {
      counts: counts, total: total, valid: valid, invalid: invalid,
      correct: correct, rate: rate, answerIndex: (answerIndex === null || answerIndex < 0) ? null : answerIndex,
      hasAnswer: !(answerIndex === null || answerIndex < 0),
      mayBeTruncated: total >= 500
    };
  }
  function statLetter(i){ return "ABCD"[i]; }
  function statPct(n, denom){
    if(!denom) return "—";
    return (Math.round(n * 1000 / denom) / 10).toFixed(1) + "%";
  }
  /* CSV 单元格：防公式注入（= + - @ 及前导空白/制表符），再做 RFC4180 引号转义 */
  function csvCell(v){
    var s = (v === null || v === undefined) ? "" : String(v);
    if(/^[\s]*[=+\-@]/.test(s) || /^[\t\r]/.test(s)) s = "'" + s;
    if(/[",\r\n]/.test(s)) s = '"' + s.replace(/"/g, '""') + '"';
    return s;
  }
  function buildStatsCsv(meta, rows, st){
    var qid = meta && meta.id !== undefined && meta.id !== null ? meta.id : "";
    var stem = (meta && meta.stem) ? meta.stem : "";
    var opts = parseOptions(meta ? meta.options : null);
    var ansText = st.hasAnswer ? statLetter(st.answerIndex) : "未设置标准答案";
    var rateText = "无法计算";
    if(st.hasAnswer && st.valid > 0) rateText = (Math.round(st.rate * 1000) / 10).toFixed(1) + "%";
    else if(!st.hasAnswer) rateText = "未设置标准答案";
    var note = "";
    if(st.total === 0) note = "暂无作答";
    else if(st.valid === 0) note = "有效作答为 0，无法计算正确率";
    if(st.mayBeTruncated) note = note ? note + "；已达 500 条上限，统计可能不完整" : "已达 500 条上限，统计可能不完整";
    var head = ["题目ID", "题干", "A选项人数", "A选项占比", "B选项人数", "B选项占比",
                "C选项人数", "C选项占比", "D选项人数", "D选项占比",
                "有效作答数", "总作答数", "无效作答数", "正确率", "标准答案", "导出时间", "备注"];
    var row = [qid, stem,
      st.counts[0], statPct(st.counts[0], st.valid),
      st.counts[1], statPct(st.counts[1], st.valid),
      st.counts[2], statPct(st.counts[2], st.valid),
      st.counts[3], statPct(st.counts[3], st.valid),
      st.valid, st.total, st.invalid, rateText, ansText, statNowText(), note];
    return "\uFEFF" + head.map(csvCell).join(",") + "\r\n" + row.map(csvCell).join(",") + "\r\n";
  }
  function statNowText(){
    var d = new Date();
    function p(n){ return (n < 10 ? "0" : "") + n; }
    return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate()) + " " +
           p(d.getHours()) + ":" + p(d.getMinutes()) + ":" + p(d.getSeconds());
  }
  function statFileStamp(){
    var d = new Date();
    function p(n){ return (n < 10 ? "0" : "") + n; }
    return d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + "-" + p(d.getHours()) + p(d.getMinutes()) + p(d.getSeconds());
  }
  function downloadCsv(text, filename){
    try {
      var blob = new Blob([text], {type:"text/csv;charset=utf-8"});
      var url = URL.createObjectURL(blob);
      var a = document.createElement("a");
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(function(){ URL.revokeObjectURL(url); }, 1500);
      return true;
    } catch(e){ return false; }
  }
  function exportStatsCsv(){
    var s = state.stats;
    if(!s){ toast("暂无可导出的统计数据", "warn"); return; }
    var csv = buildStatsCsv(s.meta, s.rows, s.st);
    var name = "统计_题目" + s.qid + "_" + statFileStamp() + ".csv";
    if(downloadCsv(csv, name)) toast("已导出 " + name);
    else toast("导出失败，请检查浏览器下载权限", "warn");
  }
  function renderStatsBody(qid, meta, rows, st){
    var opts = parseOptions(meta ? meta.options : null);
    var head = '<p class="cf-sub">题目 #' + esc(qid) +
      (meta && meta.stem ? " · " + esc(meta.stem) : "") +
      (opts.length ? " · " + esc(opts.map(function(o, i){ return statLetter(i) + "." + o; }).join("  ")) : "") + "</p>";

    if(st.total === 0){
      return head +
        '<div class="cf-st4-empty">' +
          '<div class="cf-empty">暂无作答</div>' +
          '<p class="cf-sub">该题当前还没有学生提交答案。学生作答后点击「刷新」即可查看最新统计。</p>' +
          '<button type="button" class="cf-btn" id="cfStatsRefresh">刷新</button>' +
        '</div>';
    }

    var bars = ["A", "B", "C", "D"].map(function(k, i){
      var p = st.valid ? Math.round(st.counts[i] * 1000 / st.valid) / 10 : 0;
      return '<div class="cf-st4-row">' +
        '<span class="cf-st4-key">' + k + (opts[i] ? " · " + esc(opts[i]) : "") + "</span>" +
        '<span class="cf-st4-bar"><i style="width:' + p + '%"></i></span>' +
        '<span class="cf-st4-val"><b>' + st.counts[i] + "</b> 人 " + statPct(st.counts[i], st.valid) + "</span>" +
        "</div>";
    }).join("");

    var rateLine;
    if(!st.hasAnswer){
      rateLine = '<span class="cf-st4-na">未设置标准答案</span>';
    } else if(st.valid === 0){
      rateLine = '<span class="cf-st4-na">无法计算</span>';
    } else {
      rateLine = '<b>' + (Math.round(st.rate * 1000) / 10).toFixed(1) + "%</b>（" + st.correct + " / " + st.valid + "）" +
                 ' <span class="cf-st4-ans">标准答案 ' + statLetter(st.answerIndex) + "</span>";
    }

    var warn = st.invalid > 0
      ? '<p class="cf-st4-warn">无效作答 ' + st.invalid + " 份（选项不在 A–D 范围内，未计入占比与正确率）</p>"
      : "";
    var trunc = st.mayBeTruncated
      ? '<p class="cf-st4-warn">已达 500 条上限，统计可能不完整</p>'
      : "";

    var recent = rows.slice(-20).map(function(r){
      var c = statChoiceIndex(r ? r.choice : null);
      var txt = c < 0 ? "无效" : statLetter(c);
      return '<div class="cf-dm-row"><span class="cf-dm-nick">' + esc(r.display_name) + "</span>" +
             '<span class="cf-dm-text' + (c < 0 ? " cf-st4-invalid" : "") + '">' + txt + "</span></div>";
    }).join("");

    return head +
      '<p class="cf-sub">有效作答 <b>' + st.valid + "</b> 份 / 总作答 <b>" + st.total + "</b> 份</p>" +
      warn + trunc +
      '<div class="cf-st4-bars">' + bars + "</div>" +
      '<p class="cf-st4-rate">正确率 ' + rateLine + "</p>" +
      '<h4 class="cf-h4">最近作答（最多 20 条）</h4>' +
      '<div class="cf-live-list">' + recent + "</div>";
  }
  function showStats(qid){
    Promise.all([
      cloud().fetchAnswers(qid),
      resolveQMeta(qid)
    ]).then(function(res){
      var rows = res[0] || [];
      var meta = res[1] || null;
      var st = computeStats(rows, statAnswerIndex(meta));
      state.stats = {qid:qid, meta:meta, rows:rows, st:st};
      var body = renderStatsBody(qid, meta, rows, st);
      var foot = '<button type="button" class="cf-btn" id="cfStatsExport">导出 CSV</button>' +
        '<button type="button" class="cf-btn ghost" id="cfStatsRefreshFoot">刷新</button>' +
        '<button type="button" class="cf-btn ghost" data-cf-modal="liveBack">返回教师端</button>';
      openModal("答题统计", body, foot);
      var be = byId("cfStatsExport"), bf = byId("cfStatsRefreshFoot"), bb = byId("cfStatsRefresh");
      if(be) be.addEventListener("click", exportStatsCsv);
      if(bf) bf.addEventListener("click", function(){ showStats(qid); });
      if(bb) bb.addEventListener("click", function(){ showStats(qid); });
    }).catch(function(err){ toast(err.message, "warn"); });
  }
  function openStudentPanel(id){
    var body =
      '<div class="cf-live-head"><span class="cf-badge">学生端</span> 课堂 ' + esc(id.room || cloud().config.defaultRoom) + ' · ' + esc(id.nickname) +
      ' <button type="button" class="cf-btn ghost" data-cf-modal="liveSwitch">切换身份</button></div>' +
      '<label class="cf-field"><span>发送弹幕到教师端</span><input id="cfLiveDmText" type="text" maxlength="200" placeholder="输入弹幕，回车发送"></label>' +
      '<button type="button" class="cf-btn" data-cf-modal="liveSend">发送弹幕</button>' +
      '<h4 class="cf-h4">当前题目</h4><div id="cfLiveQuestion" class="cf-q-card"><div class="cf-empty">等待教师发布题目…</div></div>' +
      '<p class="cf-sub">弹幕与题目每 2 秒自动同步；无需刷新页面。</p>';
    openModal("课堂互动 · 学生端", body, '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭</button>');
    var f = byId("cfLiveDmText");
    f.addEventListener("keydown", function(e){ if(e.key === "Enter"){ e.preventDefault(); sendLive(); } });
  }
  function sendLive(){
    var f = byId("cfLiveDmText");
    if(!f || !f.value.trim()){ toast("请输入弹幕内容", "warn"); return; }
    var text = f.value.trim();
    cloud().sendDanmaku(text).then(function(){ f.value = ""; shoot(text); f.focus(); }).catch(function(err){ toast(err.message, "warn"); });
  }
  function showIncomingQuestion(q){
    var box = byId("cfLiveQuestion");
    if(!box) return;
    if(state.live.currentQ === q.id) return;
    state.live.currentQ = q.id;
    var opts = parseOptions(q.options);
    box.innerHTML = '<div class="cf-q-stem">#' + q.id + " " + esc(q.stem) + "</div>" +
      opts.map(function(o, i){
        return '<button type="button" class="cf-q-opt" data-answer="' + q.id + ":" + i + '">' + "ABCD"[i] + ". " + esc(o) + "</button>";
      }).join("");
    var mb = state.modal && state.modal.querySelector(".cf-modal-body");
    if(!mb) return;
    mb.onclick = function(e){
      var b = e.target.closest ? e.target.closest("[data-answer]") : null;
      if(!b) return;
      var parts = b.getAttribute("data-answer").split(":");
      cloud().submitAnswer(parts[0], parts[1]).then(function(){
        toast("已提交答案 " + "ABCD"[parseInt(parts[1], 10)]);
        Array.prototype.forEach.call(box.querySelectorAll(".cf-q-opt"), function(x){ x.classList.remove("picked"); });
        b.classList.add("picked");
      }).catch(function(err){ toast(err.message, "warn"); });
    };
  }

  /* ---------------- 弹幕 ---------------- */
  function shoot(text){
    var layer = byId("cfDanmaku");
    if(!layer || layer.hidden || !text) return;
    var item = document.createElement("span");
    item.className = "cf-danmaku-item";
    item.textContent = text;
    item.style.top = (6 + Math.random() * 76) + "%";
    item.style.animationDuration = (10 + Math.random() * 5) + "s";
    layer.appendChild(item);
    item.addEventListener("animationend", function(){ item.remove(); });
  }
  function toggleDanmaku(btn){
    state.danmakuOn = !state.danmakuOn;
    var layer = byId("cfDanmaku");
    if(!layer){
      layer = document.createElement("div");
      layer.id = "cfDanmaku";
      layer.className = "cf-danmaku";
      layer.hidden = true;
      layer.setAttribute("aria-hidden", "true");
      document.body.appendChild(layer);
    }
    layer.hidden = !state.danmakuOn;
    if(btn){
      btn.classList.toggle("on", state.danmakuOn);
      btn.setAttribute("aria-pressed", String(state.danmakuOn));
    }
    if(state.danmakuOn){
      shoot("ClassFlow 弹幕已开启");
      state.danmakuTimer = setInterval(function(){
        shoot(SEEDS[Math.floor(Math.random() * SEEDS.length)]);
      }, 2800);
      openDanmakuInput();
    }else{
      clearInterval(state.danmakuTimer);
      state.danmakuTimer = null;
      layer.innerHTML = "";
      toast("弹幕已关闭");
    }
  }
  function openDanmakuInput(){
    var body =
      '<p class="cf-sub">弹幕仅在本机显示，不上传、不共享。输入内容后点击发送。</p>' +
      '<label class="cf-field"><span>弹幕内容</span><input id="cfDanmakuText" type="text" maxlength="60" placeholder="例如：这道题我选 B，对吗？"></label>';
    var foot =
      '<button type="button" class="cf-btn" data-cf-modal="send">发送弹幕</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="stop">关闭弹幕</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭面板</button>';
    openModal("课堂弹幕", body, foot);
    var f = byId("cfDanmakuText");
    f.addEventListener("keydown", function(e){
      if(e.key === "Enter"){
        e.preventDefault();
        if(f.value.trim()){ shoot(f.value.trim()); f.value = ""; f.focus(); }
        else toast("请输入弹幕内容", "warn");
      }
    });
  }

  /* ---------------- 练习入口 ---------------- */
  function openPractice(){
    var titles = [
      "信息系统与智能体概述", "规划与可行性", "需求分析", "总体设计与架构",
      "知识库与提示词", "记忆与多模态", "工作流与多智能体", "低代码与 AI 编程", "实施测试与项目管理"
    ];
    var cards = titles.map(function(t, i){
      var n = i + 1 < 10 ? "0" + (i + 1) : String(i + 1);
      return '<a class="cf-practice-card" href="' + baseHref() + 'ch' + n + '.html"><b>第 ' + n + " 章</b>" + esc(t) + "</a>";
    }).join("");
    var body =
      '<p class="cf-sub">九章练习与实验入口均来自教材现有页面，点击即可打开。</p>' +
      '<div class="cf-practice-grid">' + cards +
        '<a class="cf-practice-card" href="' + baseHref() + 'lab-redesign.html"><b>实验体系</b>抗 AI 代做四机制</a>' +
        '<a class="cf-practice-card" href="' + baseHref() + 'project-packs.html"><b>场景项目包</b>三套贯穿式项目</a>' +
        '<a class="cf-practice-card" href="' + baseHref() + '课程实验环境.html"><b>实验环境</b>平台与工具说明</a>' +
      "</div>";
    openModal("练习入口", body, '<button type="button" class="cf-btn ghost" data-cf-modal="close">关闭</button>');
  }

  /* ---------------- 启动 ---------------- */
  document.addEventListener("DOMContentLoaded", function(){
    var local = loadLocal();
    if(local) state.roster = local;
    else loadFromRepo(true).catch(function(){});
    initDock();
    if(cloud() && cloud().getIdentity()){
      cloud().ready().then(startLiveSync).catch(function(){});
    }
  });

  /* 供自动化检查使用 */
  window.ClassFlow = {
    parseText: parseRosterText,
    guessMapping: guessMapping,
    rosterJson: rosterJson,
    getRoster: function(){ return state.roster; }
  };
})();
