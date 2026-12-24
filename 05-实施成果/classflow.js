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
  var ANSWER_MAP_KEY = "isad_classflow_answer_map_v1";  /* A4：教师会话内答案表（题号->下标），仅本机会话、不入仓 */
  /* A5：课堂数据入仓常量 */
  var ARCHIVE_DIR = "data";                 /* 入仓根目录 */
  var AUDIT_PATH = "audit/log.csv";         /* 审计追加文件 */
  var AUDIT_QUEUE_KEY = "isad_classflow_audit_queue_v1";  /* 审计降级队列（仓库不可写时暂存） */
  var MAX_CONTENT_BYTES = 1024 * 1024;      /* Contents API 单文件约 1 MB，超出走 Git Data API */
  var UPLOAD_RETRY = 3;                     /* 409 / 网络失败最大重试次数 */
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
    var t = String(text || "").trim();
    if(!t) return {header:[], rows:[], hasHeader:false};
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
        json: true
      };
    }
    var lines = t.split(/\r?\n/).filter(function(l){ return l.trim(); });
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
    if(!hasHeader){ for(var i = 0; i < width; i++) header.push("第" + (i + 1) + "列"); }
    var rows = hasHeader ? matrix.slice(1) : matrix;
    return {header:header, rows:rows, hasHeader:hasHeader, delimiter:delim};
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
    return downloadFile(text, "选课名单.json", "application/json;charset=utf-8");
  }
  // 通用下载（A4 CSV 复用）
  function downloadFile(text, filename, mime){
    try {
      var blob = new Blob([text], {type:mime || "text/plain;charset=utf-8"});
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
  /* ==================== A5：课堂数据入仓（纯函数层） ==================== */
  /* 学号/昵称脱敏：tail4 保留后 4 位；hash 用简易字符串哈希取 8 位十六进制。
     纯函数、无副作用，可单测。规则见 D3 §4.3 / D4 §1.3。 */
  function maskStudentId(studentId, mode){
    if(typeof studentId !== "string") return "";
    var s = studentId.trim();
    if(!s) return "";
    if(s.length < 4) return "****";
    if(mode === "hash"){
      var h = 2166136261;
      for(var i = 0; i < s.length; i++){ h ^= s.charCodeAt(i); h = (h * 16777619) >>> 0; }
      return ("00000000" + h.toString(16)).slice(-8);
    }
    /* 默认 tail4（mode 非法也回退到此） */
    return "****" + s.slice(-4);
  }
  /* CSV 单元格转义：含逗号/引号/换行则加引号，内部引号翻倍；null/undefined -> 空串 */
  function csvCell(v){
    if(v === null || v === undefined) return "";
    var s = String(v);
    return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }
  /* UTF-8 字节数（用于 1 MB 阈值判定，纯函数） */
  function utf8Bytes(str){
    if(typeof str !== "string") return 0;
    var n = 0;
    for(var i = 0; i < str.length; i++){
      var c = str.charCodeAt(i);
      if(c < 0x80) n += 1;
      else if(c < 0x800) n += 2;
      else if(c >= 0xD800 && c <= 0xDBFF && i + 1 < str.length){
        var d = str.charCodeAt(i + 1);
        n += (d >= 0xDC00 && d <= 0xDFFF) ? 4 : 3;
        i += (d >= 0xDC00 && d <= 0xDFFF) ? 1 : 0;
      }
      else n += 3;
    }
    return n;
  }
  /* 选择上传通道：小文件走 Contents API，超 1 MB 走 Git Data API（纯函数，便于断言） */
  function chooseUploadChannel(text){
    return utf8Bytes(text) > MAX_CONTENT_BYTES ? "git-data" : "contents";
  }
  /* 审计行格式化：时间,课堂码,动作,条数,结果,明细（不含凭据） — D4 §1.3 */
  function auditLine(rec){
    var t = rec && rec.time ? rec.time : new Date().toISOString();
    var code = rec && rec.classCode ? String(rec.classCode) : "unknown";
    var action = rec && rec.action ? String(rec.action) : "archive";
    var count = rec && typeof rec.count === "number" ? rec.count : 0;
    var result = rec && rec.result ? String(rec.result) : "ok";
    var detail = rec && rec.detail ? String(rec.detail).replace(/[\r\n]+/g, " ") : "";
    return [t, code, action, count, result, detail].map(csvCell).join(",");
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
  /* A5 改造：路径参数化（兼容旧调用：不传 path 时用 REPO_FILE） */
  function ghPath(path){ return encodeURIComponent(path || REPO_FILE); }
  function getOnlineSha(token, path){
    return fetch(GH_API + "/contents/" + ghPath(path) + "?ref=" + GH_BRANCH, {headers:ghHeaders(token)})
      .then(function(r){
        if(r.status === 200) return r.json().then(function(j){ return j.sha || null; });
        if(r.status === 404) return null;
        if(r.status === 401) throw new Error("令牌无效或已过期");
        if(r.status === 403) throw new Error("没有访问权限或请求过于频繁");
        throw new Error("HTTP " + r.status);
      });
  }
  /* 底层单次 PUT（Contents API），保留供小文件与旧调用；抛出带 status 的错误以便重试层识别 409 */
  function putOnlineOnce(token, text, sha, path, message){
    var payload = {message:message || "ClassFlow: 更新数据", content:toBase64(text), branch:GH_BRANCH};
    if(sha) payload.sha = sha;
    return fetch(GH_API + "/contents/" + ghPath(path), {
      method:"PUT", headers:ghHeaders(token), body:JSON.stringify(payload)
    }).then(function(r){
      return r.json().then(function(j){
        var st = (typeof r.status === "number") ? r.status : (r.ok ? 200 : 500);
        if(st >= 400){
          var e = new Error(j.message || ("HTTP " + st));
          e.status = st; throw e;
        }
        return j;
      });
    });
  }
  /* 兼容旧签名：putOnline(token, text, sha) —— 单文件名单上传 */
  function putOnline(token, text, sha){
    return putOnlineOnce(token, text, sha, REPO_FILE, "ClassFlow: 更新选课名单");
  }
  /* 409 冲突重取 sha 重试（≤UPLOAD_RETRY 次）；其它错误原样抛出 */
  function putWithRetry(token, text, path, message){
    var attempt = 0;
    function run(){
      return getOnlineSha(token, path).then(function(sha){
        return putOnlineOnce(token, text, sha, path, message);
      }).catch(function(err){
        if(err && err.status === 409 && attempt < UPLOAD_RETRY){
          attempt++;
          return run();  /* 重取 sha 后再试，不覆盖他人提交 */
        }
        throw err;
      });
    }
    return run();
  }
  /* Git Data API：超 1 MB 文件时走 blobs -> trees -> commit -> PATCH ref。
     必须先取当前分支最新 commit/tree 作为 base_tree 与 parent，否则会丢掉仓库其它文件
     （这正是 Contents API 单文件约 1 MB 上限的正确绕法，D3 §3.3 / §4.2）。 */
  function putViaGitData(token, text, path, message){
    var blobSha = null, baseTree = null, parentSha = null, treeSha = null;
    function jsonOrThrow(r, label){
      return r.json().then(function(j){
        if((typeof r.status === "number" && r.status >= 400) || (r.ok === false)){
          throw new Error(j.message || (label + " HTTP " + r.status));
        }
        return j;
      });
    }
    return fetch(GH_API + "/git/ref/heads/" + GH_BRANCH, {headers:ghHeaders(token)})
      .then(function(r){ return jsonOrThrow(r, "ref"); })
      .then(function(ref){
        parentSha = ref.object.sha;
        return fetch(GH_API + "/git/commits/" + parentSha, {headers:ghHeaders(token)});
      })
      .then(function(r){ return jsonOrThrow(r, "commit-get"); })
      .then(function(cm){ baseTree = cm.tree.sha; })
      .then(function(){
        return fetch(GH_API + "/git/blobs", {
          method:"POST", headers:ghHeaders(token),
          body:JSON.stringify({content:toBase64(text), encoding:"base64"})
        });
      })
      .then(function(r){ return jsonOrThrow(r, "blob"); })
      .then(function(j){
        blobSha = j.sha;
        return fetch(GH_API + "/git/trees", {
          method:"POST", headers:ghHeaders(token),
          body:JSON.stringify({
            base_tree: baseTree,
            tree:[{path:path, mode:"100644", type:"blob", sha:blobSha}]
          })
        });
      })
      .then(function(r){ return jsonOrThrow(r, "tree"); })
      .then(function(j){
        treeSha = j.sha;
        return fetch(GH_API + "/git/commits", {
          method:"POST", headers:ghHeaders(token),
          body:JSON.stringify({
            message:message || "ClassFlow: 更新数据", tree:treeSha, parents:[parentSha]
          })
        });
      })
      .then(function(r){ return jsonOrThrow(r, "commit-create"); })
      .then(function(j){
        return fetch(GH_API + "/git/refs/heads/" + GH_BRANCH, {
          method:"PATCH", headers:ghHeaders(token),
          body:JSON.stringify({sha:j.sha, force:false})
        });
      })
      .then(function(r){ return jsonOrThrow(r, "ref-update"); });
  }
  /* 统一写单文件入口：按内容大小自动分流 + 409 重试。返回 {path, channel, res} */
  function putFile(token, text, path, message){
    var channel = chooseUploadChannel(text);
    var p = (channel === "git-data")
      ? putViaGitData(token, text, path, message)
      : putWithRetry(token, text, path, message);
    return p.then(function(res){ return {path:path, channel:channel, res:res}; });
  }
  /* ==================== A5：构建归档 payload（纯函数，可单测） ====================
     输入 cloudData = {danmaku:[], questions:[], answers:{qid:[...]}}，均为已拉取的云端行。
     输出 [{path, content, format, count}]。不写答案列、不做任何网络请求。 */
  function buildArchivePayload(classCode, cloudData){
    var code = (typeof classCode === "string" && classCode.trim()) ? classCode.trim() : "unknown";
    var base = ARCHIVE_DIR + "/class-" + code + "/";
    var cd = cloudData || {};
    var files = [];

    /* 1) roster.json —— 学号脱敏 */
    var roster = {
      课程: state.roster.课程 || "信息系统分析与设计",
      更新时间: state.roster.更新时间 || "",
      脱敏规则: "tail4（保留后4位）",
      学生: state.roster.学生.map(function(s){
        return {
          序号: Number(s.序号) || 0,
          学号: maskStudentId(String(s.学号 || ""), "tail4"),
          姓名: String(s.姓名 || ""),
          专业: String(s.专业 || "未填写"),
          状态: STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常",
          备注: String(s.备注 || "")
        };
      })
    };
    files.push({path:base + "roster.json", content:JSON.stringify(roster, null, 2), format:"json", count:roster.学生.length});

    /* 2) attendance.csv —— 学号脱敏 */
    var att = ["序号,学号,姓名,专业,状态,备注"];
    state.roster.学生.forEach(function(s){
      att.push([
        Number(s.序号) || 0,
        maskStudentId(String(s.学号 || ""), "tail4"),
        String(s.姓名 || ""),
        String(s.专业 || "未填写"),
        STATUS.indexOf(s.状态) > -1 ? s.状态 : "正常",
        String(s.备注 || "")
      ].map(csvCell).join(","));
    });
    files.push({path:base + "attendance.csv", content:"\ufeff" + att.join("\r\n"), format:"csv", count:state.roster.学生.length});

    /* 3) danmaku.json —— 字段与 fetchDanmaku 一致，昵称保留 */
    var dm = (cd.danmaku || []).map(function(r){
      return {
        id: r.id, room: r.room || code, content: r.content,
        nickname: r.nickname, visible: r.visible !== false, created_at: r.created_at
      };
    });
    files.push({path:base + "danmaku.json", content:JSON.stringify({课堂码:code, 条数:dm.length, 弹幕:dm}, null, 2), format:"json", count:dm.length});

    /* 4) questions.json —— 只写 fetchQuestions 返回的 6 字段，绝不含 answer_index / explanation */
    var qs = (cd.questions || []).map(function(r){
      return {
        id: r.id, room: r.room || code, stem: r.stem,
        options: r.options, published: r.published !== false, created_at: r.created_at
      };
    });
    files.push({path:base + "questions.json", content:JSON.stringify({课堂码:code, 条数:qs.length, 题目:qs}, null, 2), format:"json", count:qs.length});

    /* 5) answers.csv —— 昵称脱敏，只写作答，绝不含正确答案 */
    var ans = ["question_id,display_name,choice,created_at"];
    var ansCount = 0;
    var amap = cd.answers || {};
    Object.keys(amap).forEach(function(qid){
      (amap[qid] || []).forEach(function(r){
        ans.push([
          r.question_id || qid,
          maskStudentId(String(r.display_name || ""), "tail4"),
          r.choice, r.created_at
        ].map(csvCell).join(","));
        ansCount++;
      });
    });
    files.push({path:base + "answers.csv", content:"\ufeff" + ans.join("\r\n"), format:"csv", count:ansCount});

    return files;
  }

  /* ==================== A5：审计追加（D3 §4.3 / D4 §1.3） ====================
     先读 audit/log.csv 现内容，追加一行；失败降级写 localStorage 队列待补传。 */
  function appendAudit(token, rec){
    var line = auditLine(rec);
    var existing = "";
    return fetch(GH_API + "/contents/" + ghPath(AUDIT_PATH) + "?ref=" + GH_BRANCH, {headers:ghHeaders(token)})
      .then(function(r){
        if(r.status === 404) return {sha:null, text:""};
        if(r.status >= 400) throw new Error("audit read HTTP " + r.status);
        return r.json().then(function(j){
          existing = j.content ? decodeBase64Utf8(j.content) : "";
          return {sha:j.sha, text:existing};
        });
      })
      .then(function(cur){
        var merged = cur.text ? (cur.text.replace(/\s+$/, "") + "\r\n" + line) : ("时间,课堂码,动作,条数,结果,明细\r\n" + line);
        return putOnlineOnce(token, merged, cur.sha, AUDIT_PATH, "chore(audit): 追加归档审计");
      })
      .then(function(res){ return {ok:true, line:line, res:res}; })
      .catch(function(err){
        /* 降级：写入本地队列，不丢审计 */
        var queue = [];
        try { queue = JSON.parse(sessionStorage.getItem(AUDIT_QUEUE_KEY) || "[]"); } catch(e){ queue = []; }
        queue.push(line);
        try { sessionStorage.setItem(AUDIT_QUEUE_KEY, JSON.stringify(queue)); } catch(e){}
        return {ok:false, line:line, queued:true, error:(err && err.message) || "unknown"};
      });
  }
  function decodeBase64Utf8(b64){
    try {
      var bin = atob(b64.replace(/\s/g, "")), bytes = new Uint8Array(bin.length);
      for(var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      return new TextDecoder().decode(bytes);
    } catch(e){ return ""; }
  }

  /* ==================== A5：归档编排（多文件逐批提交，失败不产生半截文件） ====================
     files 为 buildArchivePayload 的输出；逐文件 putFile，最后写审计。
     返回 {ok, uploaded[], failed[], audit}。 */
  function performArchive(token, files, rec){
    var uploaded = [], failed = [];
    var message = "chore(data): 归档课堂 " + ((rec && rec.classCode) || "unknown");
    var chain = Promise.resolve();
    files.forEach(function(f){
      chain = chain.then(function(){
        return putFile(token, f.content, f.path, message + " · " + f.path.split("/").pop());
      }).then(function(r){
        uploaded.push({path:f.path, channel:r.channel, count:f.count});
      }).catch(function(e){
        failed.push({path:f.path, error:(e && e.message) || "unknown"});
      });
    });
    return chain.then(function(){
      var result = failed.length === 0 ? "ok" : (uploaded.length ? "partial" : "fail");
      return appendAudit(token, {
        classCode:rec && rec.classCode, action:rec && rec.action || "archive",
        count:uploaded.reduce(function(a, f){ return a + (f.count || 0); }, 0),
        result:result, detail:(rec && rec.detail) || ("成功" + uploaded.length + "文件/失败" + failed.length + "文件")
      }).then(function(audit){
        return {ok:result !== "fail", uploaded:uploaded, failed:failed, audit:audit, result:result};
      });
    });
  }
  /* 拉全量弹幕：fetchDanmaku 每次上限 100，用 sinceId 增量循环直到取空（≤20 轮防死循环） */
  function fetchAllDanmaku(){
    var all = [], since = 0, round = 0;
    function step(){
      return cloud().fetchDanmaku(since, 100).then(function(rows){
        if(!rows || !rows.length) return all;
        all = all.concat(rows);
        since = rows[rows.length - 1].id;
        if(++round >= 20 || rows.length < 100) return all;
        return step();
      });
    }
    return step();
  }
  /* 归档总入口：拉云端四类数据 -> 构建 payload -> 多文件归档 -> 审计。
     onProgress(msg) 可选回调，用于把进度显示到弹窗。 */
  function archiveAll(token, onProgress){
    var prog = typeof onProgress === "function" ? onProgress : noop;
    var c = cloud();
    if(!c){ return Promise.reject(new Error("云端未就绪")); }
    var id = c.getIdentity ? (c.getIdentity() || {}) : {};
    var code = id.room || (c.config && c.config.defaultRoom) || "unknown";
    prog("正在拉取云端题目…");
    return c.fetchQuestions(0).then(function(questions){
      prog("正在拉取答卷（共 " + questions.length + " 题）…");
      var answers = {};
      var chain = Promise.resolve();
      questions.forEach(function(q){
        chain = chain.then(function(){
          return c.fetchAnswers(q.id).then(function(rows){ answers[q.id] = rows || []; });
        });
      });
      return chain.then(function(){ return {questions:questions, answers:answers}; });
    }).then(function(qa){
      prog("正在拉取弹幕…");
      return fetchAllDanmaku().then(function(dm){
        return {danmaku:dm, questions:qa.questions, answers:qa.answers};
      });
    }).then(function(cloudData){
      var files = buildArchivePayload(code, cloudData);
      var total = files.reduce(function(a, f){ return a + (f.count || 0); }, 0);
      prog("正在写入仓库（" + files.length + " 文件 / " + total + " 条）…");
      return performArchive(token, files, {
        classCode:code, action:"archive", detail:"全量归档:" + files.length + "文件"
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
      '<p class="cf-sub">写入仓库 <code>DSDH-Python/ISAD</code>（<code>' + GH_BRANCH + '</code> 分支）：<b>仅上传名单</b>只更新 <code>' + REPO_FILE + '</code>；<b>归档全部数据</b>把名单 / 考勤 / 弹幕 / 题目 / 答卷以文本写入 <code>data/class-&lt;课堂码&gt;/</code> 并追加 <code>audit/log.csv</code>（学号已脱敏、答案不入仓）。</p>' +
      '<label class="cf-field"><span>GitHub Personal Access Token</span>' +
        '<input type="password" id="cfToken" autocomplete="off" spellcheck="false" placeholder="ghp_… 或 github_pat_…" value="' + esc(token) + '">' +
      '</label>' +
      '<label class="cf-check"><input type="checkbox" id="cfRememberToken"' + (token ? " checked" : "") + '> 本次会话记住令牌（只存于浏览器会话，不写入本地文件）</label>' +
      '<p class="cf-sub">令牌需对该仓库有 Contents 写权限：经典 token 勾选 <code>repo</code>；fine-grained token 授予该仓库 <code>Contents: write</code>。' +
        '<a href="https://github.com/settings/tokens/new?scopes=repo&description=ISAD%20ClassFlow" target="_blank" rel="noopener noreferrer">创建令牌 →</a></p>' +
      '<p class="cf-sub" id="cfUploadStatus">令牌只用于调用 GitHub API，不会随归档内容上传。</p>';
    var foot =
      '<button type="button" class="cf-btn ghost" data-cf-modal="close">取消</button>' +
      '<button type="button" class="cf-btn ghost" data-cf-modal="doUpload">仅上传名单</button>' +
      '<button type="button" class="cf-btn" data-cf-modal="doArchive">归档全部数据</button>';
    openModal("上传到线上仓库", body, foot);
  }
  function readTokenFromModal(){
    var input = byId("cfToken");
    var token = input ? input.value.trim() : "";
    if(!token){ toast("请输入 GitHub 令牌", "warn"); return ""; }
    state.githubToken = token;
    try {
      if(byId("cfRememberToken") && byId("cfRememberToken").checked) sessionStorage.setItem(GH_TOKEN_KEY, token);
      else sessionStorage.removeItem(GH_TOKEN_KEY);
    } catch(e){}
    return token;
  }
  /* 归档全部数据：读取令牌 -> archiveAll -> 把结果显示到弹窗 */
  function performArchiveAll(){
    var token = readTokenFromModal();
    if(!token) return;
    var status = byId("cfUploadStatus");
    if(!status) return;
    status.className = "cf-sub";
    archiveAll(token, function(msg){ status.textContent = msg; }).then(function(res){
      var okN = res.uploaded.length, failN = res.failed.length;
      var url = "https://github.com/DSDH-Python/ISAD/tree/" + GH_BRANCH + "/" + ARCHIVE_DIR;
      status.innerHTML = '✓ 归档完成：成功 ' + okN + ' 文件' + (failN ? '，失败 ' + failN + ' 文件（详见审计）' : '') +
        ' · <a href="' + url + '" target="_blank" rel="noopener noreferrer">查看仓库数据 →</a>';
      status.className = "cf-sub cf-ok-inline";
      toast("课堂数据已入仓");
    }).catch(function(e){
      status.textContent = "归档失败：" + ((e && e.message) || "未知错误");
      toast("归档失败", "warn");
    });
  }
  function performUpload(){
    var token = readTokenFromModal();
    if(!token) return;
    var status = byId("cfUploadStatus");
    if(!status) return;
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
        cloud().publishQuestion({stem:stem.value, options:list, answer_index:ans.value}).then(function(res){
          // A4：仅教师会话内记下正确答案下标，供 showStats 算正确率；不入云端返回列、不入仓库
          var qid = res && res[0] && res[0].id;
          if(qid !== undefined) saveAnswerKey(qid, parseInt(ans.value, 10));
          toast("题目已发布给学生端"); stem.value = ""; opts.value = ""; refreshTeacherList();
        }).catch(function(err){ toast(err.message, "warn"); });
      }
      else if(a === "liveSend") sendLive();
      else if(a === "liveBack") openTeacherPanel(liveIdentity());
      else if(a === "save") openUploadModal();
      else if(a === "doUpload") performUpload();
      else if(a === "doArchive") performArchiveAll();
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
            toast("已读取工作表“" + sheet + "”，请点击“解析并预览”");
          }).catch(function(err){
            toast("Excel 读取失败：" + err.message + "；可另存为 CSV 后导入", "warn");
          });
        };
        reader.onerror = function(){ toast("文件读取失败", "warn"); };
        reader.readAsArrayBuffer(file);
        return;
      }
      reader.onload = function(){ byId("cfInput").value = String(reader.result || ""); toast("文件已读入，请点击“解析并预览”"); };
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
  /* ---------------- A1：名单导入健壮性（重复 / 格式 / 专业缺省） ---------------- */
  var SID_RE = /^\d{8,12}$/;
  // 源数据行号：有表头时数据第 i 行对应源文件第 i+2 行；JSON 记录按 i+1 计
  function rosterLineNo(parsed, idx){
    if(parsed && parsed.json) return idx + 1;
    return parsed && parsed.hasHeader ? idx + 2 : idx + 1;
  }
  // 读取预览区当前的列映射（确认导入时用户可能已改动下拉框）
  function currentMapping(){
    var mapping = {};
    var box = byId("cfPreview");
    if(!box) return mapping;
    var sels = box.querySelectorAll("select[data-col]");
    Array.prototype.forEach.call(sels, function(s){
      if(s.value) mapping[s.value] = parseInt(s.getAttribute("data-col"), 10);
    });
    return mapping;
  }
  // 逐行校验：重复学号 / 学号格式 / 专业缺省。existing 为 append 模式下的现有名单
  function analyzeRoster(parsed, mapping, existing){
    var seen = {}; // 学号 -> 首次出现位置，用于重复行号提示
    if(existing && existing.length){
      existing.forEach(function(s){ if(s.学号) seen[String(s.学号)] = "现有名单"; });
    }
    var rows = [], success = 0, skipped = 0;
    parsed.rows.forEach(function(row, idx){
      var line = rosterLineNo(parsed, idx);
      var sid = mapping.学号 !== undefined ? trim(row[mapping.学号]) : "";
      var name = mapping.姓名 !== undefined ? trim(row[mapping.姓名]) : "";
      var major = mapping.专业 !== undefined ? trim(row[mapping.专业]) : "";
      if(!sid && !name){
        rows.push({idx:idx, line:line, empty:true, skip:true, issues:[]});
        return;
      }
      var issues = [], skip = false, skipReason = "";
      if(sid){
        if(!SID_RE.test(sid)){
          issues.push("第" + line + "行：学号格式非法（非 8–12 位数字）");
          skip = true; skipReason = "第" + line + "行 学号格式非法（非 8–12 位数字）";
        } else if(seen[sid] !== undefined){
          issues.push("第" + line + "行：学号重复（与" + seen[sid] + "重复）");
          skip = true; skipReason = "第" + line + "行 学号重复（与" + seen[sid] + "重复）";
        }
      } else {
        issues.push("第" + line + "行：学号为空，将生成临时学号");
      }
      var majorEmpty = !major;
      if(majorEmpty) issues.push("第" + line + "行：专业为空，导入时填「未填写」");
      if(skip) skipped++;
      else { success++; if(sid) seen[sid] = "第" + line + "行"; }
      rows.push({idx:idx, line:line, sid:sid, name:name, major:major,
                 majorEmpty:majorEmpty, issues:issues, skip:skip, skipReason:skipReason, empty:false});
    });
    return {rows:rows, success:success, skipped:skipped};
  }
  function ensureA1Styles(){
    if(byId("cfA1Style")) return;
    var s = document.createElement("style");
    s.id = "cfA1Style";
    s.textContent =
      ".cf-a1-bad{background:#fdecea!important;color:#8a1c12!important;font-weight:600;}" +
      ".cf-a1-warn{background:#fff4d6!important;}" +
      ".cf-a1-tag{display:inline-block;margin-left:4px;padding:0 4px;border-radius:3px;background:#ffe0b2;color:#7a4b00;font-size:11px;}" +
      ".cf-a1-head{font-size:12px;color:#333;background:#f6f8fa;padding:6px 8px;border-radius:4px;margin-bottom:6px;line-height:1.7;}" +
      ".cf-a1-reasons{font-size:12px;color:#8a1c12;line-height:1.8;}";
    document.head.appendChild(s);
  }
  function renderPreview(parsed){
    var box = byId("cfPreview");
    if(!box) return;
    var guess = guessMapping(parsed);
    var keys = ["序号", "学号", "姓名", "专业", "状态", "备注"];
    var sidCol = guess.学号;
    var majorCol = guess.专业;
    // A1：预览阶段即做校验（重复 / 格式 / 专业缺省），按当前映射生成诊断
    var diag = analyzeRoster(parsed, guess, null);
    var diagByRow = {};
    diag.rows.forEach(function(d){ diagByRow[d.idx] = d; });
    var selects = parsed.header.map(function(h, i){
      return '<select data-col="' + i + '" aria-label="第' + (i + 1) + '列映射">' +
        '<option value="">不使用</option>' +
        keys.map(function(k){ return '<option value="' + k + '"' + (guess[k] === i ? " selected" : "") + '>' + k + "</option>"; }).join("") +
        "</select>";
    }).join("");
    var head = "<tr>" + selects + "</tr><tr>" + parsed.header.map(function(h){ return "<th>" + esc(h) + "</th>"; }).join("") + "</tr>";
    var body = parsed.rows.slice(0, 8).map(function(row, i){
      var d = diagByRow[i] || {};
      var cells = row.map(function(c, ci){
        var cls = "";
        var tag = "";
        if(ci === sidCol && d.issues && d.issues.length){
          cls = d.skip ? " cf-a1-bad" : " cf-a1-warn";
          tag = '<span class="cf-a1-tag">' + (d.skip ? "跳过" : "提示") + "</span>";
        }
        if(ci === majorCol && d.majorEmpty){
          cls += " cf-a1-warn";
          tag += '<span class="cf-a1-tag">专业空→未填写</span>';
        }
        return '<td class="' + cls.trim() + '">' + esc(c) + tag + "</td>";
      }).join("");
      return "<tr>" + cells + "</tr>";
    }).join("");
    var badCount = diag.rows.filter(function(d){ return d.skip; }).length;
    var warnCount = diag.rows.filter(function(d){ return !d.skip && d.issues && d.issues.length; }).length;
    var tip = '<div class="cf-a1-head">A1 预检：可导入 <b>' + diag.success + "</b> 行，跳过 <b>" + badCount +
      "</b> 行，提示 <b>" + warnCount + "</b> 行（红=跳过 / 格式错 / 重复，黄=专业空或学号空，仅预览前 8 行；完整原因见导入汇总）</div>";
    box.innerHTML =
      '<div class="cf-preview-head">识别到 ' + parsed.rows.length + " 行 · 请在第一行下拉框确认列对应关系（下方预览前 8 行）</div>" +
      tip +
      '<div class="cf-table-scroll"><table class="cf-table cf-preview-table"><thead>' + head + "</thead><tbody>" + body + "</tbody></table></div>" +
      '<button type="button" class="cf-btn" id="cfConfirm">确认导入</button>';
    box.hidden = false;
    ensureA1Styles();
    byId("cfConfirm").addEventListener("click", function(){ confirmImport(parsed); });
    box.scrollIntoView({behavior:"smooth", block:"nearest"});
  }
  function confirmImport(parsed){
    var mapping = currentMapping();
    if(mapping.学号 === undefined && mapping.姓名 === undefined){
      toast("请至少指定“学号”或“姓名”列", "warn"); return;
    }
    var mode = "replace";
    var checked = document.querySelector('input[name="cfMode"]:checked');
    if(checked) mode = checked.value;
    if(mode === "append" && !hasRoster()) mode = "replace";

    var existing = mode === "append" ? state.roster.学生 : null;
    var list = mode === "append" ? state.roster.学生.slice() : [];
    var diag = analyzeRoster(parsed, mapping, existing);
    var diagByRow = {};
    diag.rows.forEach(function(d){ diagByRow[d.idx] = d; });
    var added = 0;
    var skipReasons = [];
    parsed.rows.forEach(function(row, i){
      var d = diagByRow[i];
      if(!d || d.empty) return;
      if(d.skip){ skipReasons.push(d.skipReason); return; }
      var sid = d.sid;
      var name = d.name;
      var major = d.major || "未填写";
      var rawStatus = mapping.状态 !== undefined ? trim(row[mapping.状态]) : "";
      var remark = mapping.备注 !== undefined ? trim(row[mapping.备注]) : "";
      var no = mapping.序号 !== undefined ? trim(row[mapping.序号]) : "";
      list.push({
        序号: no || (list.length + 1),
        学号: sid || ("—" + (list.length + 1)),
        姓名: name || "（未填）",
        专业: major,
        状态: STATUS.indexOf(rawStatus) > -1 ? rawStatus : "正常",
        备注: remark
      });
      added++;
    });
    if(!added){ toast("没有可导入的有效行，请检查列映射或跳过原因", "warn"); return; }
    list.forEach(function(s, i){ s.序号 = i + 1; });
    state.roster.学生 = list;
    state.roster.更新时间 = new Date().toLocaleString("zh-CN");
    saveLocal();
    var json = rosterJson();
    downloadJson(json);
    showImportSuccess(added, diag.skipped, skipReasons, json);
  }
  function showImportSuccess(added, skipped, skipReasons, json){
    var m = state.modal;
    var reasonHtml = "";
    if(skipped && skipped > 0){
      var lines = (skipReasons || []).map(function(r){ return "<li>" + esc(r) + "</li>"; }).join("");
      reasonHtml = '<p class="cf-sub">跳过 ' + skipped + " 行，原因如下：</p><ul class=\"cf-a1-reasons\">" + lines + "</ul>";
    }
    m.querySelector(".cf-modal-title").textContent = "导入完成";
    m.querySelector(".cf-modal-body").innerHTML =
      '<div class="cf-ok"><b>✓ 成功 ' + added + " 行 / 跳过 " + skipped + " 行</b>" +
      reasonHtml +
      "<p>已生成 <code>选课名单.json</code>，包含序号、学号、姓名、专业（专业空缺已填「未填写」，另含状态、备注），并自动下载了一份。</p>" +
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
      cloud().fetchQuestions(0).then(function(rows){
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
  /* ---------------- A4：答题统计增强 ---------------- */
  // 答案下标只存教师本机会话（sessionStorage），不写云端返回列、不写仓库文件
  function loadAnswerMap(){
    try { return JSON.parse(sessionStorage.getItem(ANSWER_MAP_KEY) || "{}") || {}; }
    catch(e){ return {}; }
  }
  function saveAnswerKey(qid, idx){
    try {
      var m = loadAnswerMap();
      m[String(qid)] = idx;
      sessionStorage.setItem(ANSWER_MAP_KEY, JSON.stringify(m));
    } catch(e){}
  }
  function getAnswerKey(qid){
    var m = loadAnswerMap();
    var v = m[String(qid)];
    return (v === 0 || v === 1 || v === 2 || v === 3) ? v : null;
  }
  function pct(n, total){ return total ? Math.round(n * 100 / total) : 0; }
  function csvCell(v){
    var s = String(v == null ? "" : v);
    return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  }
  // 导出当前题目的统计：选项/人数/占比/正确率（正确率按全体作答计）
  function exportStatsCsv(qid, counts, total, correct){
    var lines = ["选项,人数,占比,是否正确"];
    ["A", "B", "C", "D"].forEach(function(k, i){
      lines.push([
        csvCell(k),
        counts[i],
        pct(counts[i], total) + "%",
        correct === null ? "未知" : (i === correct ? "正确" : "错误")
      ].join(","));
    });
    lines.push("");
    lines.push(["题目", "#" + qid].join(","));
    lines.push(["作答总数", total].join(","));
    lines.push(["正确率", correct === null ? "无法计算（答案未记录）" : (total ? pct(counts[correct], total) + "%" : "0%")].join(","));
    lines.push(["说明", "占比=该题选项人数/作答总数；正确率=选中正确选项人数/作答总数"].join(","));
    // BOM 让 Excel 正确识别 UTF-8 中文
    downloadFile("\ufeff" + lines.join("\r\n"), "答题统计-q" + qid + ".csv", "text/csv;charset=utf-8");
  }
  function showStats(qid){
    cloud().fetchAnswers(qid).then(function(rows){
      var counts = [0, 0, 0, 0];
      rows.forEach(function(r){ if(r.choice >= 0 && r.choice < 4) counts[r.choice]++; });
      var total = rows.length;
      var correct = getAnswerKey(qid);
      var head = '<p class="cf-sub">题目 #' + esc(qid) + " · 共 " + total + " 份作答</p>";
      if(total === 0){
        openModal("答题统计",
          head + '<div class="cf-empty">暂无作答</div><p class="cf-sub">学生尚未提交答案，暂无统计数据。</p>',
          '<button type="button" class="cf-btn ghost" data-cf-modal="liveBack">返回教师端</button>');
        return;
      }
      var statHtml = ["A", "B", "C", "D"].map(function(k, i){
        var isCorrect = correct === i;
        return '<span class="cf-stat">' + k + " <b>" + counts[i] + "</b> 人（" + pct(counts[i], total) + "%）" +
          (correct === null ? "" : (isCorrect ? " ✓正确项" : "")) + "</span>";
      }).join("");
      var correctHtml = correct === null
        ? '<p class="cf-sub">正确率：暂无法计算（本机未记录本题答案，可能由其他设备发布）</p>'
        : '<p class="cf-sub">正确率：<b>' + pct(counts[correct], total) + "%</b>（正确项 " + "ABCD"[correct] + "，" + counts[correct] + "/" + total + " 人）</p>";
      var body = head +
        '<h4 class="cf-h4">选项分布（人数 / 占比）</h4><div class="cf-stats">' + statHtml + "</div>" + correctHtml +
        '<h4 class="cf-h4">最近作答</h4><div class="cf-live-list">' + rows.slice(-20).map(function(r){
          return '<div class="cf-dm-row"><span class="cf-dm-nick">' + esc(r.display_name) + "</span><span class=\"cf-dm-text\">" + "ABCD"[r.choice] + "</span></div>";
        }).join("") + "</div>";
      var foot = '<button type="button" class="cf-btn" id="cfExportCsv">导出 CSV</button>' +
        '<button type="button" class="cf-btn ghost" data-cf-modal="liveBack">返回教师端</button>';
      openModal("答题统计", body, foot);
      byId("cfExportCsv").addEventListener("click", function(){
        exportStatsCsv(qid, counts, total, correct);
        toast("已导出 答题统计-q" + qid + ".csv");
      });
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
    getRoster: function(){ return state.roster; },
    analyzeRoster: analyzeRoster,      /* A1 自动化验收用 */
    rosterLineNo: rosterLineNo,        /* A1 自动化验收用 */
    pct: pct,                          /* A4 自动化验收用 */
    csvCell: csvCell,                  /* A4 自动化验收用 */
    saveAnswerKey: saveAnswerKey,      /* A4 自动化验收用 */
    getAnswerKey: getAnswerKey,        /* A4 自动化验收用 */
    exportStatsCsv: exportStatsCsv,    /* A4 自动化验收用 */
    /* A5 自动化验收用 */
    maskStudentId: maskStudentId,
    csvCell: csvCell,
    utf8Bytes: utf8Bytes,
    chooseUploadChannel: chooseUploadChannel,
    auditLine: auditLine,
    buildArchivePayload: buildArchivePayload,
    appendAudit: appendAudit,
    performArchive: performArchive,
    getOnlineSha: getOnlineSha,
    putOnline: putOnline,
    putWithRetry: putWithRetry,
    putViaGitData: putViaGitData,
    putFile: putFile,
    archiveAll: archiveAll,
    fetchAllDanmaku: fetchAllDanmaku,
    MAX_CONTENT_BYTES: MAX_CONTENT_BYTES
  };
})();
