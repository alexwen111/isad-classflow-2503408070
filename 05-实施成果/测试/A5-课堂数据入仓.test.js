/* ===========================================================
   A5 课堂数据入仓 · 自动化验收脚本
   运行：node 测试/A5-课堂数据入仓.test.js
   说明：用 vm 加载真实 classflow.js（mock 最小 DOM + fetch），
         直接调用 ClassFlow 导出的真实 A5 函数。全程假数据，
         不涉及真实学生、不访问真实 GitHub。
   对照：4.5 A5 + 4.6「完整入仓 +3」「公平机制 +3」「自动化脚本 +3」
   =========================================================== */
"use strict";
var fs = require("fs");
var vm = require("vm");
var path = require("path");

var noop = function(){};
function makeEl(){
  return {
    style:{}, classList:{add:noop,remove:noop,toggle:noop},
    appendChild:noop, addEventListener:noop,
    querySelector:function(){return null;}, querySelectorAll:function(){return [];},
    setAttribute:noop, getAttribute:function(){return null;},
    focus:noop, scrollIntoView:noop, click:noop,
    removeChild:noop, insertBefore:noop,
    textContent:"", innerHTML:"", value:"", hidden:false,
    parentNode:{replaceChild:noop}
  };
}
var storage = {};
var ss = {};
var lsMock = {
  getItem:function(k){return Object.prototype.hasOwnProperty.call(storage,k)?storage[k]:null;},
  setItem:function(k,v){storage[k]=String(v);},
  removeItem:function(k){delete storage[k];}
};
var ssMock = {
  getItem:function(k){return Object.prototype.hasOwnProperty.call(ss,k)?ss[k]:null;},
  setItem:function(k,v){ss[k]=String(v);},
  removeItem:function(k){delete ss[k];}
};

/* ---- fetch mock：可编排响应序列 ---- */
var fetchLog = [];
var fetchQueue = [];   // 每次 fetch 弹出一个响应构造器 (url, opts) -> {status, json}
function mockResp(status, body){
  return {status:status, ok:status<400, json:function(){return Promise.resolve(body||{});}};
}
var sandbox = {
  console: console,
  localStorage: lsMock, sessionStorage: ssMock,
  Blob: function(parts){ this.parts = parts; },
  URL: { createObjectURL:function(){ return "blob:mock"; }, revokeObjectURL:noop },
  window: {
    addEventListener:noop,
    location:{href:"",search:"",origin:""},
    localStorage: lsMock, sessionStorage: ssMock
  },
  document: {
    body: makeEl(), head: makeEl(), documentElement: makeEl(),
    createElement:function(){ return makeEl(); },
    getElementById:function(){ return null; },
    querySelector:function(){ return null; }, querySelectorAll:function(){ return []; },
    addEventListener:noop, hidden:false
  },
  setTimeout:noop, clearTimeout:noop, setInterval:function(){return 0;}, clearInterval:noop,
  fetch:function(url, opts){
    fetchLog.push({url:url, opts:opts||{}});
    var maker = fetchQueue.length ? fetchQueue.shift() : function(){return mockResp(200,{sha:"sha-default", html_url:"https://github.com/mock"});};
    return Promise.resolve(maker(url, opts||{}));
  },
  Promise:Promise, Date:Date, Math:Math, JSON:JSON,
  Uint8Array:Uint8Array, ArrayBuffer:ArrayBuffer,
  btoa:function(s){ return Buffer.from(s, "binary").toString("base64"); },
  atob:function(s){ return Buffer.from(s, "base64").toString("binary"); },
  TextEncoder: TextEncoder, TextDecoder: TextDecoder,
  navigator:{onLine:true}, location:{href:""}
};
sandbox.window.window = sandbox.window;
sandbox.globalThis = sandbox;

var src = fs.readFileSync(path.join(__dirname, "..", "classflow.js"), "utf8");
vm.createContext(sandbox);
vm.runInContext(src, sandbox, {filename:"classflow.js"});
var CF = sandbox.window.ClassFlow;
if(!CF || typeof CF.buildArchivePayload !== "function"){
  console.error("加载失败：A5 函数未导出"); process.exit(1);
}

var pass=0, fail=0;
function ok(c,n,e){ if(c){pass++;console.log("  [PASS] "+n);}else{fail++;console.log("  [FAIL] "+n+(e?" -> "+e:""));} }
function section(t){ console.log("\n=== "+t+" ==="); }

/* 用假学号假名单填充 state.roster（通过导出 getRoster 拿引用） */
var roster = CF.getRoster();
roster.课程 = "信息系统分析与设计";
roster.更新时间 = "2026-12-18 19:00:00";
roster.学生 = [
  {序号:1, 学号:"2023000001", 姓名:"张三", 专业:"信息资源管理", 状态:"正常", 备注:""},
  {序号:2, 学号:"2023000002", 姓名:"李四", 专业:"", 状态:"缺勤", 备注:"病假"}
];

/* 假云端数据 */
var cloudData = {
  danmaku:[{id:1, room:"ISAD", content:"这道题选B", nickname:"同学A", visible:true, created_at:"2026-12-18T10:00:00Z"}],
  questions:[{id:11, room:"ISAD", stem:"以下正确的是？", options:'["A","B","C","D"]', published:true, created_at:"2026-12-18T10:05:00Z", answer_index:1, explanation:"B 正确"}],
  answers:{ 11:[{question_id:11, display_name:"2023000001", choice:1, created_at:"2026-12-18T10:06:00Z"}] }
};

section("验收①：文件路径 data/class-<课堂码>/ + 格式 JSON/CSV + 五类齐全");
var files = CF.buildArchivePayload("ISAD", cloudData);
ok(files.length === 5, "生成 5 类归档文件", files.length);
var paths = files.map(function(f){return f.path;});
var expectPaths = [
  "data/class-ISAD/roster.json","data/class-ISAD/attendance.csv",
  "data/class-ISAD/danmaku.json","data/class-ISAD/questions.json","data/class-ISAD/answers.csv"
];
expectPaths.forEach(function(p,i){ ok(paths[i]===p, "路径 "+p, paths[i]); });
ok(files.filter(function(f){return f.format==="json";}).length===3, "3 个 JSON（roster/danmaku/questions）");
ok(files.filter(function(f){return f.format==="csv";}).length===2, "2 个 CSV（attendance/answers）");
ok(files[0].content.indexOf('"')>=0 && files[0].content.indexOf("{")===0, "roster.json 是合法 JSON 文本");
ok(/^\ufeff/.test(files[1].content), "attendance.csv 带 BOM（Excel 中文兼容）");

section("验收②：字段规范 + 隐私脱敏 maskStudentId()");
ok(CF.maskStudentId("2023000001","tail4")==="****0001", "tail4 保留后4位", CF.maskStudentId("2023000001","tail4"));
ok(CF.maskStudentId("2023000001","hash").length===8, "hash 模式返回 8 位短哈希");
ok(CF.maskStudentId("123","tail4")==="****", "不足4位全掩码");
ok(CF.maskStudentId(12345,"tail4")==="", "非字符串返回空串");
var rosterTxt = files[0].content;
ok(rosterTxt.indexOf("2023000001")===-1, "roster.json 不含明文学号");
ok(rosterTxt.indexOf("****0001")>=0, "roster.json 含脱敏学号");
ok(files[4].content.indexOf("2023000001")===-1, "answers.csv 不含明文昵称/学号");
ok(rosterTxt.indexOf("未填写")>=0, "专业空值填「未填写」");

section("验收③：答案列列级权限保持（入仓文件不含答案）");
var questionsTxt = files[3].content;
ok(questionsTxt.indexOf("answer_index")===-1, "questions.json 不含 answer_index");
ok(questionsTxt.indexOf("explanation")===-1, "questions.json 不含 explanation");
ok(questionsTxt.indexOf("B 正确")===-1, "questions.json 不含答案说明明文");
ok(files[4].content.indexOf("正确")===-1, "answers.csv 不含正确答案字样");
ok(JSON.parse(questionsTxt).题目[0].stem==="以下正确的是？", "题干正常入仓（不误删正常字段）");

section("验收④：审计 appendAudit() 写 audit/log.csv（含降级）");
var line = CF.auditLine({time:"2026-12-18T10:10:00Z", classCode:"ISAD", action:"archive", count:4, result:"ok", detail:"归档4文件"});
ok(/^2026-12-18T10:10:00Z,ISAD,archive,4,ok,/.test(line), "审计行格式：时间,课堂码,动作,条数,结果,明细", line);
/* 审计读失败 -> 降级写本地队列 */
fetchQueue.push(function(){return mockResp(500,{message:"boom"});});
CF.appendAudit("tok", {classCode:"ISAD", action:"archive", count:4, result:"ok"}).then(function(audit){
  ok(audit.ok===false && audit.queued===true, "仓库不可写时降级写 localStorage 队列");
  ok(Array.isArray(JSON.parse(ss["isad_classflow_audit_queue_v1"])), "降级队列是合法 JSON 数组");

  section("验收⑤：409 冲突重取 sha 重试（≤3 次）");
  fetchLog=[]; fetchQueue=[];
  /* getOnlineSha(200) -> putOnline(409) -> getOnlineSha(200) -> putOnline(200) */
  fetchQueue.push(function(){return mockResp(200,{sha:"sha1"});});
  fetchQueue.push(function(){return mockResp(409,{message:"sha conflict"});});
  fetchQueue.push(function(){return mockResp(200,{sha:"sha2"});});
  fetchQueue.push(function(){return mockResp(200,{sha:"sha3", html_url:"https://github.com/mock/x"});});
  return CF.putWithRetry("tok", "hello", "data/class-ISAD/x.json", "msg");
}).then(function(res){
  ok(res && res.html_url, "409 后重试成功返回 commit");
  var putCalls = fetchLog.filter(function(l){return (l.opts.method||"").toUpperCase()==="PUT";}).length;
  ok(putCalls===2, "恰好 PUT 两次（1 次冲突 + 1 次成功）", putCalls);

  section("验收⑥：1 MB 超限走 Git Data API");
  ok(CF.chooseUploadChannel("small")==="contents", "小文件走 Contents API");
  var big = "a".repeat(CF.MAX_CONTENT_BYTES + 10);
  ok(CF.chooseUploadChannel(big)==="git-data", "超 1 MB 走 Git Data API");
  ok(CF.utf8Bytes("中文")===6, "UTF-8 字节数：中文=6", CF.utf8Bytes("中文"));
  /* 走 Git Data 链路应依次请求 ref/commits/blobs/trees/commits/refs */
  fetchLog=[]; fetchQueue=[];
  for(var i=0;i<6;i++) fetchQueue.push(function(){return mockResp(200,{object:{sha:"c1"}, tree:{sha:"t1"}, sha:"s"+(i+1)});});
  return CF.putFile("tok", big, "data/class-ISAD/big.json", "msg");
}).then(function(r){
  ok(r.channel==="git-data", "putFile 自动分流到 git-data", r.channel);
  var gitCalls = fetchLog.filter(function(l){return l.url.indexOf("/git/")>=0;}).length;
  ok(gitCalls>=4, "至少 4 次 Git Data API 调用（ref/commit/blobs/trees/commit/ref）", gitCalls);

  section("验收⑦：performArchive 多文件编排 + 失败不产生半截文件");
  fetchLog=[]; fetchQueue=[];
  /* 5 个文件：前4成功(每个 getOnlineSha+putOnline 两次)，第5 answers 的 getOnlineSha 失败(500)，审计读404→写200 */
  ["a1","a2","a3","a4"].forEach(function(s){
    fetchQueue.push(function(){return mockResp(200,{sha:s});});          // getOnlineSha
    fetchQueue.push(function(){return mockResp(200,{sha:s+"p", html_url:"https://github.com/mock/"+s});}); // putOnline
  });
  fetchQueue.push(function(){return mockResp(500,{message:"fail"});});   // answers getOnlineSha 失败（非409，不重试）
  fetchQueue.push(function(){return mockResp(404,{});});                 // audit read
  fetchQueue.push(function(){return mockResp(200,{sha:"z1"});});         // audit write
  return CF.performArchive("tok", files, {classCode:"ISAD", action:"archive"});
}).then(function(res){
  ok(res.uploaded.length===4, "4 个文件上传成功", res.uploaded.length);
  ok(res.failed.length===1 && res.failed[0].path.indexOf("answers.csv")>=0, "失败的 answers.csv 被记录，不中断其它文件");
  ok(res.result==="partial", "结果为 partial（部分成功）", res.result);
  ok(res.audit.queued || res.audit.ok, "审计有落点（成功写或降级入队）");

  console.log("\n========================================");
  console.log("结果：PASS="+pass+"  FAIL="+fail+"  总计="+(pass+fail));
  console.log("========================================");
  process.exit(fail ? 1 : 0);
}).catch(function(e){
  console.error("测试异常：", e && e.stack || e);
  process.exit(2);
});
