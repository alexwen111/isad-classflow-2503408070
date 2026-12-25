/* ===========================================================
   A4 答题统计增强 · 自动化验收脚本
   运行：node 测试/A4-答题统计增强.test.js
   说明：用 vm 加载真实 classflow.js（mock 最小 DOM），
         直接调用 ClassFlow 导出的真实函数（pct/csvCell/
         saveAnswerKey/getAnswerKey/exportStatsCsv）。
         全程使用假数据，不涉及真实学生。
   对照：考试文档 4.5 A4 + 4.6「自动化测试脚本 +3」
   =========================================================== */
"use strict";
var fs = require("fs");
var vm = require("vm");
var path = require("path");

var noop = function(){};
var capturedBlob = null;
var capturedName = null;
function makeEl(){
  return {
    style:{}, classList:{add:noop,remove:noop,toggle:noop},
    appendChild:noop, addEventListener:noop,
    querySelector:function(){return null;}, querySelectorAll:function(){return [];},
    setAttribute:noop, getAttribute:function(){return null;},
    focus:noop, scrollIntoView:noop, click:function(){ capturedName = this.download || capturedName; },
    removeChild:noop, insertBefore:noop,
    textContent:"", innerHTML:"", value:"", hidden:false,
    parentNode:{replaceChild:noop}
  };
}
var storage = {};
var ss = {};  // sessionStorage mock（答案 Map 落这里）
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
var sandbox = {
  console: console,
  localStorage: lsMock, sessionStorage: ssMock,
  Blob: function(parts, opts){ capturedBlob = Array.isArray(parts) ? parts.join("") : String(parts); this.parts = parts; },
  URL: { createObjectURL:function(){ return "blob:mock"; }, revokeObjectURL:noop },
  window: {
    addEventListener:noop,
    location:{href:"",search:"",origin:""},
    localStorage: lsMock,
    sessionStorage: ssMock
  },
  document: {
    body: makeEl(), head: makeEl(), documentElement: makeEl(),
    createElement:function(){ return makeEl(); },
    getElementById:function(){ return null; },
    querySelector:function(){ return null; }, querySelectorAll:function(){ return []; },
    addEventListener:noop, hidden:false
  },
  setTimeout:noop, clearTimeout:noop, setInterval:function(){return 0;}, clearInterval:noop,
  fetch:function(){ return Promise.resolve({ok:false}); },
  Promise:Promise, Date:Date, Math:Math, JSON:JSON,
  Uint8Array:Uint8Array, ArrayBuffer:ArrayBuffer,
  navigator:{onLine:true}, location:{href:""}
};
sandbox.window.window = sandbox.window;
sandbox.globalThis = sandbox;

var src = fs.readFileSync(path.join(__dirname, "..", "classflow.js"), "utf8");
vm.createContext(sandbox);
vm.runInContext(src, sandbox, {filename:"classflow.js"});
var CF = sandbox.window.ClassFlow;
if(!CF || typeof CF.exportStatsCsv !== "function"){
  console.error("加载失败：A4 函数未导出"); process.exit(1);
}

var pass=0, fail=0;
function ok(c,n,e){ if(c){pass++;console.log("  [PASS] "+n);}else{fail++;console.log("  [FAIL] "+n+(e?" -> "+e:""));} }
function section(t){ console.log("\n=== "+t+" ==="); }

// 假统计数据：A=2 B=5 C=1 D=2，total=10，正确答案 B(下标1)
var counts=[2,5,1,2], total=10, correct=1;

section("验收①：各选项人数占比（在原有基础上增强）");
ok(CF.pct(5,10)===50, "占比 5/10 = 50%", CF.pct(5,10));
ok(CF.pct(2,10)===20, "占比 2/10 = 20%");
ok(CF.pct(1,10)===10, "占比 1/10 = 10%");
ok(counts.reduce(function(a,b){return a+b;},0)===total, "人数合计=总数（占比基数正确）");

section("验收②：正确率（答案取教师会话 Map，不依赖 fetchQuestions）");
CF.saveAnswerKey(9001, 1);
ok(CF.getAnswerKey(9001)===1, "发布时存答案，统计时可读回", CF.getAnswerKey(9001));
ok(CF.getAnswerKey(9999)===null, "未记录答案的题返回 null（不误判）", CF.getAnswerKey(9999));
ok(CF.pct(counts[CF.getAnswerKey(9001)], total)===50, "正确率 = 正确项B人数5/总10 = 50%");
ok(Object.keys(JSON.parse(ss["isad_classflow_answer_map_v1"])).indexOf("9001")>-1, "答案 Map 落在 sessionStorage（会话级、非仓库）");

section("验收③：导出 CSV（选项/人数/占比/正确率）");
CF.exportStatsCsv(9001, counts, total, correct);
ok(/^\ufeff/.test(capturedBlob||""), "CSV 带 UTF-8 BOM（Excel 中文兼容）");
ok((capturedBlob||"").indexOf("选项,人数,占比,是否正确")>-1, "CSV 含表头 选项/人数/占比/是否正确");
ok((capturedBlob||"").indexOf("B,5,50%,正确")>-1, "CSV 正确项 B 标为正确且占比50%");
ok((capturedBlob||"").indexOf("A,2,20%,错误")>-1, "CSV 错误项 A 标为错误");
ok((capturedBlob||"").indexOf("正确率,50%")>-1, "CSV 含汇总正确率 50%");
ok(/答题统计-q9001\.csv/.test(capturedName||""), "文件名含题号", capturedName);

section("验收④：空状态 total=0 不出现 0 人卡片");
ok(CF.pct(0,0)===0, "空态下占比计算为 0，不崩溃", CF.pct(0,0));
ok(CF.pct(5,0)===0, "total=0 时除零被保护", CF.pct(5,0));
// showStats 中 total===0 走 openModal 显示"暂无作答"分支，见手工自测说明；此处验证底层函数安全

section("CSV 字段转义");
ok(CF.csvCell('a,b')==='"a,b"', "含逗号加引号", CF.csvCell('a,b'));
ok(CF.csvCell('a"b')==='"a""b"', "含引号双写转义", CF.csvCell('a"b'));

console.log("\n==============================");
console.log("A4 自动化验收结果：通过 "+pass+" / 失败 "+fail);
console.log("数据源：全部为假数据，无真实学生信息");
console.log("注：验收④空态展示分支需浏览器手工自测，见 A4-自测方法与验收说明.md");
console.log("==============================");
process.exit(fail===0?0:1);
