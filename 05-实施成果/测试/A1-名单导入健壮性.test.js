/* ===========================================================
   A1 名单导入健壮性 · 自动化验收脚本
   运行：node 测试/A1-名单导入健壮性.test.js
   说明：用 vm 加载真实 classflow.js（mock 最小 DOM），
         直接调用 ClassFlow.parseText / analyzeRoster 旧真实函数，
         全程使用假学号，不涉及任何真实学生数据。
   对照：考试文档 4.5 A1 四项验收 + 4.6「自动化测试脚本 +3」
   =========================================================== */
"use strict";
var fs = require("fs");
var vm = require("vm");
var path = require("path");

// ---- mock 最小浏览器环境（只为让脚本能被 vm 加载，不触发任何真实逻辑）----
var noop = function(){};
var fakeEl = {
  style:{}, classList:{add:noop, remove:noop, toggle:noop},
  appendChild:noop, addEventListener:noop, querySelector:function(){return null;},
  querySelectorAll:function(){return [];}, setAttribute:noop, getAttribute:function(){return null;},
  focus:noop, scrollIntoView:noop, click:noop, removeChild:noop, insertBefore:noop,
  textContent:"", innerHTML:"", value:"", hidden:false, parentNode:{replaceChild:noop}
};
var storage = {};
var sandbox = {
  console: console,
  window: {
    addEventListener: noop,
    location: {href:"", search:"", origin:""},
    localStorage: {
      getItem:function(k){ return Object.prototype.hasOwnProperty.call(storage,k)?storage[k]:null; },
      setItem:function(k,v){ storage[k]=String(v); },
      removeItem:function(k){ delete storage[k]; }
    },
    sessionStorage: { getItem:function(){return null;}, setItem:noop, removeItem:noop },
    ClassFlow: null
  },
  document: {
    body: fakeEl, head: fakeEl, documentElement: fakeEl,
    createElement:function(){ return Object.assign({}, fakeEl); },
    getElementById:function(){ return null; },
    querySelector:function(){ return null; },
    querySelectorAll:function(){ return []; },
    addEventListener: noop,
    hidden: false
  },
  setTimeout: function(fn){ return 0; },      // 不真正执行定时器，避免轮询
  clearTimeout: noop,
  setInterval: function(){ return 0; },
  clearInterval: noop,
  fetch: function(){ return Promise.resolve({ok:false}); },
  Promise: Promise, Date: Date, Math: Math, JSON: JSON,
  Uint8Array: Uint8Array, ArrayBuffer: ArrayBuffer,
  navigator: {onLine:true}, location: {href:""}
};
sandbox.window.window = sandbox.window;
sandbox.globalThis = sandbox;

var src = fs.readFileSync(path.join(__dirname, "..", "classflow.js"), "utf8");
vm.createContext(sandbox);
vm.runInContext(src, sandbox, {filename:"classflow.js"});
var CF = sandbox.window.ClassFlow;
if(!CF || typeof CF.analyzeRoster !== "function"){
  console.error("加载失败：ClassFlow.analyzeRoster 未导出");
  process.exit(1);
}

// ---- 测试工具 ----
var pass = 0, fail = 0;
function ok(cond, name, extra){
  if(cond){ pass++; console.log("  [PASS] " + name); }
  else { fail++; console.log("  [FAIL] " + name + (extra?" -> "+extra:"")); }
}
function section(t){ console.log("\n=== " + t + " ==="); }

// 假数据：表头 序号,学号,姓名,专业 ; 之后每行是数据
// 用假的 10 位学号，含 1 个重复、1 个非数字、1 个专业空
var csv =
  "序号,学号,姓名,专业\n" +
  "1,2023999901,测试甲,信息资源管理\n" +      // 正常
  "2,2023999902,测试乙,档案学\n" +             // 正常
  "3,2023999901,测试丙,信息资源管理\n" +      // 重复学号（与数据第1行，即源第2行重复）
  "4,abc123,测试丁,档案学\n" +                 // 学号格式非法（含字母，非8-12位数字）
  "5,2023999905,测试戊,\n" +                   // 专业为空
  "6,2023999906,测试己,信息资源管理\n";        // 正常

var parsed = CF.parseText(csv);
var mapping = {序号:0, 学号:1, 姓名:2, 专业:3};

section("验收0：解析与行号");
ok(parsed.rows.length === 6, "解析出 6 行数据", "实际 " + parsed.rows.length);
ok(CF.rosterLineNo(parsed, 0) === 2, "有表头时数据第0行 = 源第2行", CF.rosterLineNo(parsed,0));

var diag = CF.analyzeRoster(parsed, mapping, null);
var byIdx = {}; diag.rows.forEach(function(d){ byIdx[d.idx]=d; });

section("验收①：重复学号检测 + 源数据行号");
ok(byIdx[2].skip === true, "数据第3行(源第4行)重复学号被跳过", JSON.stringify(byIdx[2]));
ok(/第4行/.test(byIdx[2].skipReason) && /重复/.test(byIdx[2].skipReason),
   "重复原因含源行号“第4行”", byIdx[2].skipReason);
ok(/第2行/.test(byIdx[2].skipReason),
   "重复原因指向首次出现的“第2行”", byIdx[2].skipReason);
ok(byIdx[0].skip === false, "正常行未被误判（防误判正常数据）");

section("验收②：学号非8-12位数字给出行号提示");
ok(byIdx[3].skip === true, "数据第4行(源第5行)非法学号被跳过");
ok(/第5行/.test(byIdx[3].skipReason) && /8.?12/.test(byIdx[3].skipReason),
   "非法原因含源行号与“8-12位数字”判据", byIdx[3].skipReason);

section("验收③：专业为空填「未填写」并在预览标注");
ok(byIdx[4].majorEmpty === true, "专业空行被标记 majorEmpty");
ok(byIdx[4].skip === false, "专业空不是跳过项（仍可导入）");
ok(byIdx[4].issues.some(function(x){return /未填写/.test(x) && /第6行/.test(x);}),
   "专业空提示含源行号与“未填写”", JSON.stringify(byIdx[4].issues));

section("验收④：导入汇总 成功N / 跳过M");
ok(diag.success === 4, "成功 4 行（2/3正常 + 专业空 + 末行正常）", "实际 "+diag.success);
ok(diag.skipped === 2, "跳过 2 行（重复 + 格式非法）", "实际 "+diag.skipped);
ok(diag.success + diag.skipped === 6, "成功+跳过 = 总行数（无遗漏/无重复计）");

section("补充：append 模式与现有名单比对");
var existing = [{学号:"2023999999", 姓名:"已存在"}];
var diag2 = CF.analyzeRoster(parsed, mapping, existing);
var csv2 = "序号,学号,姓名,专业\n1,2023999999,测试庚,档案学\n";
var parsed2 = CF.parseText(csv2);
var diag3 = CF.analyzeRoster(parsed2, {学号:1,姓名:2,专业:3}, existing);
ok(diag3.rows[0].skip === true && /现有名单/.test(diag3.rows[0].skipReason),
   "append 模式下与现有名单重复被检出", JSON.stringify(diag3.rows[0]));

console.log("\n==============================");
console.log("A1 自动化验收结果：通过 " + pass + " / 失败 " + fail);
console.log("数据源：全部为假学号，无真实学生数据");
console.log("==============================");
process.exit(fail === 0 ? 0 : 1);
