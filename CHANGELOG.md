# CHANGELOG（变更说明）

| 项目 | 内容 |
| --- | --- |
| 学号 / 姓名 | 2503408070 / 张力文 |
| 选题 | 课堂数据仓（方向 1 + 2） |
| 对应评分点 | 4.5 任务 C：版本管理与数据留存（4 分） |
| 代码基线 | 教师发放仓库副本（已归档到 `05-实施成果/`），未改动线上生产分支 |
| 验证数据 | 全部为假学号 / 假数据，未使用真实名单 |

> 四要素齐全：每条变更均列 **改动文件 / 改动原因 / 验证命令 / 结果**。命令在 `05-实施成果/` 下执行，`node` 为托管版；输出已重定向核对，截图/文本证据见 `05-实施成果/测试/`。

---

## 变更记录

### [v1.3.0] - 2026-12-18 - A5 课堂数据入仓

| 改动文件 | 改动原因 | 验证命令 | 结果 |
| --- | --- | --- | --- |
| `classflow.js`：新增 `ARCHIVE_DIR` / `MAX_CONTENT_BYTES` / `maskStudentId()` / `utf8Bytes()` / `chooseUploadChannel()` / `auditLine()` / `buildArchivePayload()` / `appendAudit()` / `performArchive()` / `putFile()` / `putWithRetry()` / `putViaGitData()` / `fetchAllDanmaku()` / `archiveAll()` / `readTokenFromModal()`；上传弹窗新增「归档全部数据」按钮 | 4.5 A5 + 4.6：原 `performUpload()` 仅上传名单单文件；改为把名单/考勤/弹幕/题目/答卷五类过程数据以 JSON/CSV 写入 `data/class-<课堂码>/`，补学号脱敏、答案列隔离、审计留痕、409 重取 sha 重试、>1 MB 走 Git Data API、失败隔离不产生半截文件 | `node --check classflow.js`；`node 测试/A5-课堂数据入仓.test.js`；回归 `node 测试/A1-名单导入健壮性.test.js`、`node 测试/A4-答题统计增强.test.js` | `node --check` 退出码 0、无输出；A5 自动化验收 **37/37 PASS，exit=0**；A1、A4 回归均 exit=0。结果见 `测试/A5-运行结果.txt`，字段/脱敏/审计说明见 `测试/A5-自测方法与验收说明.md`，静态样例见 `样例归档/` |

### [v1.2.0] - 2026-12-18 - A4 答题统计增强

| 改动文件 | 改动原因 | 验证命令 | 结果 |
| --- | --- | --- | --- |
| `classflow.js`：`showStats()` 重写；新增 `ANSWER_MAP_KEY` / `saveAnswerKey()` / `getAnswerKey()` / `pct()` / `csvCell()` / `exportStatsCsv()` / `downloadFile()`；发布分支写入答案 Map | 4.5 A4：占比在原有基础上统一走 `pct()`；新增正确率（答案取教师会话 `sessionStorage` Map，不依赖 `fetchQuestions()`，保持答案列隔离）；新增 CSV 导出（BOM + 转义）；`total=0` 显示「暂无作答」空状态而非 0 人卡片 | `node --check classflow.js`；`node 测试/A4-答题统计增强.test.js` | `node --check` 退出码 0、无输出；自动化验收 **18/18 PASS，exit=0**，见 `测试/A4-运行结果.txt`；空态展示分支需浏览器手工自测，方法见 `测试/A4-自测方法与验收说明.md` |

### [v1.1.0] - 2026-12-18 - A1 名单导入健壮性

| 改动文件 | 改动原因 | 验证命令 | 结果 |
| --- | --- | --- | --- |
| `classflow.js`：`renderPreview()` / `confirmImport()` / `showImportSuccess()`；新增纯逻辑 `analyzeRoster()` / `rosterLineNo()` | 4.5 A1：原 `confirmImport()` 对重复学号静默跳过、无格式校验、专业空存空串、汇总只报成功数；改为重复检测并标源行号、非 8–12 位数字给行号、专业空填「未填写」并标注、汇总显示「成功 N / 跳过 M」及逐条原因 | `node --check classflow.js`；`node 测试/A1-名单导入健壮性.test.js` | `node --check` 退出码 0、无输出；自动化验收 **15/15 PASS，exit=0**，见 `测试/A1-运行结果.txt`；四项手工自测方法见 `测试/A1-自测方法与验收说明.md`；不破坏 replace/append 导入模式 |

### [v1.0.0] - 基线 - 源码归档

| 改动文件 | 改动原因 | 验证命令 | 结果 |
| --- | --- | --- | --- |
| `classflow.js`、`classflow-cloud.js`、`style.css`、`选课名单.json` | 归档教师发放仓库副本作为开发基线，未修改线上生产分支 | `node --check classflow.js`；`node --check classflow-cloud.js` | 两文件均退出码 0、无输出 |

> `classflow-cloud.js` 本轮仅作基线归档，**无功能改动**；任务 B 要求的两 JS 语法检查均已通过。

---

## 数据入仓说明（任务 C：路径 / 格式 / 字段 / 提交频率）

| 要素 | 说明 |
| --- | --- |
| 路径 | 过程数据 `data/class-<课堂码>/`（如 `data/class-ISAD/`）；审计 `audit/log.csv` |
| 格式 | 名单 / 弹幕 / 题目用 JSON（UTF-8）；考勤 / 答卷 / 审计用 CSV（UTF-8 BOM，Excel 兼容） |
| 字段 | `roster.json`：学号（脱敏）、姓名、专业（空填「未填写」）、状态；`attendance.csv`：脱敏学号、状态、时间；`danmaku.json`：id、room、display_name、text、created_at；`questions.json`：id、room、stem、options、published、created_at（**不含 answer_index / explanation**）；`answers.csv`：题号、脱敏 display_name、choice、created_at（**不含正确答案**）；`audit/log.csv`：时间,课堂码,动作,条数,结果,明细 |
| 提交频率 | 每课堂一次 commit（`chore(data): 归档课堂 <课堂码>`），非每条弹幕一次；PAT 仅会话级使用，不写入仓库文件 |

---

## Git 提交记录

> 本次改动的语义化 commit message（一条覆盖三项改进）：

```
feat(classflow): 完成 A1 名单健壮性、A4 统计增强与 A5 课堂数据入仓
```

| commit | message |
| --- | --- |
| `4ae803ab0d435fface415eaf5c044abc68b2b607`（短 `4ae803a`） | `docs(changelog): 回填语义化 commit 的真实 hash` |
| `81bb25a7f69413231270727189e56e3e0a015a21`（短 `81bb25a`） | `feat(classflow): 完成 A1 名单健壮性、A4 统计增强与 A5 课堂数据入仓` |

> `81bb25a` 为项目首次提交（root commit，55 个文件、6333 行新增），即本次三项改进的主提交；`4ae803a` 为把真实 hash 回填进本文件后的文档提交。两者 hash 均由 `git rev-parse HEAD` 从本地仓库实际读出，非伪造。若现场演示需在新仓库提交，hash 会不同——提交后用 `git log --oneline` 取新 hash 替换上表即可，message 不变。

---

## 4.5 任务 C 逐条自检

| 满分标准（4 分） | 分值 | 本文件对应位置 | 判定 |
| --- | --- | --- | --- |
| ≥1 次语义化 commit | 1 | 「Git 提交记录」已附 2 条真实 hash（`81bb25a`、`4ae803a`）+ 语义化 message | ✅ |
| CHANGELOG 记录改动文件、改动原因、验证命令与结果 | 2 | 「变更记录」每条四要素齐全 | ✅ |
| 说明课堂数据入仓路径 / 格式 / 字段 / 提交频率 | 1 | 「数据入仓说明」四项齐全 | ✅ |
| 扣分规则：无 commit −2；CHANGELOG 每缺一要素 −0.5；无入仓说明 −1 | — | 已逐项覆盖，无缺项 | 预计不扣分 |

> 核验命令（不受后续文档提交影响）：`git log --oneline --grep="feat(classflow)"` → 输出 `81bb25a feat(classflow): 完成 A1 名单健壮性、A4 统计增强与 A5 课堂数据入仓`；`git cat-file -t 81bb25a7f69413231270727189e56e3e0a015a21` → 输出 `commit`。hash 由本地仓库实际读出，未伪造。现场演示时若换用你的 GitHub 仓库重新提交，用新 hash 替换「Git 提交记录」表即可。
