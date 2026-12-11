# 维普（cqvip.com）文献数据抓取操作细则（v1.3.3 新增）

## 适用范围与边界

- **适用**：Gate 2 抓目录/题录/摘要/参考文献著录；Gate 0 补研究空白的具体参照文献。
- **能取**：题名、作者、机构、摘要原文、关键词、中图分类号/学科分类号、年卷期页码、参考文献著录条目、引用计数。
- **不取**：正文 PDF（付费墙后，交作者下载放 `范文/`，见 workflow-detail.md 2.4）。
- **纪律**：浏览器工具只用于读取公开页面已渲染的 DOM，**不代登录、不接收账号密码、不下载付费内容、不绕付费墙**。抓到的题录按 **B 级**登记进模板 H，核验载体填维普文献详情页 URL。
- 维普界面会改版，以下是 2026-12-11 实测路径；若元素结构变化，按同样思路现场调整，不要照抄选择器。

## 第一原则：先判断"数据存在"还是"没读到"

**这是本细则最重要的一条。** 维普详情页是 Nuxt SSR + 前端异步加载：网页文本抓取只能拿到服务端初始 HTML，参考文献标签是空占位 `(--)`，标签面板也是未填充的 div。**参考文献条目要等浏览器执行 JS 后才异步填充。**

曾因此误判：一篇文献抓不到条目就断言"维普未提供参考文献"，实际是数据要 JS 加载。反过来也有：另一篇确实无任何引用数据。**两者必须靠状态数据区分，不能凭抓取结果猜。**

### 操作：解 `window.__NUXT__` 状态

```bash
curl -sL --max-time 30 -A "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36" \
  "<详情页完整URL>" -o /tmp/cqvip.html
```

用 Python 提取 `window.__NUXT__=(function(...){...})(...)` 整段，去掉 `window.__NUXT__=` 前缀和结尾分号，写入临时文件；再用 node 执行：

```javascript
const fs = require('fs');
let obj = eval('(' + fs.readFileSync('/tmp/nuxt.txt', 'utf8') + ')');
let rd = obj.data[0].resData;
console.log(rd.refCnt, rd.ref2Cnt, rd.unityRefCnt, rd.byRefCnt);
console.log(JSON.stringify(rd.refDist), JSON.stringify(rd.ref2Dist));
```

判定：

| 状态数据 | 含义 | 下一步 |
|---|---|---|
| `refCnt` 为正整数，`refDist` 有值 | 已建引文索引，条目可抓 | 走下方"抓参考文献条目" |
| 所有引用字段均为 `null` | 该记录未建引文索引（常见于刚上线的新刊期文献） | 如实告知作者"该条暂无引文数据"；参考文献只能看正文 PDF，不推测、不用相似文献的引用充数 |
| `refCnt=0` | 确无引用 | 如实记录 |

`refDist` 的键是文献类型代码：`J`=期刊、`D`=学位论文、`S`=会议、`R`=报告等。它给出条数分布，可与页面引文脉络图上的「参考文献(N)」数字互相印证。

## 抓题录与摘要（网页文本抓取即可）

- 用网页抓取工具直接读 `https://www.cqvip.com/doc/journal/<id>?sign=...&expireTime=...&resourceId=<id>&type=1`。
- **URL 的 `sign` 和 `expireTime` 必须完整**：缺 `expireTime` 会被重定向到首页，sign 失效会得到 412。
- 可读到：题名、作者、机构、摘要逐字原文、关键词、中图分类号、学科分类号、来源期次页码。
- 读不到：参考文献条目、正文。摘要要逐字转录，不改写、不概括。

## 抓参考文献条目（必须浏览器执行 JS）

网页文本抓取拿不到条目——引文脉络里的「参考文献(N)」只是可点击节点，点击后才异步请求填充列表。用浏览器自动化：

```bash
npm install -g @playwright/cli@latest
export PATH="$PATH:$(npm bin -g 2>/dev/null)"

# 关键：有界面模式 + 完整原始 URL（sign 与 expireTime 都带上）
playwright-cli open --browser=chrome --headed "<详情页完整URL>"
playwright-cli snapshot          # 找到引文脉络中「参考文献(N)」节点的 ref 编号
playwright-cli click <ref编号>   # 展开条目列表
playwright-cli eval "(() => document.body.innerText.slice(i, i+2500))()"   # 读出条目
playwright-cli close-all
```

要点：
- **无头模式会被 412 拦**；`--headed`（有界面）才正常。`--browser=chrome` 用本机 Chrome 内核。
- URL 必须是从目录页取到的完整原始 URL，含 `sign` 和 `expireTime`；删参数会重定向首页。
- 条目按文献类型分组显示（如「期刊 共 1 条」「学位论文 共 2 条」），**分组和条数要与状态数据的 `refDist` 对照**，不一致时以页面实际显示为准并标注差异。
- 逐字抄录著录（作者/题名/类型标识/刊名/年卷期页/DOI），不按记忆补全。

## 已验证无效的路径（别重复试错）

| 路径 | 结果 | 原因 |
|---|---|---|
| 直接调 `/aCitationRecords/refInfoList` 接口 | 503 / 返回首页 | 需动态签名（`cqvip-sign`/`appId`/`timestamp`/`signature`），算法在分离 chunk 里，成本高 |
| `r.jina.ai` 等文本代理 | 连接失败 | 当前网络环境不可达 |
| 删除 URL 的 `expireTime` 或 `sign` | 重定向首页 / 412 | 签名与时效校验 |
| 无头浏览器抓取 | 412 Precondition Failed | 站点反爬指纹校验 |

## 实测记录（2026-12-11，《环球飞行》2026 年 9 期）

| 文献 | refCnt / refDist | 结果 |
|---|---|---|
| 大数据技术驱动下民用机场地面运行安全风险预警方案构建 | 3 / {J:2, D:1} | 浏览器读出 3 条，与用户截图逐字一致 |
| 直升机乘员座椅的抗坠毁吸能结构优化设计 | 全 null | 未建引文索引，参考文献查不到，需看正文 PDF |
| 新疆中小机场空域结构优化策略研究 | 3 / {D:2, J:1} | 浏览器读出 3 条（期刊 1 + 学位 2），与 refDist 一致 |

这三条实测印证：**状态数据判断 → 浏览器读条目**的两步法是可靠的，且能区分"数据不存在"与"没读到"。
