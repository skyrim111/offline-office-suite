# Win7 / 旧内核打不开怎么办 —— 兼容性说明

适用：`离线办公系统.html`（第 40 轮，2026-12-04）。本说明只讲"打不开、点开空白"这一类问题，不涉及具体业务功能。

## 一、先分清是哪一种"空白"

| 现象 | 真正原因 | 处理 |
| --- | --- | --- |
| 整页白，连左侧菜单和标题都没有 | 浏览器是 **IE 内核**（IE11、360"兼容模式"、QQ/搜狗兼容模式），解析不了程序用的 ES2017 语法，一个脚本都没跑起来 | 换 Chromium 内核，见第二节；本版会显示一张"请换浏览器"的说明页，不再纯白 |
| 只有某一个模块点开是空白，其他模块正常 | 这个模块的 `<script>` 段整体没跑起来：**assets 没跟着拷**，或内核太旧缺某个 API | 见第二、三节；本版会在这个模块里显示红色说明卡，写明缺什么 |
| 模块有界面，但按钮点了没反应 / 结果不出来 | 缺个别浏览器 API（旧内核） | 本版兼容层已自动补齐；仍不行看红卡提示 |
| 提示 `docx is not defined`、`pdfjsLib is not defined` | `assets\lib` 目录不在 HTML 同一层 | 把 assets 整个目录拷过去 |

判断内核最快的办法：在打开的窗口地址栏输入 `chrome://version` 回车，看第一行版本号。

## 二、Win7 上唯一可靠的做法：用 Chromium 109 内核

Win7 能用的最后一个 Chromium 大版本是 **109**（Chrome / Edge / Chromium 都一样）。本程序在 109 上不需要任何特殊设置。

1. **便携版（最推荐，不装任何东西）**
   1. 下载 Chromium 109 的 Windows 64 位压缩包（Chrome 109 是最后支持 Win7/8.1 的版本；Chromium 官方快照站 `chromium-browser-snapshots` 的 `Win_x64` 里 109 对应修订号 1093653 左右，国内镜像同样有 109 的整包）。
   2. 解压，把含 `chrome.exe` 的那一层文件夹**改名成 `browser`**，放到程序目录下，形成 `…\离线办公系统\browser\chrome.exe`。
   3. 双击 `启动系统.bat`。启动器会按顺序找 `browser\chrome.exe`、`浏览器\chrome.exe`、`Chromium\chrome.exe`、`chrome-win\chrome.exe`、`便携浏览器\chrome.exe`，找到就用它，找不到才回退系统里的 Edge / Chrome。
   4. 也可以直接把单位现有 Chrome 109 的安装目录整份拷过来当 `browser` 用。
   - 注意：不要把 Chrome/Edge 110 及以上放进 `browser`，它们在 Win7 上起不来。
2. **机器上本来就装着 Chrome 109 / Edge 109**：直接双击 `启动系统.bat`，启动器会从标准安装路径找到它。
3. **360 安全浏览器 / 360 极速浏览器**：点地址栏右侧的"闪电"图标，切到**极速模式**（不是"兼容模式"）。切完刷新一次页面。
4. **不要用**：IE11、QQ 浏览器/搜狗浏览器的"兼容模式"、任何"IE 内核"外壳、WPS 内置浏览器。这些连脚本都解析不了，程序没法救。

## 三、assets 必须和 HTML 一起拷（单模块白屏的第二大原因）

程序目录里这些必须同时存在、保持相对位置：

```
离线办公系统.html
启动系统.bat
assets\lib\        ← xlsx、jszip、pdf.js（新/旧两套内核）、docx、pdf-lib、file-saver 等
assets\fonts\      ← 包内兜底字体（仿宋/黑体/楷体/宋体/Times 子集）
assets\tesseract\  ← OCR 语言包
模板\
兜底清单.js
```

只拷一个 HTML 文件过去，表格合并、Word 导出、PDF、OCR 这些模块会打不开（旧版就是白屏）。分卷压缩包要**三卷都解压到同一个文件夹**再运行。

## 四、这一版为兼容做了什么（现代浏览器行为不变）

1. **旧内核垫片**：页面加载时检测缺失能力并就地补齐，全部是"没有才补"，浏览器本来有的绝不动。覆盖 21 项：`Object.fromEntries / hasOwn / groupBy`、`Array.at / findLast / findLastIndex / flat / flatMap / toSorted / toReversed`、`String.replaceAll / matchAll / at`、`Promise.allSettled / any / finally`、`Blob/File.arrayBuffer`、`Blob/File.text`、`Element.replaceChildren / append / prepend`、`structuredClone`、`crypto.randomUUID`、`queueMicrotask`、`CSS.escape` 等。
2. **模块级容错**：任一模块初始化抛错、或该模块脚本根本没加载成功，都不再留白，而是就地显示红色说明卡：错误原文、按错误类型给的修复建议、当前内核与已补项、启动期脚本错误、**重试**按钮、**复制诊断信息**按钮。
3. **IE 内核守卫**：检测到 IE/Trident 时铺一张全屏说明页，写明"请用启动系统.bat / Win7 用 browser\chrome.exe / 360 切极速模式"，避免一片纯白。
4. **启动器改造**：优先用随包便携浏览器，其次系统 Edge/Chrome，都没有时打印"Win7 请下载 Chromium 109 便携版放到 browser\chrome.exe"。命令行只保留 `--user-data-dir`、`--no-first-run`、`--no-default-browser-check`，不放开任何降安全等级开关。
5. **顶部兼容提示条**：内核低于 86 或补过 API 时，顶部出现一条黄色提示，写明当前内核和补了几项，带"详情/关闭"，关掉后记住选择（`localStorage: compatBarHidden`）。
6. **环境自检**（右上角 🩺）新增两行：`兼容层：内核版本 + 补了哪些项`、`启动期脚本错误`。
7. **双 PDF 内核自动切换**（2026-12-09）：启动时按内核版本与架构判定，旧内核（Chromium < 93，或 ARM64 上 < 100）加载 pdf.js 2.16 兼容构建，新内核走 3.11 标准版；`file://` 与旧内核环境自动关闭 Worker，避免跨域脚本报错。自检报告里「PDF 引擎」一行会写明当前用的是哪一套。
8. **渲染与缩略图容错**：PDF 页面渲染失败不再卡死翻页；缩略图解码/渲染失败显示「渲染失败」占位并附错误说明，不再一直停在「加载中…」；图片分支判空，杜绝空对象传入 `drawImage`。
9. **包内兜底字体**：程序自带仿宋、黑体、楷体、宋体、Times New Roman 子集字体，系统缺字时自动回退包内字体；自检字体行显示「未安装，已用包内字体兜底」。
10. **自检暴露真实堆栈**：收集未捕获异常与 Promise 未处理拒绝（unhandledrejection），报告中显示文件名、行号与前几行堆栈，不再只显示 `Script error.`。
11. **图标内嵌矢量 SVG**（2026-12-09）：左侧模块导航与顶部工具栏原彩色 emoji 全部改为 24×24 线性 SVG（`currentColor` 描边），不依赖系统 emoji 字形；麒麟 / 统信 ARM64 机器缺 emoji 字体时不再出现空白方块，静态导航与 JS 动态生成的按钮、标签一并覆盖。

## 五、云主机实测（模拟旧内核）

测试环境：云主机 Linux + Chromium 146，用 `evaluateOnNewDocument` 在页面脚本执行前删掉指定 API、并把 UA 伪装成 Win7，然后逐个点开 9 个模块，统计文字长度、控件数、页面报错。

| 模拟档位 | 删掉的 API | 9 个模块结果 | 页面报错 |
| --- | --- | --- | --- |
| 109（基线） | 不删 | 全部正常（文字 1638/396/512/495/229/486/576/792） | 0 |
| 78 | 10 项（structuredClone、randomUUID、at、replaceAll、replaceChildren、hasOwn、findLast…） | 全部正常，同上数值 | 0 |
| 63 | 21 项（再加 Blob/File.arrayBuffer、text、allSettled、any、finally、matchAll、flat、ResizeObserver…） | 全部正常，同上数值 | 0 |
| 缺 assets\lib | — | OCR 模块显示红色说明卡：`本模块的脚本没有加载成功` + 修复建议 + 重试 | 仅记录，不再白屏 |
| ARM64 / Chromium 92（国产机自带浏览器） | 伪装 `X11; Linux aarch64` + Chrome 92 UA | 自动走 pdf.js 2.16 兼容构建，Worker 关闭；PDF 页面渲染、文字提取均正常；9 模块遍历 0 报错 | 0 |

另有功能级验证：删除上述 API 后，`new Blob(['abcd']).arrayBuffer()` 返回 4、`Blob.text()` 正常、`structuredClone` 正常、`randomUUID` 返回合法 UUID、`[1,2,3].at(-1)=3`、`'a-b-c'.replaceAll('-','+')` 正常、`Promise.allSettled` 返回 fulfilled、`Object.hasOwn` 正常；顶部提示条文案为"兼容模式已启用 当前内核：Chrome 78，自动补齐 9 项旧内核缺失能力…"。

**结论**：只要内核是 Chromium 55 以上（语法层面），并在 63/78/109 这些老版本上，程序都能正常打开全部模块；本版又把"缺资源/缺 API"从白屏变成了看得懂的红卡。

**已知限制（如实说明）**：

- 以上旧内核是"删 API 模拟"出来的，不是真实 Win7 机器；真机若仍异常，请按第七节把诊断信息发回来。
- IE 内核（含 360 兼容模式）无解：ES2017 语法 IE 无法解析，只能显示说明页，必须换内核。
- 页面用了 CSS `flex gap`，Chrome 84 以下只是**间距偏紧**，不影响功能和内容。
- OCR、超大 PDF 在 109 上比新内核慢，属正常；大批量识别建议在新机器上做。

## 六、Win7 上 3 分钟自检清单

1. 双击 `启动系统.bat`，窗口打开后地址栏输入 `chrome://version`，确认版本是 **109**（不是 63/78，更不是 IE）。
2. 依次点开 9 个模块：公文排版、审计底稿、表格清理合并、Excel 按列拆分、Excel 解密、OCR 与 PDF、PDF 图片转换、文件同步、文档搜索——每个都要有内容或正常的空状态提示。
3. 看顶部有没有黄色兼容条；点"详情"能列出补了哪些能力，说明垫片生效。
4. 点右上角 🩺 环境自检，确认"兼容层"一行是 ✅/⚠️ 而不是 ❌，"启动期脚本错误"为空。
5. 随便导出一个 Word，确认能打开（验证 assets\lib 里的库都加载到了）。

## 七、还是打不开时，请给我这三样

1. 出问题模块红卡上的"**复制诊断信息**"结果（含错误原文、内核版本、补失败项、启动期脚本错误）。
2. `chrome://version` 的截图（我要确认到底哪个内核）。
3. 程序目录的截图或文件清单（确认 `assets\lib`、`assets\tesseract`、`模板` 是否都在）。

有这三样基本能一次定位：是内核问题、缺资源，还是某个具体 API 在 109 上行为不同。
