# dsh-preview-plus

补上 DSH 文件面板「预览不了」的格式：启用宏的表格直接读成表格、影音就地播放、压缩包列目录、其余二进制文件给一张文件信息卡。

## 为什么需要它

内置预览插件（`@deepseek-ai/dsh-client-ui-sidebar-documentpreview`）给每种格式写死了一份后缀清单：

| 渲染器 | 认的后缀 |
|---|---|
| 表格 | `xlsx` `xls` `csv` `tsv` |
| Office（走 Host 转 PDF） | `doc` `docx` `ppt` `pptx` |
| 图片 / PDF / Markdown / HTML / 代码 / 纯文本 | 各自的后缀 |

`.xlsm` 一个都不在：它本质是和 `.xlsx` 同一套 OOXML 包（多一个 `vbaProject.bin`），但清单里没有它，于是掉到「纯文本」兜底，读到二进制就停在「该格式文件暂时无法预览」。Office 那条路也走不通——Host 的 office-kit 只接受 doc/docx/xls/xlsx/ppt/pptx，传 `.xlsm` 直接 `unsupported-format`。

这个插件用内置插件自己的公开扩展点补位，不改核心包：

- `ctx.documentPreviews.register({ id, extensions, binaryExtensions, priority: 'extension', loading: 'bytes-complete' })`
- 把渲染组件注册进 `sidebar.right.tab.document` 这个 keyed 插槽，key 就是上面的 id

## 装了什么

| 渲染器 | 认的后缀 | 看到什么 |
|---|---|---|
| 表格 | `xlsm` `xltx` `xltm` | 工作表切换标签 + 行列网格；共享字符串、内联字符串、数字、百分比、日期、加粗都还原 |
| 影音 | `mp4` `m4v` `webm` `ogv` `mov` `avi` `mkv`，`mp3` `m4a` `wav` `aac` `flac` `ogg` `opus` `wma` | 浏览器自带控件直接播放（Blob URL，不落盘） |
| 压缩包 | `zip` | 包内文件清单与大小 |
| 文件信息 | `7z` `rar` `gz` `tgz` `bz2` `xz` `zst` `tar` `jar` `exe` `dll` `so` `dylib` `bin` `o` `class` `pyc` `wasm` `ttf` `otf` `woff` `woff2` `eot` `dmg` `iso` `img` `sqlite` `db` `psd` `ai` `sketch` `tif` `tiff` `heic` `heif` `odt` `ods` `odp` `pages` `numbers` `xlsb` | 大小、识别出的容器类型、开头 512 字节的十六进制 |

后缀不与内置渲染器冲突：内置的优先（`priority: 'builtin'`），本插件只在没有内置渲染器时才被选中。所以 `.xlsx`、`.docx`、`.png` 仍然走内置那条路。

## 改与存

预览不再只是看：格子可以直接改，改完写回 `.xlsm`。

- 点格子就能输入；Enter 往下、Tab 往右、Esc 放弃这一格。整片数据可以直接从 Excel 复制、选中左上角粘进来（按 Tab/换行拆格）。
- 底部条显示「N 格已改，未保存」，三个按钮：放弃修改 / 另存副本 / 保存。
- **保存**（默认改原文件）：先把原文件复制成 `原名.bak-YYYYMMDD-HHMMSS.xlsm`，再写临时文件、原子替换；返回里带新的哈希，连着改第二次不用刷新。
- **另存副本**：在同目录生成 `原名-修订-时间戳.xlsm`，原文件一个字节都不动。
- **冲突一律拒绝**：保存前核对文件哈希。你在 Excel 里存过、或文件被 Excel/WPS 占用，直接 409 并说明原因，不会两边互相覆盖。文件被占用时提示关掉程序或改用另存。
- **只动你改的那几格**：只重写真正变化的 worksheet 部件，其余条目（宏、样式、图片、合并、打印设置、共享字符串表）按原压缩字节原样搬运；改动的格子保留原来的样式索引，所以数字格式、字体、边框不变；字符串写成 inline string，不碰共享字符串表。
- **公式格锁死**：含 `<f>` 的格子不可编辑，Host 端也会再拒一次，避免把公式悄悄替换成数字。
- 写回后给工作簿打上 `<calcPr fullCalcOnLoad="1"/>`，Excel 打开时重算，不会把旧合计当成新结果。

可以改：单元格的值（文本、数字、日期——日期按该格原有日期格式转成序列值）。
改不了（这一版故意不做）：插入/删除行列、改格式、合并/拆分、编辑公式、多选区域拖拽。

## 和 Quire 的关系（谁管哪种文件）

装 `@precinct/quire` 之后，右侧栏的 Word / Excel 由 Quire 的编辑器接管，本插件自动让位：

| 后缀 | 谁打开 | 能力 |
|---|---|---|
| `docx` `docm` `dotx` `dotm` | Quire 编辑器 | 功能区、批注修订、页眉页脚、目录、自动保存回原文件 |
| `xlsx` `xlsm` `xltx` `xltm` | Quire 编辑器 | 公式栏与函数补全、冻结、合并、条件格式、图表、筛选、自动保存回原文件 |
| `pptx` `pptm` `potx` `potm` `ppsx` | Quire 编辑器 | 形状、版式、动画、放映 |
| `doc` `ppt` | 内置预览（LibreOffice 转 PDF） | 只读 |
| `xls` `xlsb` | 无渲染器 | `xls` 点「打开」用本机 Excel；`xlsb` 本插件给文件信息卡 |
| 影音 / `zip` / 其他二进制 | 本插件 | 播放、列目录、文件信息卡 |

让位是运行时判断的：本插件注册表格渲染器前先看预览注册表里有没有别的实现认领 `xlsm/xltx/xltm`；有就让位并上报 `spreadsheet-delegated`，对方消失后再自动收回（`spreadsheet-claimed`）。所以两个插件不会抢同一个后缀，谁先加载都一样。

Quire 的客户端后缀表默认只写了 `docx/xlsx/pptx`（它的 Host 端 `kindOf` 其实已经认 `docm/dotx/dotm/xlsm/xltx/xltm`），需要跑一次补丁脚本把表补齐：

```bash
node tools/enable-quire-xlsm.mjs            # 打补丁（自动备份原文件、校验语法）
node tools/enable-quire-xlsm.mjs --check    # 只看要不要打
```

Quire 升级会覆盖这个文件，升级后重跑一次即可。

## 安装

在 DSH 里让 AI 用插件管理器装本地目录即可（不要手改 profile 的 `package.json`）：

```
plugin_manager install_bundle  target = <本目录的绝对路径>
```

装完**刷新页面**就生效（纯客户端插件，不用重启应用）；插件行出现在「插件」列表里。已经装过再装会返回 `already-installed`，那是正常的；要重新挂载用 `plugin_manager set_bundle target=dsh-preview-plus enabled=true`。

## 怎么验证

1. 侧栏/文件面板里点一个 `.xlsm`：应出现工作表标签（如 `FPYSTDLY-JC001`）和行列网格，不再是「该格式文件暂时无法预览」。
2. 面板工具栏的「打开方式」会显示「表格」，说明选中的是本插件的渲染器（`.xlsm` 只登记了这一个渲染器，所以下拉里只有它；内置的 `.xlsx` 仍然显示内置渲染器）。
3. 改一格，底部出现「1 格已改，未保存」；点「另存副本」验证写回链路不断原文件，再点「保存」验证原文件链路（会多出 `.bak-时间戳.xlsm`）。
4. Host 侧留了三个诊断路由，用来确认客户端半真的挂上了：
   - `POST /preview-plus/alive` 心跳，`GET /preview-plus/alive` 返回 `{ alive, lastPing, pingCount }`
   - `GET /preview-plus/log` 返回客户端上报的阶段（`client-applied`、`spreadsheet-parsed`、`spreadsheet-failed`、`binary-card`、`saved`、`save-failed` …）
   - `POST /preview-plus/save` 是写回入口，`GET` 返回 405、空请求体返回 400「缺少文件路径」即说明路由活着

   前两个路由不走页面那条鉴权（页面根路径 401，路由直接 200），所以命令行 `curl http://127.0.0.1:<端口>/preview-plus/log` 就能看到客户端半跑没跑、有没有真的解析过表格、保存成没成。

## 离线自测

```
node test/ooxml.mjs                    # 内存里造一个工作簿，逐项验解析规则
node test/ooxml.mjs <某.xlsm> <dump.json>   # 拿真表跑，并导出结果供比对
node test/client.mjs                   # 真实 lib/client.js + jsdom + React，验注册、渲染、改格、保存、让位
node test/writeback.mjs                # 写回引擎：改 4 格写到副本，验条目原样、源文件不动
node test/save-route.mjs               # 保存路由：假 ctx 驱动真 handler，验保存/备份/冲突/另存/各种拒绝
node test/quire-xlsm.mjs               # 用 Quire 自己的编辑入口改一个带宏的 .xlsm 副本，验无损
python -X utf8 test/compare_openpyxl.py <某.xlsm> <dump.json>        # 解析结果与 openpyxl 逐格对比
python -X utf8 test/verify_writeback.py test/_out/expect.json        # 写回结果与 openpyxl 逐格对比
python -X utf8 test/compare_quire.py <原> <改> <表> <格>             # Quire 改动前后逐格对比（值/格式/合并）
```

`test/client.mjs` 需要 jsdom / react / react-dom，故意不随插件发布：装到插件目录外面，用 `PP_TEST_DEPS` 指向那个 `node_modules`。

## 表格长什么样

按文件里的真实版式画，不是把单元格摊平：

- 列宽取 `<cols>`，行高取 `<row ht>`（行高当下限用，内容更高时自动撑开）；
- 合并单元格取 `<mergeCells>`，用 colspan/rowspan 真合并（标题行、段落行、跨列说明都按原样横跨）；
- 字体加粗、字体颜色、单元格填充色取 `styles.xml` 的 fonts / fills / cellXfs；
- 数字格式按 numFmtId 与格式码判断：日期串（`2026-11-18`）、百分比、千分位整数；
- 对齐方式与 `alignment wrapText` 照抄；文件没勾自动换行、但文字明显放不下的，也换行显示——预览里看漏一个数字比行高二三十像素更糟；
- 工作表标签放在表格下方、可横向滚动，点标签换表；列标题（A/B/C）与行号固定在视口边缘。

和内置的 `.xlsx` 预览仍然不完全一样：那边用的是打包在核心 excel chunk 里的 FortuneSheet（画布渲染，带公式栏、冻结窗格、真正的 Excel 交互），它没对外导出，`.xlsm` 又不在它的格式判定里（`excelFormat()` 只认 xlsx/xls/csv/tsv），所以复用不了。要做到像素级一样，只能把 FortuneSheet（约 5MB）连 CSS 一起打进插件——需要就走这条路，代价是插件从 30KB 变 5MB。

## 边界（说清楚，不夸大）

- **只认登记过的后缀**。注册表按后缀匹配，没有通配符；换个没人认过的扩展名（比如 `.我的格式`）仍然走纯文本兜底，二进制就还是那句「无法预览」。
- **`.xls` / `.doc` / `.ppt` 这类老二进制格式不归本插件**：内置 Office 渲染器已认，走 Host 转 PDF。
- **影音能否播放取决于 Chromium 的解码能力**：`.mp4`（H.264/AAC）、`.webm`、`.mp3` 一般没问题；`.mkv`、`.avi`、`.wma` 常常编解码器不支持，会显示一行提示，请用工具栏的「打开」交给本机播放器。
- **表格是「按原版式读数」级，不是「Excel 交互」级**：合并、列宽、行高、填充、字体色、数字格式都有，但没有公式栏、冻结窗格、筛选、批注、图表、图片、条件格式，也不能编辑；单个工作表最多画 1200 行 × 80 列，整体最多读 150000 个非空单元格，超出会提示截断。
- **`.xlsb`（二进制工作簿）读不了**，只给文件信息卡。
- **zip64 / 加密压缩包**不解析，会退到失败提示行。
- **可改的只有「值」**：插入/删除行列、改格式、合并拆分、公式编辑都不支持；新填进原本空白的格子没有原样式（该格本来有样式就保留）。
- **写回不等于 Excel 重算**：只把 `<calcPr fullCalcOnLoad="1"/>` 写进去，真正的重算发生在你用 Excel 打开时；面板里不会替你算公式结果。
- **只认绝对路径**：标签地址里没有绝对路径时（例如相对路径打开的文件）只能看不能存，底部会写明原因。
- **zip64 / 加密包**不写回；单个文件上限 80MB。
- 所有字节都只在本机内存里解析，不上传；备份落在原文件同目录，命名 `原名.bak-时间戳.xlsm`。
