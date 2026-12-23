# Office 预览器（Office Viewer）

在 VS Code 中直接打开 Word 和 Excel 文件，不需要安装 Office，也不需要离开编辑器。基于自定义编辑器（Custom Editor）实现，**双击文件即可预览**；还可以在 Git 中并排比较两个版本，或一次打开同一文件的多个版本进行对照，并标出 Word / Excel 的内容变化。

界面预览截图位于 `media/` 目录：`screenshot-word.png`（Word 文档）、`screenshot-excel.png`（Excel 工作簿）、`screenshot-excel-diff.png`（Excel 差异与行号/列标标记）、`screenshot-git-diff.png`（Git 版本对比）与 `screenshot-versions.png`（多版本对比）。

## 功能特性

### Word

- 打开 `.docx`：标题、正文、列表、表格、图片、超链接、加粗 / 斜体 / 下划线 / 删除线等语义化排版。
- 打开旧版 `.doc`：提取纯文本并以纸张样式展示，同时在顶部给出提示。
- 纸张式排版，支持缩放（40%–250%）和「适合宽度」。
- 自动生成文档目录，可快速跳转到各级标题。
- 点击外部超链接时调用系统浏览器打开。

### Excel

- 打开 `.xlsx`、`.xlsm`、`.xlsb`、`.xls` 工作簿。
- 底部工作表标签切换，默认跳过隐藏的工作表。
- 虚拟滚动：只渲染可见行，已用 5000+ 行工作表验证。
- 还原合并单元格、列宽、数字/日期格式、布尔值、错误值（如 `#DIV/0!`）。
- 单击单元格可在公式栏查看原始值或公式（公式不重新计算，显示文件中的缓存结果），并可一键复制单元格内容。
- 自动识别超链接；数据区域从任意单元格开始时，列标与行号仍与 Excel 一致。
- 列数超过 200 列时显示提示，仅预览前 200 列；非空单元格超过 200,000 个的工作表会提示改用默认应用打开。

### 加密文件（密码保护）

- **可以打开加密的 Excel（以及 Word）文件。** 打开受密码保护的文件时会弹出密码输入框：

  - 输入正确密码后，在内存中解密并正常预览。
  - 密码错误可以重试，最多 3 次；取消输入会显示明确提示。
- 密码只在当前操作的本地内存中使用，不会被保存、写入磁盘或发送到网络；重新加载 VS Code 窗口后会再次询问。多版本对比中，同一组版本共享本次输入，关闭该组全部版本后清除。

### Git 差异对比

- **源代码管理**：对已修改的 Word / Excel 文件使用「打开更改 / Open Changes」等操作时，VS Code 会自动把本扩展的预览并排打开。本扩展会识别原始版本与修改后版本，并标记发生变化的内容：
  - Word：按段落、标题、表格、列表等顶层文档块标记新增 / 删除 / 修改；预览工具栏显示「原始版本 / 修改后」和差异处数。
  - Excel：按单元格标记修改 / 新增 / 删除；包含差异的行号和列标也会同步着色；有变化的工作表标签显示圆点；预览工具栏同样显示版本和差异数量。
- **选择以进行比较 / Select for Compare** 与 **与已选内容进行比较 / Compare with Selected** 使用相同的并排对比与标记。
- **与 Git HEAD 比较**：命令面板中的 `Office 预览器: 与 Git HEAD 比较` 会比较当前文件与 Git HEAD。普通 Git 跟踪文件会以渲染后的左右并排视图打开；加密文件、Git 中尚不存在的新文件等会回退为纯文本语义差异（按行展示），其中加密文件只询问一次密码。命令同样出现在资源管理器右键菜单中。
- **同步滚动**：对比时滚动（移动）任意一侧，另一侧会跟着移动。Word 按文档滚动比例同步；Excel 按当前工作表的滚动位置同步，在一侧切换工作表时，另一侧也会切换到同名工作表（如果存在）。
- Git 原始版本按原始二进制内容读取，避免 Git 的文本转换（如 `diff=astextplain`）破坏 Word / Excel 文件；本机已缓存的 Git LFS 对象也可以读取（不会联网下载）。
- 并排渲染依赖较新版本 VS Code 的自定义编辑器差异视图。若你的 VS Code 仍把某次更改打开为文本差异，可以使用「与 Git HEAD 比较」命令。

### 多版本对比

- 在 Office 文件上执行 **Office 预览器: 多版本对比...**（资源管理器右键菜单、编辑器标签页右键菜单、源代码管理文件右键菜单、编辑器标题栏和命令面板均有入口）。
- 版本选择列表包含：
  - 本地状态：当前工作区文件，以及暂存区中的版本（如存在）。
  - 提交历史：最近 40 个修改过该文件当前路径的提交，包含所有分支可达的提交；列表中可输入作者、日期或提交说明筛选。
  - 有未提交修改时默认预选当前工作区版本和最近一次提交；工作区干净时默认预选最近两个提交，避免默认比较两份相同内容。
- 勾选 2–5 个版本并确认后，各版本会在并排的编辑组中打开。标签页和 VS Code 窗口标题会带出版本标识：提交版本使用「短哈希 · 提交说明」（例如 `报告 (a1b2c3d · 第三次提交).xlsx`），工作区和暂存区使用「工作区」「暂存区」。每个预览的工具栏也会显示对应的版本徽标和详情提示。
- 最早的选中版本作为基准版本；其余版本会自动标记相对基准的内容差异（包括输入密码并解密后的加密版本；Excel 中有差异的行号、列标也会同步着色），工具栏显示「相对基准 · 差异 N 处」。基准版本本身不显示差异徽标。
- 差异计算完成后，对比窗格会自动滚动到第一处差异（Word 为第一个差异块，Excel 为当前工作表中的第一处差异单元格）；如果 Excel 的差异只在其它工作表，需要通过带圆点的工作表标签查看。
- 每个版本会按选择顺序获得独立强调色：基准版本为灰色，后续依次为蓝、紫、洋红、青绿。强调色用于版本徽标、差异徽标、Word 差异块外框、Excel 差异单元格和行号 / 列标上的色条，以及带差异的工作表圆点。
- 新增、删除、修改的绿 / 红 / 黄底色保持不变，因此可以同时看出差异类型和所属版本；版本强调色在重新加载窗口后保持稳定。
- 同一组内的加密版本只需输入一次密码：其余版本会复用这次输入。如果不同版本使用不同密码，仍会为不匹配的版本再次询问。密码只在当前版本组的内存中保留，关闭该组全部版本后清除。
- 同一组版本之间仍支持同步滚动；在 Excel 中切换工作表时，同组的其它版本也会切换；重新加载窗口后，版本标签、基准标记和差异会恢复。

### 通用

- 只读预览，不会修改原始文件，也不会执行宏。
- 自动适配 VS Code 深色 / 浅色主题；Excel 区域采用接近电子表格的浅色底。
- 工具栏支持「重新加载」与「用默认应用打开」；右键菜单和命令面板也提供入口。
- Git 版本侧（例如 HEAD）不提供「用默认应用打开」，因为它不是磁盘上的文件。
- 界面语言跟随 VS Code 显示语言：中文 / English。
- 所有解析都在本地完成，不产生任何网络请求。

## 支持格式

| 格式 | 预览内容 | 密码保护 |
| --- | --- | --- |
| `.docx` | 富文本语义渲染 | ✅ 通过 `officecrypto-tool` 解密 |
| `.doc` | 纯文本（带提示） | ✅ 常见加密方式（取决于底层库） |
| `.xlsx` | 工作表网格、合并单元格、公式栏等 | ✅ 通过 `officecrypto-tool` 解密 |
| `.xlsm` | 同 `.xlsx`（不执行宏） | ✅ 通过 `officecrypto-tool` 解密 |
| `.xlsb` | 同 `.xlsx` | ✅ 通过 `officecrypto-tool` 解密 |
| `.xls` | 网格、数值、日期等 | ✅ 常见加密方式（取决于底层库） |

加密支持来自 [officecrypto-tool](https://github.com/zurmokeeper/officecrypto-tool)，覆盖 ECMA-376 Agile / Standard、旧版 Office 二进制 RC4 / XOR 等常见方式。由 IRM、企业信息保护或不受支持的扩展加密方式保护的文件，会提示无法解密，可改用默认应用打开。

## 安装

### 安装 VSIX 包（推荐）

在扩展发布包所在目录执行：

```powershell
code --install-extension .\office-viewer-0.3.7.vsix
```

也可以在 VS Code 中打开「扩展」视图，点击右上角 `...` → **Install from VSIX...**，选择 `office-viewer-0.3.7.vsix`，然后重新加载窗口。

### 从源码运行

```powershell
npm install
npm run build
```

用 VS Code 打开项目目录，按 `F5` 启动扩展开发宿主即可调试；也可以执行 `npm run package` 重新生成本地 VSIX。

## 使用方法

1. 在资源管理器中双击受支持的 Word / Excel 文件，默认会用本扩展打开。
2. 如果文件此前被指定给其他编辑器，可右键选择 **打开预览 / Open Preview**，或使用 **打开方式...（Open With...）** → **Office 预览 / Office Preview**。
3. 命令面板中提供：
   - `Office 预览器: 打开预览` / `Office Viewer: Open Preview`
   - `Office 预览器: 用默认应用打开` / `Office Viewer: Open with Default App`
   - `Office 预览器: 与 Git HEAD 比较` / `Office Viewer: Compare with Git HEAD`
   - `Office 预览器: 多版本对比...` / `Office Viewer: Compare Multiple Versions...`

### 查看 Git 差异

1. 打开 VS Code 的源代码管理视图，对已修改的受支持文件选择 **打开更改 / Open Changes** 等操作；也可以在资源管理器中先后对两个文件使用 **选择以进行比较 / Select for Compare** 与 **与已选内容进行比较 / Compare with Selected**。本扩展会为两侧打开预览并标记差异。
2. 打开某个 Office 文件后，也可以执行 **Office 预览器: 与 Git HEAD 比较**。对于普通的 Git 跟踪文件，会打开左右并排的渲染对比；对于加密文件或 HEAD 中尚不存在的文件，会打开纯文本语义差异。
3. 对比视图两侧的工具栏会显示「原始版本 / 修改后」徽标、差异总数，以及（Excel）带差异的工作表标签圆点；Excel 中包含差异的行号和列标也会着色。
4. 滚动任意一侧的文档内容，另一侧会同步滚动；在 Excel 中切换工作表时，对侧会跟随到同名工作表。

### 同时比较多个版本

1. 在资源管理器中右键受支持的 Office 文件；也可以右键已打开的预览编辑器标签页，或在源代码管理视图中右键该文件，然后选择 **多版本对比... / Compare Multiple Versions...**（命令面板同样可用）。
2. 在列表中勾选要比较的版本（2–5 个），按回车确认。有未提交修改时默认勾选当前工作区与最近提交；工作区干净时默认勾选最近两个提交。
3. 每个版本会在单独的编辑组中打开；所选版本中最早的一个作为「基准」，其它版本显示相对基准的差异标记。差异就绪后会自动定位到第一处差异，标签页和预览工具栏会标明版本号。

### 界面提示

- Word 工具栏：文档目录、缩小、缩放比例、放大、适合宽度、重新加载、用默认应用打开。
- Excel 工具栏：重新加载、用默认应用打开；网格上方是名称框与公式栏；底部是工作表标签与当前显示区域（如 `A1:G25`）。
- 加密文件：按提示输入密码；错误时可直接重试，取消则显示错误页面，点击「重试」会再次询问密码。
- 若希望通过 Word / Excel 编辑或打印，点击工具栏上的「用默认应用打开」。
- Git 对比：两侧预览顶部的徽标会标明「原始版本 / 修改后」和差异处数；Word 中变化块会以红 / 黄 / 绿底色标出，Excel 中变化单元格以及包含差异的行号 / 列标也会着色，带差异的工作表标签带圆点。对比时两侧会同步滚动，Excel 切换工作表也会同步。
- 多版本对比：每个版本的预览顶部会显示带独立强调色的版本徽标（例如 `工作区`、`a1b2c3d`），基准版本带有「基准」前缀；其余版本除版本徽标外还会显示同色的「相对基准 · 差异 N 处」差异徽标。Word 差异块会加上版本强调色外框，Excel 差异单元格和行号 / 列标会加上版本强调色条，带差异的工作表圆点也使用版本色。

## 已知限制

- 只读预览，不支持在 VS Code 中编辑或保存回原格式。
- Word 侧采用「语义化 HTML 重排」而非分页引擎：复杂分栏、精确分页、页眉页脚、批注、修订记录、文本框等只能简化显示；旧版 `.doc` 仅提供纯文本。
- Excel 侧不还原字体颜色、填充、边框、单元格样式、图表、条件格式、图片、数据透视表、冻结窗格以及隐藏的行列；行高使用统一值，不做自适应。
- 公式不会重新计算，只展示文件里保存的缓存结果。某些工具保存的表格没有写入缓存值，此时公式单元格会显示为空，直到用 Excel 重新保存。
- 虚拟滚动上限：最多预览 200 列；单个工作表超过 200,000 个非空单元格时不会加载网格。超大合并区域（跨 400 行以上）会降级显示以保证滚动性能。
- 文件被外部修改后不会自动刷新，请点击工具栏的「重新加载」。
- 未提供全文搜索功能。
- 密码仅用于当前内存中的解密流程；预览不会保存密码，重新加载窗口后需要再次输入。多版本对比中同一组版本共享本次输入，关闭全部版本后清除；不受支持的加密方式无法打开。
- Git 对比的差异标记只针对内容，边界如下：
  - Word 按顶层块（段落、标题、表格、列表）标记，不细分到单词，也不比较纯格式变化；表格内任意单元格变化会把整张表标为有变化。
  - Excel 比较单元格的值、公式、超链接、类型以及工作表隐藏状态，不比较字体、颜色、边框、条件格式等样式；隐藏工作表的差异会计入总数但不会显示标签；超过预览限制的工作表不参与比较。行号 / 列标标记由该行 / 列中的差异单元格推导，不单独比较行高、列宽、隐藏行列，也不做新增 / 删除整行整列的结构对齐。
  - 比较视图打开后会自动定位到第一处差异，但暂不支持逐处跳转或内联（Inline）视图；如果在比较中点击「重新加载」，差异标记不会自动重新计算。
  - 滚动同步采用位置同步（Word 按比例、Excel 按像素），两侧内容长度或插入位置差异较大时，同一屏内容不保证逐块对齐；Excel 两侧表格宽度不同或插入行列后，列对齐也可能有偏差。
  - 受密码保护的文件或 Git 中尚不存在的新文件，在源代码管理的并排对比中可能无法获得理想的标记与解密体验，建议使用「与 Git HEAD 比较」命令；该命令会回退为纯文本语义差异。
  - 并排渲染依赖较新的 VS Code；旧版 VS Code 可能仍将 Office 差异显示为文本差异。Git LFS 文件只在 LFS 对象已缓存于本机时可用。
  - 多版本对比一次最多打开 5 个版本，历史列表最多显示 40 个提交；它只列出 Git 中的提交历史以及当前工作区 / 暂存区，不跟随文件重命名前的旧路径，也不包含非 Git 的本地副本文件。
  - 多版本对比固定以选中的最早版本作为基准；基准版本本身不显示差异标记，差异只标在其它版本上。受密码保护的版本在解密成功后也会生成差异标记。
  - 多版本对比的强调色按所选版本顺序分配；更改选中的版本组合后，各版本的颜色可能随之变化。
  - 打开多个版本会同时加载多份文件，文件较大或版本较多时首次加载会更慢、占用更多内存；超过内部比较大小上限的版本不会生成差异标记。

## 安全说明

- Word 的 HTML 在写入界面前经过 `DOMPurify` 清洗，并使用带 nonce 的严格内容安全策略（CSP）。
- Excel 单元格内容按文本转义后再渲染，不执行单元格中的公式或宏；`.xlsm` 中的 VBA 宏不会运行。
- 外部链接只允许 `http`、`https`、`mailto` 协议，由扩展宿主校验后交给系统打开。
- 加密文件在本地内存中解密，扩展不收集、不上传任何文档内容或密码。
- 扩展声明的能力允许在受限工作区（Untrusted Workspace）中使用。

## 开发

```powershell
npm install
npm run typecheck   # TypeScript 类型检查
npm run build       # 打包扩展宿主与 Webview 到 dist/
npm run watch       # 监听模式
npm run package     # 生成 office-viewer-0.3.7.vsix
```

目录结构：

```text
src/
  extension.ts              扩展激活、命令注册
  officeEditorProvider.ts   Custom Editor Provider 与 Webview 消息协议
  diff/                     Word 块级 / Excel 单元格级差异计算
  git/                      Git 读取、语义差异与并排对比配对
  versions/                 多版本选择、虚拟文件与 N 路同步
  parsers/                  Word / Excel / 加密文件解析
  shared/                   消息类型与中英文文案
webview/
  main.ts                   Webview 入口
  wordView.ts               Word 视图（目录、缩放）
  excelView.ts              Excel 视图（虚拟滚动、公式栏）
  style.css                 Webview 样式
  ...
test/
  parser-check.ts           解析层校验
  host-check.cjs            扩展宿主（打包产物）校验
  ui-check.cjs              真实浏览器中的 Webview 校验与截图
  fixtures/                 示例文档生成脚本与测试固件
sample/                     可直接打开的示例 Word / Excel 文件
```

测试命令（需要先 `npm install`、`npm run build`，并生成示例文件）：

```powershell
python test/fixtures/make_docx.py
node test/fixtures/make_samples.mjs --large
node test/fixtures/make_encrypted.cjs
npx esbuild test/parser-check.ts --bundle --platform=node --format=cjs --outfile=test/parser-check.cjs
node test/parser-check.cjs
node test/host-check.cjs
npx esbuild test/ui-data.ts --bundle --platform=node --format=cjs --outfile=test/.generated/ui-data.cjs
node test/ui-check.cjs
```

`ui-check.cjs` 会调用本机 Edge 无头模式进行真实渲染测试，可用环境变量 `UI_TEST_BROWSER` 指定其他 Chromium 浏览器可执行文件。测试用加密副本的密码为 `office-demo`；对应的生成脚本会在 `test/fixtures/` 下创建它们。

## 第三方组件

- [mammoth](https://github.com/mwilliamson/mammoth.js) — `.docx` 转 HTML
- [SheetJS xlsx](https://sheetjs.com/) — Excel 解析
- [word-extractor](https://github.com/morungos/node-word-extractor) — `.doc` 文本提取
- [officecrypto-tool](https://github.com/zurmokeeper/officecrypto-tool) — Office 加解密
- [DOMPurify](https://github.com/cure53/DOMPurify) — HTML 清洗
- [jsdiff](https://github.com/kpdecker/jsdiff) — Word 块级 / Excel 单元格级差异计算
- [node-html-parser](https://github.com/taoqf/node-html-parser) — Word HTML 块结构提取

## 许可

MIT，详见项目根目录的 `LICENSE` 文件。
