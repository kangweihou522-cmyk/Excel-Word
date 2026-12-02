# 文档工作台

本机运行的 Office 文档转换与排版软件。优先支持 Excel 表格转为可编辑的 Word 表格，同时提供基础内容编辑、跨格式导出、个人排版记忆和 ChatGPT 对话。

## Windows 使用

进入 [GitHub Actions](https://github.com/kangweihou522-cmyk/Excel-Word/actions/workflows/windows.yml)，登录 GitHub 后打开最近一次成功的构建，下载 **Excel-Word-Workbench-Windows-x64**。解压整个压缩包，双击 **Excel-Word-Workbench.exe**。构建产物保留 30 天。

1. 点击 **导入文件**，拖放文件，或把 Excel 里复制的区域粘贴进来。
2. 选择工作表或章节。在预览中编辑单元格和段落，增添行列、段落或表格。
3. 选择 **Word · DOCX** 等输出格式，设置字体、字号、表头、三线表、对齐、行距和页面方向。
4. 选择全部章节或当前章节并导出。若希望下次自动应用这套排版，保留 **记住本次排版设置** 的勾选。

在「输入文件」旁点击 **移除** 可清空当前工作区，磁盘里的原文件仍可重新导入。也可在预览中单独删除图片、识别后的段落或表格。误删后可在提示中点击 **撤销**。

## 支持的格式

| 格式 | 导入 | 导出 |
| --- | --- | --- |
| Excel · XLSX | 工作表、数值、公式及已缓存结果、支持的嵌入图片 | 可编辑工作簿、公式、数字格式、图片 |
| Word · DOCX | 正文段落、表格和支持的正文图片 | 可编辑段落和表格，可设置横向页面和跨页重复表头 |
| PowerPoint · PPTX | 幻灯片文本、表格和支持的图片 | 可编辑文本及表格，宽表和长表会拆页 |
| CSV · TSV · TXT | 分隔表格或纯文本，支持 UTF-8、带 BOM 的 UTF-16 和 GB18030 | CSV 单表、UTF-8 纯文本 |
| PNG · JPG · WebP · GIF · BMP | 图片；动图以静态画面处理 | 将当前章节导出为 PNG |

文件会根据可读取的内容重新排版。复杂合并单元格、图表、宏、页眉页脚、幻灯片母版等高级结构暂未还原。输入旧版 `.doc`、`.xls`、`.ppt` 时，可在 Office 里另存为现代格式。PDF 暂未接入。导入上限为 25 MB，单表最多 5,000 行、100 列，每份文档最多 120,000 个单元格。公式由 Excel 重算。跨格式导出使用导入时的缓存结果，缺少缓存或表格编辑后会显示公式文本。Office 渲染所选字体取决于打开文件的电脑。

图片文字识别使用本机 [Tesseract](https://tesseract-ocr.github.io/tessdoc/Installation.html)。安装后将 `tesseract` 加入 PATH 并重启软件。简体中文需要 `chi_sim` 语言包，英文需要 `eng`。

## ChatGPT 与个人偏好

- 打开右栏，点击 **连接 ChatGPT**，在系统浏览器完成授权并选择账户可用模型。采用 OpenAI 官方 **使用 ChatGPT 登录**。符合资格的账号和工作区可使用套餐额度，无需 API Key。授权体验和可用模型以账号为准。[官方说明](https://developers.openai.com/siwc/token-sharing-open-source)
- 可直接提问，例如「把表格改为三线表」或「把字号改为 12，正文用宋体」。核对后可在工作台应用排版建议。要让助手分析表格或润色段落，选中段落或勾选 **附上当前文档摘录与选中文本**。图片可先在本机识别文字，再把结果附进对话。
- 软件按输入和输出格式保存用户确认过的排版。例如 Excel 转 Word 可以保存三线表，Excel 转 Excel 可以保存独立的样式。还可在 **排版记忆** 维护长期规则，或确认保存对话里提出的偏好。下次加载同类文档时，自动使用对应排版。这个过程保存规则和最近确认的设置，模型权重不会因使用软件而改变。
- 普通转换、编辑和图片识别在本机处理。只有主动发送 ChatGPT 消息时才联网提交相应对话、当前排版和启用的长期偏好。勾选附上文档时会发送限长文本摘录，图片原件不会发送。会话历史在本次打开软件期间保存在内存。排版规则和授权凭据保存在应用数据目录，凭据使用系统安全存储。

## 开发

需要 Node.js 22.12 或更新版本。

```sh
npm ci
npm test
npm start
npm run package:win
```

Windows 便携版生成于 `dist/Excel-Word-Workbench-win32-x64/`。项目采用 AGPL-3.0。ChatGPT 授权的桌面集成沿用 [EndNote ChatGPT](https://github.com/kangweihou522-cmyk/Endnote-Chat-GPT)，其独立 OAuth 模块保留原 MIT 许可和署名。
