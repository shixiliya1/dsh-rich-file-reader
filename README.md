# DSH Rich File Reader

为 DeepSeek Harness（DSH）提供统一的 `read_rich_file` 工具，并在 Web 对话框中加入“导入文档”按键。

## 能做什么

- 图片：`.png`、`.jpg`、`.jpeg`、`.webp`、`.gif`。插件使用 DSH 官方附件机制把图像传给当前模型；当前模型必须声明支持图像输入。
- Word：`.doc`、`.docx`、`.docm`、`.dotx`、`.dotm`。
- Excel：`.xls`、`.xlsx`、`.xlsm`、`.xltx`、`.xltm`。
- PowerPoint：`.ppt`、`.pptx`、`.pptm`、`.potx`、`.potm`、`.ppsx`、`.ppsm`。
- PDF：`.pdf`。按页提取 PDF 的文本层，并在输出中标出页码。

在 DSH Web 的输入框工具栏中，插件还会显示 **导入文档**。点击后用浏览器原生文件选择器选取一个 Office/PDF 文件；插件只在本机内存中提取最多 24,000 个字符，并把带文件名和类型标记的内容追加到当前草稿。确认草稿后再发送即可让模型分析它。导入不会保存文件副本，也不依赖 `host.pickDirectory`，因此不会触发 Edge 中该接口的 403 问题。

现代 Office 文件在本地解包、提取文字、单元格和公式；旧版二进制 Office 文件由本地的 `office-oxide` 预编译解析库读取。PDF 由本地 PDF.js 读取。整个过程不会上传到第三方服务，也不需要 Python、Microsoft Office 或 API Key。图片沿用 DSH 的附件存储与模型路由，因此同样不会由本插件上传到额外服务。

扫描型 PDF 没有可提取文本层时会显示“没有可读文本”；这不是 OCR，也不会把图片伪装成已经读出的文字。加密、损坏或伪装扩展名的旧版 Office/PDF 文件会返回明确错误。

## 兼容性

- DSH `0.1.0-rc.6`
- Node.js `^22.19.0 || >=24.0.0`

DSH 仍处于开发者预览期，升级后请先在一张图片和三个 Office 样例上复测。

## 安装

Release 包已预先编译：

```powershell
npx @deepseek-ai/dsh@0.1.0-rc.6 plugin --profile web add https://github.com/shixiliya1/dsh-rich-file-reader/releases/download/v0.2.1/dsh-rich-file-reader-0.2.1.tgz
```

源码安装也可以固定到标签：

```powershell
npx @deepseek-ai/dsh@0.1.0-rc.6 plugin --profile web add github:shixiliya1/dsh-rich-file-reader#v0.2.1
```

首次安装含旧版 Office 支持的版本时，pnpm 还会阻止两个原生运行时依赖。按失败输出定位到的 DSH profile，在其 `pnpm-workspace.yaml` 中仅放行以下精确包键，然后重跑同一条安装命令：

```yaml
allowBuilds:
  koffi: true
  office-oxide: true
```

在常见 Windows、macOS 和 Linux 目标上，这两个运行时使用随依赖发布的预编译库；它们不是本插件的 `prepare` 构建。源码安装还会运行本包的 `prepare` 构建；如 pnpm 提示其他精确包键，按它的输出处理即可。

把 `web` 改为 `headless` 可安装到一次性智能体 profile。升级时重新执行 `plugin add` 并换成新版 Release URL；卸载：

```powershell
npx @deepseek-ai/dsh@0.1.0-rc.6 plugin --profile web remove dsh-rich-file-reader
```

安装后重启 DSH。插件的 `cordis.patch.yml` 会自动注册工具，不需要复制预设。

## 使用

在 DSH 中直接说，例如：

```text
读取 E:\资料\季度汇报.ppt，概括每一页的结论。
```

或者明确调用：

```text
调用 read_rich_file，file_path 为 E:\资料\预算.xls；先读取前 12000 个字符。
```

长文档可使用 `offset` 和 `limit` 分页。单次输入文件最大 20 MiB；插件只解压与文字提取有关的 XML，并把解压后的 XML 总量限制为 32 MiB。PDF 的文本输出按页分段。

### Web 对话框导入

1. 重启后打开 `http://127.0.0.1:3080`，输入框左侧会出现 **导入文档**。
2. 选择 `.doc/.docx`、`.xls/.xlsx`、`.ppt/.pptx` 或 `.pdf`；其他兼容的 Office 扩展名也可选择。
3. 等待“已导入”提示，检查已写入草稿的内容，再按发送。

导入的文件内容属于用户提供的待分析资料；插件会在草稿中明确标记这一点，但敏感文档仍请只在你信任的本机 DSH 实例中使用。扫描版 PDF 不带 OCR，可能导入为空文本。

图片调用会拒绝文本模型，并提示切换到图像输入模型。它不会退回成不可靠的 OCR 文本；这样不会让模型误以为已经看到了图像。

## 开发与验证

```powershell
pnpm install --frozen-lockfile
pnpm run typecheck
pnpm test
pnpm pack
```

`test/office.test.mjs` 会生成内存中的 DOCX、XLSX、PPTX 和文本 PDF 最小样例，验证 Word 段落/表格、Excel 共享字符串与公式、PowerPoint 页码排序、PDF 按页文本提取和 Web 导入器的无落盘提取。实际 DSH 图像附件链路和浏览器按键需要在已配置的 DSH Web profile 中端到端验证。

## 发布

```powershell
pnpm pack
git tag -a v0.2.1 -m "v0.2.1"
git push origin v0.2.1
gh release create v0.2.1 .\dsh-rich-file-reader-0.2.1.tgz --verify-tag --title "dsh-rich-file-reader v0.2.1" --generate-notes
```

## 许可证

[MIT](./LICENSE)
