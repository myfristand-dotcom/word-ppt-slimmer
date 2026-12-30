# Word / PPT / PDF 瘦身工具 v1.1

作者：libin · 版本：1.1

本地批量减小 Word / PPT / PDF 文件体积：无损清理 + 可选图片压缩，不修改原文件。

> **声明**：本工具由 AI 辅助制作，仅供个人学习与研究使用。使用前请先阅读文末[声明与免责](#声明与免责)。

## 下载

| 平台 | 文件 | 下载 |
|---|---|---|
| Windows 10/11 x64 | WordPPTPDF-Slimmer-v1.1-Windows-x64.exe | [下载](https://github.com/myfristand-dotcom/word-ppt-slimmer/releases/download/v1.1.0/WordPPTPDF-Slimmer-v1.1-Windows-x64.exe) |
| macOS Apple Silicon（M 系列） | WordPPTPDF-Slimmer-v1.1-macOS-arm64.dmg | [下载](https://github.com/myfristand-dotcom/word-ppt-slimmer/releases/download/v1.1.0/WordPPTPDF-Slimmer-v1.1-macOS-arm64.dmg) |
| macOS Apple Silicon（M 系列） | WordPPTPDF-Slimmer-v1.1-macOS-arm64.zip | [下载](https://github.com/myfristand-dotcom/word-ppt-slimmer/releases/download/v1.1.0/WordPPTPDF-Slimmer-v1.1-macOS-arm64.zip) |

旧版本（仅 Word / PPT）见 [v1.0.0](https://github.com/myfristand-dotcom/word-ppt-slimmer/releases/tag/v1.0.0)；全部版本见 [Releases](https://github.com/myfristand-dotcom/word-ppt-slimmer/releases)。

## 功能

- 支持 `.docx` / `.docm` / `.pptx` / `.pptm` / `.pdf`
- 拖拽或选择文件、文件夹，批量处理（混选多种格式）
- Word / PPT 无损清理：缩略图、未使用媒体、Word 修订会话 ID 等隐藏冗余
- PDF 结构优化：移除未引用对象、对象流重排、流压缩（qpdf）
- 可选图片压缩：高质量 / 均衡（默认）/ 小体积
- 输出为 `原文件名_瘦身.xxx`，绝不覆盖原文件
- 完全本地运行，文件不上传

## 各格式处理说明

| 格式 | 无损清理 | 图片压缩 | 自动跳过 |
|---|---|---|---|
| `.docx` / `.docm` | 缩略图、未使用媒体、rsid、proofState | JPEG / PNG 重采样 | 含数字签名、损坏文件 |
| `.pptx` / `.pptm` | 缩略图、未使用媒体 | JPEG / PNG 重采样 | 含数字签名、损坏文件 |
| `.pdf` | 未引用对象、对象流、流压缩 | JPEG 重采样（RGB / 灰度） | 加密、含签名、损坏文件 |

> PDF 图片仅处理无蒙版、8 位、DeviceRGB / DeviceGray 的 JPEG；体积下降不足 8% 时不替换，以保证画质无损优先。加密 PDF 请先解除密码保护。

## macOS 首次打开

应用未签名，若提示“无法验证开发者”，右键点击 App 选择“打开”，或执行：

```bash
xattr -dr com.apple.quarantine WordPPTPDF瘦身工具_v1.1.app
```

## 构建

- Windows：`powershell -ExecutionPolicy Bypass -File build_exe.ps1`
- macOS：`bash build_mac.sh`
- 云端：推送 `v*` 标签自动构建并发布 Windows x64 / macOS arm64 版本

## 声明与免责

1. **性质与用途**：本工具由 AI 辅助生成，仅供个人学习、研究与技术交流使用，不构成任何形式的专业意见、商业承诺或服务保证。请勿将其用于商业分发、生产环境或任何违法、违规用途。
2. **合法合规**：使用者应确保对所处理文档拥有合法权利，并遵守所在地法律法规、行业规范及所在单位保密制度；不得用于侵犯他人知识产权、商业秘密、个人隐私，或制作、传播违法内容。
3. **无关联声明**：作者与 Microsoft Corporation、Adobe Inc. 等任何软件厂商均无隶属、合作或背书关系。Word、PowerPoint、PDF 等名称及商标归其各自权利人所有，本工具仅作兼容性描述。
4. **无担保**：本工具按“现状”提供，不对准确性、完整性、稳定性、适销性、特定用途适用性或不侵权作出任何明示或默示担保。AI 生成内容可能存在错误或遗漏，请在使用前自行审查。
5. **数据风险**：文档处理（含图片重编码、PDF 结构重写）存在损坏、丢失、排版变化或兼容性异常的风险。请务必先备份原始文件，并在副本上操作。因使用或无法使用本工具造成的任何直接或间接损失，作者不承担责任。
6. **隐私与保密**：程序在本地运行，不会主动上传文件；但使用者需自行确保文档的获取、存储、传输与处理合法合规，并自行承担保密义务。请勿用于处理涉密或敏感文档。
7. **第三方组件**：本工具依赖 PySide6、Pillow、lxml、pikepdf（qpdf）、PyInstaller 等开源组件，其版权与许可归各自权利人所有；分发、修改或二次开发时请遵守对应开源许可证的要求。
8. **安全提示**：程序未进行代码签名，Windows/macOS 可能显示安全警告。是否继续运行由使用者自行判断并承担相应风险。
9. **责任限制**：在适用法律允许的最大范围内，作者不对因使用本工具产生的任何索赔、损害、数据丢失、利润损失或第三方责任负责。
10. **使用即同意**：下载、安装或使用本工具，即视为已阅读、理解并同意上述声明。如不同意任何内容，请立即停止使用并删除本工具。

> 本声明不构成法律意见；如涉及商业使用或合规要求，请咨询专业法律人士。
