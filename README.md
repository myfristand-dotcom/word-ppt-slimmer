# Word / PPT 瘦身工具 v1.0

作者：libin · 版本：1.0

本地批量减小 Word / PPT 文件体积：无损清理 + 可选图片压缩，不修改原文件。

## 下载

| 平台 | 文件 | 下载 |
|---|---|---|
| Windows 10/11 x64 | WordPPT-Slimmer-v1.0-Windows-x64.exe（52.8 MB） | [下载](https://github.com/myfristand-dotcom/word-ppt-slimmer/releases/download/v1.0.0/WordPPT-Slimmer-v1.0-Windows-x64.exe) |
| macOS Apple Silicon（M 系列） | WordPPT._v1.0.dmg（52.6 MB） | [下载](https://github.com/myfristand-dotcom/word-ppt-slimmer/releases/download/v1.0.0/WordPPT._v1.0.dmg) |
| macOS Apple Silicon（M 系列） | WordPPT._v1.0_macOS_arm64.zip（45.7 MB） | [下载](https://github.com/myfristand-dotcom/word-ppt-slimmer/releases/download/v1.0.0/WordPPT._v1.0_macOS_arm64.zip) |

全部版本见 [Releases](https://github.com/myfristand-dotcom/word-ppt-slimmer/releases)。

## 功能

- 支持 `.docx` / `.docm` / `.pptx` / `.pptm`
- 拖拽或选择文件、文件夹，批量处理
- 无损清理：缩略图、未使用媒体、Word 修订会话 ID 等隐藏冗余
- 可选图片压缩：高质量 / 均衡（默认）/ 小体积
- 输出为 `原文件名_瘦身.xxx`，绝不覆盖原文件
- 完全本地运行，文件不上传

## macOS 首次打开

应用未签名，若提示“无法验证开发者”，右键点击 App 选择“打开”，或执行：

```bash
xattr -dr com.apple.quarantine WordPPT瘦身工具_v1.0.app
```

## 构建

- Windows：`powershell -ExecutionPolicy Bypass -File build_exe.ps1`
- macOS：`bash build_mac.sh`
- 云端：推送 `v*` 标签自动构建并在 Releases 发布 macOS arm64 版本
