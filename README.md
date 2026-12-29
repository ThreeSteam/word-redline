# Word Redline

**Windows / macOS 双平台 Word 文档比对工具。** 拖入新旧文件，核对配对后点击开始，调用 Microsoft Word 原生比较功能，自动保存带修订标记的 Redline 文档。

## 下载

**[前往 Releases 下载两个平台版本](https://github.com/ThreeSteam/word-redline/releases)**

| 平台 | 下载文件 | 运行要求 | 验证状态 |
| --- | --- | --- | --- |
| Windows | [下载 2.5 绿色版](https://github.com/ThreeSteam/word-redline/releases/download/v2.5.0/Word-Redline-2.5-Windows-Portable.zip) | Windows 10/11 + Word 桌面版 | 已验证实际 Word 一对多比对 |
| macOS | [下载 2.5 Universal 预览版](https://github.com/ThreeSteam/word-redline/releases/download/macos-v2.5.0/Word-Redline-2.5-macOS-Universal.zip) | macOS 13+ + Word for Mac | **未经实际测试** |

> **macOS 2.5 未经实际测试。** 自动构建和窗口启动检查无法验证 Word for Mac 的比对、修订标记和文件保存。请先用文档副本试用并核对结果。

绿色版无需安装本工具；完整解压后运行 EXE 或 App。Mac 包支持 Apple Silicon 和 Intel。**两版都不包含 Office，必须安装 Microsoft Word。**

## 使用方法

1. 左侧拖入一组旧版，右侧拖入一组新版。
2. 检查配对预览，可手动选择对应旧版，不需要的行取消勾选。
3. 点击 **开始比对**。仅拖入文件不会自动执行。
4. 结果默认保存在各新版目录，重名自动编号。支持一份旧版对应多份新版，有修订时生成 Redline，无差别时生成 TXT 记录。详见 [Windows 2.5 更新说明](docs/release-2.5.md)。

输入支持 `.docx`、`.doc`、`.docm`。有修订时输出 `.docx`。

## 2.5 更新

比对前可切换模式，默认使用稳定模式。两端统一了完成提示和错误弹窗的样式。

| 平台 | 稳定 | 高效 | 极速 |
| --- | --- | --- | --- |
| Windows 独立 Word 比较实例上限 | 1 | 3 | 7 |
| macOS 文件准备、校验和保存的并发组数上限 | 1 | 3 | 7 |

Windows 并发失败的组会自动串行重试一次。多个 Word 实例会增加内存和启动开销，建议先试高效模式。Mac 通过同一 Word 会话逐组执行比较，避免不同组的结果混淆。详见 [macOS 预览版说明](docs/release-macos-2.5.md)。

配对建议依据文件名中的文档类型、项目名、短编号和部分相同文字生成。配对时不读取正文，请核对项目名称，候选接近时手动选择。

## 说明文档

- [Windows 使用说明](docs/windows.md)
- [macOS 使用说明、授权与验证范围](docs/macos.md)
- [2.0 双平台发布说明](docs/release-2.0.md)

## 仓库结构

```text
windows/
  src/FluentApp.cs     Windows WPF 界面与批量调度
  portable/           可直接使用的 Windows 绿色版
  build.ps1           Windows 编译脚本
macos/
  Sources/            SwiftUI 界面、配对与任务执行
  Resources/          Word AppleScript 与 App 配置
  build.sh            Universal App 编译和打包
docs/                 分平台说明与发布说明
.github/workflows/    双平台构建、测试和发布
```

仓库按 Windows 和 macOS 双平台组织。平台特有的 Word 连接与界面实现分别维护，用户流程、配对规则与命名保持一致。

## 从源码构建

Windows PowerShell：

```powershell
./windows/build.ps1
```

Mac（需要 Xcode Command Line Tools）：

```bash
bash macos/build.sh
```

推送 `main` 运行双平台构建及配对测试。Windows 使用 `v*` 标签，macOS 2.5 通过 `macos-v2.5.0` 单独发布预览版。

## 数据处理与限制

- 本工具在本地处理，不上传文档到比对服务。
- 源文件请先保存最新修改，新版目录需有写权限。
- Word 授权、密码或文件访问提示由用户处理。
- Mac 当前组完成后才停止后续任务，不强行退出用户的 Word。
- Mac 实际 Word 比较尚待实机验证，且未进行 Apple Developer ID 签名或公证。构建及配对测试通过不等于 Word 全流程已验证。

上传内容只包含程序、源码与说明，不包含实际工作文档、测试协议或本地任务日志。

## Windows 2.1
Windows 11 风格界面、新应用图标，以及可选的自定义输出子文件夹（默认名称 Legal）。开关默认关闭。

## Windows 2.2
无修订时生成 `新版文件名 - 无差别.txt` 留痕，单组弹窗提示、批量统一汇总；支持原目录和自定义子文件夹保存，重名自动编号。参见 [2.2 更新说明](docs/release-2.2.md)。
