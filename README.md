# Windows 开发环境部署助手

一个 PowerShell 脚本，帮你一键装好 Windows 开发常用的工具：Java (JDK)、Python、C/C++ (MinGW-w64)、Node.js + npm、pnpm、.NET SDK、Git，并自动配好环境变量。

- 双击 `setup.bat` 就出菜单，不用记命令
- 自动测速选国内镜像、下载支持断点续传和重试
- 只检查 / 交互安装 / 全自动 / 卸载（可选单个、多个或全部）/ 体检 / 打包离线包
- 一键安装 75 个常用 Python 库，镜像慢了自动换

## 快速开始

1. 下载本仓库（`Code` → `Download ZIP` 并解压），或 `git clone`
2. 双击 `setup.bat`（推荐右键「以管理员身份运行」，这样环境变量会写到系统级）
3. 按菜单序号操作，`[1]` 先只检查看看装了什么

命令行方式：

```powershell
powershell -STA -ExecutionPolicy Bypass -File .\setup-environment.ps1 -Mode Check
```

`-Mode` 可选：`Check` / `Install` / `Auto` / `Manual` / `Reinstall` / `Uninstall` / `DownloadOnly` / `Single` / `PipLibs` / `Doctor` / `ExportOffline` / `Config`。

详细说明见 [使用说明.md](使用说明.md)。

## 文件说明

| 文件 | 作用 |
| --- | --- |
| `setup.bat` | 启动器，显示菜单并调用脚本 |
| `setup-environment.ps1` | 主脚本，全部逻辑在这里 |
| `使用说明.md` | 完整使用文档和常见问题 |
| `LICENSE` | BSD 3-Clause 开源许可证 |

## 许可证

[BSD 3-Clause License](LICENSE)。可自由使用、修改、分发（含商用）；**再分发或修改后发布时，须保留原作者的版权声明（Copyright (c) 2026, GUCBIN）、许可证全文和免责声明**；另外不能用原作者或贡献者的名义为衍生作品背书或做宣传。
