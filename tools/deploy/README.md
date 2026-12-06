# 切割优化 V2010 二创 - Excel 加载项（一键部署包）

本包把「切割优化」Excel 加载项安装到当前用户，**无需安装 Python**，解压即用。

## 系统要求

- Windows 10 / 11（64 位）
- Microsoft Excel 2010 及以上

## 一键安装

1. 将压缩包**完整解压**到本地目录（不要在压缩包预览窗口里直接运行）。
2. 双击 `install.bat`。
3. 看到 `[OK] Installed` 后，**完全退出并重新打开 Excel**。
4. Excel 功能区出现「切割优化」选项卡即安装成功。

安装过程只写当前用户的 `%APPDATA%\Microsoft\AddIns`，不需要管理员权限。

## 包内文件

| 文件 | 说明 |
|---|---|
| `install.bat` / `install.ps1` | 一键安装入口 |
| `切割优化V2010二创.xlam` | Excel 加载项（Ribbon 与全部业务逻辑） |
| `切割优化V2010二创.exe` | 应急回退求解器（`py\` 缺失时使用） |
| `py\` | 主求解内核（嵌入式 Python + 源码 + openpyxl） |
| `VERSION.txt` | 版本、构建时间、git commit、内核版本 |
| `SHA256SUMS.txt` | xlam/exe 校验和 |

**请勿单独移动 `py\` 或只拷 `.xlam`**：三者需要保持在同一安装目录下。

## 升级

直接双击新版 `install.bat` 覆盖安装。

安装前会自动把当前版本备份到：

```
%APPDATA%\Microsoft\AddIns\_backup\<时间戳>\
```

备份保留最近 3 份。

## 回退

1. 完全退出 Excel。
2. 进入 `%APPDATA%\Microsoft\AddIns\_backup\<时间戳>\`。
3. 把 `xlam.old`、`exe.old`、`py\` 覆盖回 `%APPDATA%\Microsoft\AddIns\`（对应原文件名与目录）。
4. 重新打开 Excel。

也可以直接运行旧版本的安装包完成回退。

## 排障

| 现象 | 处理 |
|---|---|
| 提示内核版本不符 / 文件缺失 | 压缩包不完整，重新解压后再运行 |
| 提示文件被占用 / 拒绝访问 | Excel 正在运行，完全退出 Excel 后重试 |
| 安装完成但功能区没有「切割优化」 | Excel「文件 -> 选项 -> 加载项」中勾选；或重启 Excel |
| 想先检查不安装 | 命令行运行 `powershell -NoProfile -ExecutionPolicy Bypass -File install.ps1 -DryRun` |

## 卸载

1. 完全退出 Excel。
2. Excel「文件 -> 选项 -> 加载项」取消勾选「切割优化V2010二创」。
3. 删除 `%APPDATA%\Microsoft\AddIns\` 下的 `切割优化V2010二创.xlam`、`切割优化V2010二创.exe`、`py\`。

用户配置保存在 `%APPDATA%\切割优化V2010\全局配置.xlsx`，卸载不会删除。

## 许可

MIT License，见 `LICENSE`。
