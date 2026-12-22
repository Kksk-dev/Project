# Project
环境监测数据记录与统计分析系统（C3）

纯 C + Win32 API，不依赖第三方库，Windows 下用 MinGW-w64（gcc）即可编译。

## 运行

- 直接双击 `envmon.exe`（随仓库附带，仅依赖系统 DLL，无需安装编译器）
- 界面里点【导入 CSV…】或把 `data\` 下的 CSV 直接拖进窗口；`data\数据说明.txt` 列出了各演示/异常测试文件的用途

## 编译

- VS Code 打开本目录：
  - `Ctrl+F5`：自动编译并运行
  - `F5`：调试运行（需要 PATH 中有 `gdb`，MSYS2 中由 `mingw-w64-x86_64-gdb` 包提供）
- 手动编译（在项目根目录执行）：

```powershell
windres app.rc -O coff -o app.res
gcc -std=c11 -g -O0 -Wall -Wextra -mwindows -o envmon.exe main.c data.c csv_import.c analysis.c app.res -lcomctl32 -lcomdlg32 -lshell32 -lole32 -luxtheme -lgdi32 -luser32 -lmsimg32 -ladvapi32
```