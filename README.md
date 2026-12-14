# SheetMerge · Excel & CSV merger

Match columns by name and remove duplicate rows in one workbook.

![SheetMerge worked example](example.png)

**[Download for Windows x64](https://github.com/OrbitLoom27/SheetMerge-Excel-CSV/releases/latest/download/SheetMerge-v1.0.0-windows-x64.zip)** · [中文使用说明](#中文使用说明) · [Custom work on Ko-fi](https://ko-fi.com/quietloopscripts/commissions) · [All five tools](#more-tools)

## Quick start

1. Extract the ZIP and open `SheetMerge.exe`. This is an unsigned Windows build. You can also run the Python source below.
2. Select a folder containing your sample files. Only top-level files are processed. Dot-prefixed files, symbolic links and Office lock files are skipped.
3. Choose your options and select **Preview**. Check the proposed results.
4. Select **Create output** and confirm.

Each run writes to a separate folder inside the input folder. Originals are unchanged. If a run fails, check the reported output folder for partial results. Use trusted files and start with a small sample.

## How it works

Reads the first worksheet of .xlsx files and comma-delimited UTF-8 CSV files. Headers must match, in any order. Leave the key blank for whole-row matching. A key keeps the first row per trimmed value and retains rows with blank keys. Comparisons use text representations. Formula inputs are rejected. This is a values-only merge, with no formatting or macro transfer. Keep identifiers with leading zeros as text.

The app works locally. It has no upload step, account requirement or analytics.

## Python and command line

Use Python 3.12 with Tk for the desktop interface. On Linux you may need your distribution's `python3-tk` package. Run these commands from the repository folder in an activated virtual environment.

```sh
python -m pip install -r requirements.txt
python app.py
```

For the command line, replace `./sample` with your folder. The first command is a preview. The second performs the operation.

```sh
python app.py "./sample" --key ID
python app.py "./sample" --key ID --apply
python app.py --help
python -m unittest -v
```

## Custom work

[Get help cleaning a spreadsheet](https://ko-fi.com/quietloopscripts/commissions?commissionAlias=482e30158e) · [Ask for a Python bug-fix quote](https://ko-fi.com/quietloopscripts/commissions?commissionAlias=ab3c295acc)

Send a short example of the input and expected output on Ko-fi before ordering. Use made-up data and remove any secrets. Please keep private files out of public GitHub issues.

## 中文使用说明

[下载 Windows 64 位版](https://github.com/OrbitLoom27/SheetMerge-Excel-CSV/releases/latest/download/SheetMerge-v1.0.0-windows-x64.zip)，解压后双击 `SheetMerge.exe`。界面为英文。点击 Browse 选择文件夹，再点 Preview 预览，核对后点击 Create output 并确认。只处理当前目录，不递归。程序在本地运行，无需登录。

读取 XLSX 的首张表和 UTF-8 逗号分隔的 CSV。表头必须相同，顺序可不同。留空按整行去重，指定列则按去掉首尾空格的值保留第一行，空键行全部保留。按文本形式比较。拒绝含公式的输入，不迁移样式和宏。前导零编号请存为文本。

每次运行会在输入目录内创建独立输出目录，保留原文件。若运行中断，请检查输出目录中是否有未完成的文件。请使用可信输入，先用小样测试。

[需要其他功能？在 Ko-fi 联系我](https://ko-fi.com/quietloopscripts/commissions)

## More tools

[BatchRename](https://github.com/OrbitLoom27/BatchRename-Preview) · [PDF BatchKit](https://github.com/OrbitLoom27/PDF-BatchKit) · [ImageShrink](https://github.com/OrbitLoom27/ImageShrink-Batch) · [FolderSort](https://github.com/OrbitLoom27/FolderSort-Preview)

## Release verification

Windows v1.0.0 ZIP SHA-256

`177e000932fadf477d1b0b4076e302c896c117550eac1210a03016019faf169d`
