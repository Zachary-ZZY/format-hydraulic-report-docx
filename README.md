# 水工报告 Word 排版技能

`format-hydraulic-report-docx` 适用于水利水电工程报告和结构计算书。技能提供正式报告的写作规则，以及处理 DOCX 排版和目录的 Python 脚本。

- 统一正文、四级标题、表格、图表题注及页眉页脚。
- 生成两级目录，正文从第 1 页开始编号。
- 工作流包含题注编号核对、目录页码核对和正式报告用语检查。

## 使用技能

将整个 [format-hydraulic-report-docx](format-hydraulic-report-docx) 文件夹导入支持 `SKILL.md` 的客户端，向客户端提供待处理的 DOCX。完整规则见 [SKILL.md](format-hydraulic-report-docx/SKILL.md)。

## 运行脚本

需要 Python 3.9 或更新版本。刷新目录还需要 LibreOffice。为获得一致的显示效果，请在排版环境中安装文档使用的仿宋、黑体和 Times New Roman 字体。

在技能文件夹打开 PowerShell，按顺序运行：

```powershell
python -m pip install lxml pypdf
python -X utf8 scripts/format_docx.py "报告.docx" --audit --report-name "报告全名"
python -X utf8 scripts/format_docx.py "报告.docx" "报告_排版稿.docx" --renumber --report-name "报告全名"
python -B -X utf8 scripts/refresh_toc.py "报告_排版稿.docx" "报告_正式稿.docx" --soffice "C:\Program Files\LibreOffice\program\soffice.com"
```

先检查盘点结果，再执行排版。若 LibreOffice 的安装路径不同，请替换最后一条命令中的路径。提交前在交付使用的软件中核对页码、题注与正文引用。

## 开源许可

本项目采用 [MIT License](LICENSE)。
