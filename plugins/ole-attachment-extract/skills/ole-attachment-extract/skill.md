---
name: ole-attachment-extract
description: 提取 Office 文件(pptx/docx/xlsx)中内嵌的 OLE/Package 附件（oleObject*.bin、embeddings 下的 xlsx/docx 等），自动还原附件的真实原始文件名，支持中文(GBK)环境。适用场景：用户说"PPT里的附件/嵌入对象打不开、想提取出来"、"提取 oleObject1.bin / CONTENTS"、"PPT里嵌入的Excel叫什么名字"、"幻灯片上的图标对应什么文件、把图标名读出来"、"批量提取某pptx里的所有内嵌文件"。即使用户没有提到 OLE、olefile 或脚本名字，只要涉及从 Office 文档中提取内嵌附件或还原其原始命名，也应使用本技能。
---

# OLE 内嵌附件提取与命名还原

Office(pptx/docx) 常把 PDF/Excel/Word 等文件以 OLE 内嵌对象形式塞进 `ppt/embeddings/` 等目录，
外观看起来只是一个图标或"工作表"，真实文件名分散在四处元数据里。本技能把它们一次性提取并还原原名。

## 一步到位：运行打包脚本

依赖：`python` + `olefile`（缺失时 `pip install olefile`；本环境已配好）。

```bash
python <skill-dir>/scripts/extract_ole_attachments.py "文件.pptx" [-o 输出目录] [--dry-run]
```

典型输出（命名策略全部自动）：

```
oleObject1.bin [CONTENTS+iconCaption] part=ppt/slides/slide26.xml objName='Acrobat Document' -> 中车补充材料.pdf (1871654 bytes)
oleObject3.bin [Package(raw)+iconCaption] part=ppt/slides/slide9.xml -> 硬件过流快照数据.xlsx (311950 bytes)
Workbook1.xlsx [Ole10Native] -> 新建 XLSX 工作表.xlsx (7299 bytes)
```

先 `--dry-run` 看命名结果，确认无误后去参数正式写出。重名自动追加 `_2`。

## 命名三级策略（按可靠性从高到低）

1. **`\x01Ole10Native` 流**的 label 字段 —— PowerPoint"从文件插入对象"时记录的原始文件名；
   其 OLE10Native 结构体里还存有源文件完整路径（判断文件何时何地被插入的线索）。注意此字段是 **GBK** 编码。
2. **图标预览 WMF/EMF 文本记录** —— `showAsIcon="1"` 的图标下方显示名。WMF 存于 `META_TEXTOUT`
   记录（GBK 明文，用记事本打开 .wmf 肉眼可见），EMF 存于 `EMR_EXTTEXTOUTW` 记录。长名会被 PowerPoint
   折行，需要拼接多行；行边界会混入记录头噪声字符（常见 W），已过滤。
3. **兜底** `slide编号_CompObj类型名.扩展名` —— ProgID(`Excel.Sheet.12`→.xlsx、`AcroExch.Document.DC`→.pdf、
   Content_Types.xml→.docx/.pptx) 推断后缀。

## 附件载体形态速查（OLE 容器 → 有效负载流）

| 流名 | 含义 | 提取方法 |
|---|---|---|
| `\x01Ole10Native` | 带原名的包 | 按结构解析，label=原名（最可靠） |
| `Package` 以 `PK` 开头 | 裸 OOXML(新格式嵌入) | 整块直接写盘 |
| `Package` 以 `0100` 开头 | 老 Packager 包 | 头里有原文件名+路径 |
| `CONTENTS` 以 `%PDF` 开头 | Acrobat 内嵌 PDF | 整块即 PDF，原名只能靠图标 caption |
| `Workbook`/`Book` | 真 .xls 工作簿流 | 需重组 OLE 容器保存（少见） |
| `\x01Ole`/OlePres* | 仅状态/预览缓存 | 忽略（但预览图可用于命名） |

## 手工排查（脚本失手时按此链路定位新变体）

1. `zipfile` 列包：`ppt|word → embeddings/*`；解析 `*/_rels/*.rels` + 对应 `slide.xml` 的
   `<p:oleObj r:id= / name= / showAsIcon=>`，图标文件经 `<mc:Fallback><a:blip r:embed=` 定位到 `ppt/media/*.(wmf|emf|png)`；
2. `olefile.OleFileIO` 看内层流（注意流名以 `\x01`/`\x02` 开头，写盘前必须 sanitize）；
3. 结构细节（字节偏移级说明）见 [references/formats.md](references/formats.md)；
4. 常见坑：
   - **PowerShell 管道给 python 传中文必乱码** —— 永远先 Write 工具落 `xxx.py` 再 `python xxx.py`，
     脚本内加 `sys.stdout.reconfigure(encoding="utf-8", errors="replace")`；
   - 中文 Office 的 WMF/Ole10Native 文本是 GBK；乱码串特征=`字节循环重复`(如 9FBE85×n)，过滤规则：`len(set(前6字符))<=2`；
   - 被重命名的流≠被重命名的附件：用户在 PowerPoint 里改图标标题、PowerPoint 重存包（嵌入文件被重新封装）都会改变
     这些线索，三者（Ole10Native label / 图标 caption / CompObj）互相独立，都要读、按优先级选。

## 验证产物

- xlsx/docx：`zipfile.testzip() is None`；PDF：前 4 字节 `%PDF`；
- 需要给用户报告时列出：附件名、字节数、来源页码(part)、命名依据(Ole10Native/iconCaption/fallback)。
