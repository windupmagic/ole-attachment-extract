# OLE 内嵌附件字节格式手册（实测验证）

偏移均为小端(little-endian)。三种载体：OOXML 包 zip → `ppt/embeddings/*.bin`(OLE复合文档) → 内层流。

## 1. OOXML 定位关系

```
ppt/slides/_rels/slideN.xml.rels:
  <Relationship Id="rIdX" Type=".../oleObject" Target="../embeddings/oleObject1.bin"/>
  <Relationship Id="rIdY" Type=".../package"   Target="../embeddings/Workbook1.xlsx"/>   ← 直接嵌入(可能是裸zip也可能实为OLE)
ppt/slides/slideN.xml 同段内:
  <p:graphicFrame><p:cNvPr id="7" name="对象 6"/>
     <mc:Choice><p:oleObj name="工作表" showAsIcon="1" r:id="rIdX" progId="Excel.Sheet.12">
     <mc:Fallback><p:oleObj ...><p:pic><a:blip r:embed="rIdY2"> → 图标预览媒体 ppt/media/*.wmf|emf|png
```
- 图标渲染优先取 `mc:Choice`（VML spid → `ppt/drawings/vmlDrawing*.vml`，`o:title` 常为空）；
  **caption 文本实际保存在 Fallback 的 WMF/EMF 媒体里**。
- docx: `word/embeddings/*.bin`，`<o:OLEObject r:id>` 于 `document.xml`。

## 2. OLE 容器（olefile 打开）

内层流名可含控制字符前缀：`\x01CompObj` `\x01Ole` `\x01Ole10Native` `\x02OlePres000`；写盘需 sanitize。

## 3. \x01CompObj（MS-COBJ，94B 典型）

| 偏移 | 内容 |
|---|---|
| 0x00 | Version1 = 0xFFFE0001（`b[2:4]==\xfe\xff` 校验） |
| 0x04 | Version2 = 0x0A03 |
| 0x08 | ANSI 代码页（0xFFFFFFFF=系统ACP） |
| 0x0C | CLSID 16B |
| 0x1C起 | 若干块：DWORD len + GBK/cp1252 串（含结尾 \0），len==0 终止；块1=类型名(Acrobat Document/工作表)，块2=ProgID |
| 尾 | Unicode 块(CP+1+len+UTF16名) + 0 填充 |

ProgID 速查：`AcroExch.Document.DC`→PDF；`ExcelML12/Excel.Sheet.12`→xlsx(内层Package常为裸zip)；`Package`→通用包(Ole10Native)。

## 4. \x01Ole10Native（Ole10Native 结构）

| 偏移 | 字段 |
|---|---|
| 0x00 | DWORD 总长 |
| 0x04 | WORD 0x0100 |
| 0x06 | ASCIIZ **原始文件名(label)** ← 命名金矿，GBK |
| — | ASCIIZ 插入源路径(如 `D:/.../CONTENTS.pdf`) |
| — | DWORD 0x000300 系标志 + DWORD temp路径长(含\0，ANSI) + temp串(`C:\Users\...\CONTENTS (5).pdf`，含插入序号) |
| — | DWORD **数据长** → 后 N 字节 = 文件正文 |
| 尾 | ≤300B 0 填充 |

变体：OLE1(16位)头会多 4 个 `0x6C00` 前置字节——按"temp路径长合理(0<len<2000)跳变，否则找 %PDF/PK/D0CF 魔数"兜底。

## 5. Package 流

- `01 00` + ASCIIZ 文件名(GBK) + ASCIIZ 路径 + … + 数据：老 Packager 格式；
- 直接 `PK\x03\x04` 或 `%PDF`：新式直接嵌入，无名字头 → 命名靠图标 caption。

## 6. WMF（图标 caption 明文所在，记事本可直接肉眼看到）

标准头 18B：type=`0x0001`，headerSize=`0x0009`(×2=18)，version=0x0300，size(WORD计)…；Placeable 版 key=`9AC6CDD7` 头22B。
记录：`WORD size(字) + WORD func`。文本记录：
- `0x0521 META_TEXTOUT`：WORD count + GBK串(count+1含\0)
- `0x0A32 META_EXTTEXTOUT`

提取捷径（实测比逐记录解析稳）：对整个 WMF 扫 `rb"[\x20-\x7e\x81-\xfe]{4,}"` → 按 `\x00` 截断 → GBK 解码。
真标题特征：位于最后一个字体记录（`Microsoft YaHei UI` 等）之后；两行长名直接拼接；
噪声：行尾粘附的记录头字节（`W`/单个大写字母+空格）、循环填充（字节 `9FBE85` 反复，解码即乱码，按 `len(set(前6))<=2` 丢弃）、`xlicons.exe`/`IconOnly`/`C:\WINDOWS` 等图标资源串。

## 7. EMF（OlePres 流/降级图片）

头 `01 00 00 00`。遍历记录 `type,size(+4对齐)`；`type==84 EMR_EXTTEXTOUTW`：pos+44 起 DWORD nCount，字符串 UTF-16LE 位于 pos+76 起 nCount*2 字节。
若短文本超过 4 条且出现大量表格数字 → 是页面数据截图而非图标标题，弃用（防止把整表拼进文件名）。

## 8. 写盘注意

- Windows 文件名非法字符 `[\\/:*?"<>|]` → `_`；
- 大小写改名要两步（先 .tmp）；
- 中文/特殊名操作一律用脚本文件+utf-8 stdout，别走 PowerShell 内联管道。
