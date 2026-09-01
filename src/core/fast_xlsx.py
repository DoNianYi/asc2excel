# -*- coding: utf-8 -*-
"""
高性能 Excel 直写器
=====================
绕开 openpyxl 逐格写入的开销, 直接流式生成 .xlsx (OOXML):

- 共享字符串表(字节/方向/类型等大量重复值只存一次)
- 自定义样式表: 深蓝表头 / 时间 6 位小数 / 居中文本 / 细边框
- 冻结首行 / 自动筛选 / 列宽 / 条件格式斑马纹
- 数据行流式写入临时文件, 内存 O(1), 100 万行级日志轻松处理
"""
import os
import re
import shutil
import tempfile
import zipfile
from datetime import datetime
from typing import Dict, Iterable, List, Optional, Sequence, Tuple

_XML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

# 主题色(低饱和工业风)
BAND_BG = "FFF2F3F5"
BORDER_RGB = "FFD5D9DF"

_ESCAPE_RE = re.compile(r"[&<>\"']")


def _esc(s: str) -> str:
    """XML 转义"""
    if not _ESCAPE_RE.search(s):
        return s
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


class FastXlsxWriter:
    """
    流式 xlsx 写入器。

    :param path: 输出路径
    :param headers: 表头列表
    :param col_styles: 每列样式 id 列表(与 headers 等长)
    :param widths: 每列宽度列表
    :param sheet_name: 数据表名
    :param freeze_header: 冻结首行
    :param banded: 斑马纹(条件格式)
    :param chunk: 每多少行刷一次临时文件
    """

    # 样式 id (对应 styles.xml 中 cellXfs 的索引)
    S_DEFAULT = 0
    S_TIME = 1       # 数值 + 6 位小数 + 右对齐
    S_HEADER = 2     # 深蓝底白字加粗居中
    S_TEXT = 3       # 居中文本
    S_NUM = 4        # 居中数值

    def __init__(self, path: str, headers: List[str], col_styles: Sequence[int],
                 widths: Sequence[int], sheet_name: str = "CAN报文",
                 freeze_header: bool = True, banded: bool = True,
                 auto_filter: bool = True, chunk: int = 20000):
        self.path = path
        self.headers = headers
        self.col_styles = list(col_styles)
        self.widths = list(widths)
        self.sheet_name = sheet_name
        self.freeze_header = freeze_header
        self.banded = banded
        self.auto_filter = auto_filter
        self.chunk = chunk

        # 共享字符串
        self._strings: List[str] = []
        self._str_idx: Dict[str, int] = {}
        # 预置常见值
        self._preload_strings()

        self._row_count = 0
        self._string_cell_count = 0
        self._sheet_tmp = tempfile.NamedTemporaryFile(
            mode="w", encoding="utf-8", suffix=".xml", delete=False, newline="\n")
        self._buf: List[str] = []
        self._write_sheet_head()

    # ---------- 字符串表 ----------
    def _preload_strings(self):
        for b in range(256):
            self._string_index(f"{b:02X}")
        for s in ("Rx", "Tx", "d", "r", "e", "x", "CAN", "CANFD"):
            self._string_index(s)
        for h in self.headers:
            self._string_index(h)
        # 预计算 256 种字节单元格 XML 片段(避免每格重复构造)
        self._BYTE_CELLS = {}
        for b in range(256):
            self._BYTE_CELLS[f"{b:02X}"] = f'<c s="3" t="s"><v>{self._str_idx[f"{b:02X}"]}</v></c>'
        self._EMPTY_CELL = '<c s="3"/>'

    def _string_index(self, s: str) -> int:
        idx = self._str_idx.get(s)
        if idx is None:
            idx = len(self._strings)
            self._str_idx[s] = idx
            self._strings.append(s)
        return idx

    # ---------- 数据写入 ----------
    def _write_sheet_head(self):
        w = self._sheet_tmp
        w.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n')
        w.write(f'<worksheet xmlns="{_XML_NS}" xmlns:r="{_REL_NS}">')
        if self.freeze_header:
            w.write('<sheetViews><sheetView tabSelected="1" workbookViewId="0">'
                    '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                    '</sheetView></sheetViews>')
        else:
            w.write('<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>')
        w.write('<sheetFormatPr defaultRowHeight="15"/>')
        # 列宽
        if self.widths:
            w.write("<cols>")
            for i, cw in enumerate(self.widths, start=1):
                w.write(f'<col min="{i}" max="{i}" width="{cw}" customWidth="1"/>')
            w.write("</cols>")
        w.write("<sheetData>")

    def append_row(self, values: Sequence, row_index: Optional[int] = None,
                  styles: Optional[Sequence[int]] = None) -> None:
        """
        追加一行。values 与 headers/col_styles 等长。
        - 数值(None 除外)写为数值单元格
        - 字符串写为共享字符串单元格
        - None 写为空单元格
        """
        parts = [f'<row r="{row_index or (self._row_count + 1)}">']
        use_styles = styles if styles is not None else self.col_styles
        for i, v in enumerate(values):
            st = use_styles[i]
            if v is None or v == "":
                parts.append(f'<c s="{st}"/>')
            elif isinstance(v, (int, float)):
                parts.append(f'<c s="{st}"><v>{v}</v></c>')
            else:
                sidx = self._string_index(str(v))
                self._string_cell_count += 1
                parts.append(f'<c s="{st}" t="s"><v>{sidx}</v></c>')
        parts.append("</row>")
        self._buf.append("".join(parts))
        self._row_count += 1
        if len(self._buf) >= self.chunk:
            self._flush_buf()

    def _flush_buf(self):
        if self._buf:
            self._sheet_tmp.write("".join(self._buf))
            self._buf.clear()

    def append_frame_row(self, t: float, ch: str, cid: str,
                         dr: str, ft: str, dlc: int, data, num_bytes: int) -> None:
        """CAN 帧专用快速写行: 预计算片段 + % 格式化, 最小化 Python 开销"""
        idx = self._str_idx
        ch_i = idx.get(ch)
        if ch_i is None:
            ch_i = len(self._strings); idx[ch] = ch_i; self._strings.append(ch)
        id_i = idx.get(cid)
        if id_i is None:
            id_i = len(self._strings); idx[cid] = id_i; self._strings.append(cid)
        dr_i = idx.get(dr)
        if dr_i is None:
            dr_i = len(self._strings); idx[dr] = dr_i; self._strings.append(dr)
        ft_i = idx.get(ft)
        if ft_i is None:
            ft_i = len(self._strings); idx[ft] = ft_i; self._strings.append(ft)

        cells = ['<row r="%d">' % (self._row_count + 1),
                 '<c s="1"><v>%.6f</v></c>' % t,
                 '<c s="3" t="s"><v>%d</v></c>' % ch_i,
                 '<c s="3" t="s"><v>%d</v></c>' % id_i,
                 '<c s="3" t="s"><v>%d</v></c>' % dr_i,
                 '<c s="3" t="s"><v>%d</v></c>' % ft_i,
                 '<c s="4"><v>%d</v></c>' % dlc]
        bcell = self._BYTE_CELLS
        self._string_cell_count += 4 + len(data)
        cells.extend(bcell[b] for b in data)
        nbytes = len(data)
        if nbytes < num_bytes:
            cells.extend([self._EMPTY_CELL] * (num_bytes - nbytes))
        cells.append("</row>")
        self._buf.append("".join(cells))
        self._row_count += 1
        if len(self._buf) >= self.chunk:
            self._flush_buf()

    def append_rows_bulk(self, row_xml: Iterable[str]) -> None:
        """追加预先生成的行 XML 片段(供内部批量使用)"""
        for rx in row_xml:
            self._buf.append(rx)
            self._row_count += 1
            if len(self._buf) >= self.chunk:
                self._flush_buf()

    # ---------- 收尾 ----------
    def finish(self, summary_sheet: Optional["SummarySheet"] = None) -> None:
        """关闭数据表并组装 xlsx"""
        self._flush_buf()
        w = self._sheet_tmp
        w.write("</sheetData>")
        last_col = len(self.headers)
        last_row = self._row_count
        if last_row > 0:
            if self.auto_filter:
                ref = f"A1:{self._col_letter(last_col)}{last_row}"
                w.write(f'<autoFilter ref="{ref}"/>')
            if self.banded:
                w.write(
                    f'<conditionalFormatting sqref="A2:{self._col_letter(last_col)}{last_row}">'
                    '<cfRule type="expression" dxfId="0" priority="1">'
                    "<formula>MOD(ROW(),2)=0</formula></cfRule>"
                    "</conditionalFormatting>"
                )
        w.write("</worksheet>")
        w.close()

        self._assemble_zip(summary_sheet)
        try:
            os.unlink(self._sheet_tmp.name)
        except OSError:
            pass

    @staticmethod
    def _col_letter(n: int) -> str:
        s = ""
        while n:
            n, r = divmod(n - 1, 26)
            s = chr(65 + r) + s
        return s

    def _assemble_zip(self, summary: Optional["SummarySheet"]) -> None:
        os.makedirs(os.path.dirname(self.path) or ".", exist_ok=True)
        with zipfile.ZipFile(self.path, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as zf:
            zf.writestr("[Content_Types].xml", self._content_types(summary))
            zf.writestr("_rels/.rels", self._root_rels())
            zf.writestr("xl/workbook.xml", self._workbook_xml(summary))
            zf.writestr("xl/_rels/workbook.xml.rels", self._workbook_rels(summary))
            zf.writestr("xl/styles.xml", self._styles_xml())
            zf.writestr("xl/sharedStrings.xml", self._shared_strings_xml())
            # 统计表放在最左(sheet1), 数据总表放 sheet2; 无统计时数据表为 sheet1
            if summary is not None:
                zf.writestr("xl/worksheets/sheet1.xml", summary.to_xml())
                with open(self._sheet_tmp.name, "rb") as src, zf.open(
                        "xl/worksheets/sheet2.xml", "w") as dst:
                    shutil.copyfileobj(src, dst, 1 << 20)
            else:
                with open(self._sheet_tmp.name, "rb") as src, zf.open(
                        "xl/worksheets/sheet1.xml", "w") as dst:
                    shutil.copyfileobj(src, dst, 1 << 20)
            zf.writestr("docProps/core.xml", self._core_xml())
            zf.writestr("docProps/app.xml", self._app_xml())

    def _shared_strings_xml(self) -> str:
        parts = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                 f'<sst xmlns="{_XML_NS}" count="{self._string_cell_count}" uniqueCount="{len(self._strings)}">']
        for s in self._strings:
            parts.append(f"<si><t>{_esc(s)}</t></si>")
        parts.append("</sst>")
        return "".join(parts)

    def _styles_xml(self) -> str:
        # 表头: 无填充仅加粗; 全部单元格(含时间/序号/字节/统计)文字居中
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="{_XML_NS}">
<numFmts count="1"><numFmt numFmtId="164" formatCode="0.000000"/></numFmts>
<fonts count="2">
<font><sz val="10"/><name val="Consolas"/><color rgb="FF000000"/></font>
<font><b/><sz val="10"/><name val="Microsoft YaHei"/><color rgb="FF000000"/></font>
</fonts>
<fills count="3">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="{BAND_BG}"/></patternFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color rgb="{BORDER_RGB}"/></left><right style="thin"><color rgb="{BORDER_RGB}"/></right><top style="thin"><color rgb="{BORDER_RGB}"/></top><bottom style="thin"><color rgb="{BORDER_RGB}"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="5">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
<dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="{BAND_BG}"/></patternFill></fill></dxf></dxfs>
</styleSheet>'''

    def _content_types(self, summary) -> str:
        overrides = [
            '/xl/workbook.xml',
            '/xl/worksheets/sheet1.xml',
            '/xl/styles.xml',
            '/xl/sharedStrings.xml',
        ]
        if summary is not None:
            overrides.append('/xl/worksheets/sheet2.xml')
        parts = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                 f'<Types xmlns="{_CT_NS}">',
                 '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
                 '<Default Extension="xml" ContentType="application/xml"/>',
                 '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
                 '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>',
                 '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
                 '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>']
        if summary is not None:
            parts.append('<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        parts.append("</Types>")
        return "".join(parts)

    def _root_rels(self) -> str:
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Relationships xmlns="{_PKG_REL_NS}">'
                f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                f'</Relationships>')

    def _workbook_xml(self, summary) -> str:
        sheets = []
        sid = 0
        if summary is not None:
            sid += 1
            sheets.append(f'<sheet name="{_esc(summary.name)}" sheetId="{sid}" r:id="rId{sid}"/>')
        sid += 1
        sheets.append(f'<sheet name="{_esc(self.sheet_name)}" sheetId="{sid}" r:id="rId{sid}"/>')
        active = 1 if summary is not None else 0
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<workbook xmlns="{_XML_NS}" xmlns:r="{_REL_NS}">'
                f'<bookViews><workbookView activeTab="{active}"/></bookViews>'
                f'<sheets>{"".join(sheets)}</sheets></workbook>')

    def _workbook_rels(self, summary) -> str:
        rels = []
        if summary is not None:
            rels.append(f'<Relationship Id="rId1" Type="{_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>')
            rels.append(f'<Relationship Id="rId2" Type="{_REL_NS}/worksheet" Target="worksheets/sheet2.xml"/>')
            nxt = 3
        else:
            rels.append(f'<Relationship Id="rId1" Type="{_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>')
            nxt = 2
        rels.append(f'<Relationship Id="rId{nxt}" Type="{_REL_NS}/styles" Target="styles.xml"/>')
        rels.append(f'<Relationship Id="rId{nxt+1}" Type="{_REL_NS}/sharedStrings" Target="sharedStrings.xml"/>')
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Relationships xmlns="{_PKG_REL_NS}">{"".join(rels)}</Relationships>')

    def _core_xml(self) -> str:
        now = datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ")
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                f'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
                f'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                f'<dc:creator>asc2excel</dc:creator>'
                f'<cp:lastModifiedBy>asc2excel</cp:lastModifiedBy>'
                f'<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>'
                f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>'
                f'</cp:coreProperties>')

    def _app_xml(self) -> str:
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
                f'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
                f'<Application>asc2excel</Application></Properties>')


class SummarySheet:
    """统计表(小型, 直接生成 XML)"""

    def __init__(self, name: str = "统计"):
        self.name = name
        self._rows: List[str] = []
        self._row_count = 0

    def _cell(self, v, style: int) -> str:
        if v is None or v == "":
            return f'<c s="{style}"/>'
        if isinstance(v, (int, float)):
            return f'<c s="{style}"><v>{v}</v></c>'
        return f'<c s="{style}" t="inlineStr"><is><t>{_esc(str(v))}</t></is></c>'

    def append_row(self, values: Sequence, styles: Optional[Sequence[int]] = None) -> None:
        if styles is None:
            styles = [FastXlsxWriter.S_DEFAULT] * len(values)
        self._row_count += 1
        cells = "".join(self._cell(v, st) for v, st in zip(values, styles))
        self._rows.append(f'<row r="{self._row_count}">{cells}</row>')

    def to_xml(self) -> str:
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<worksheet xmlns="{_XML_NS}" xmlns:r="{_REL_NS}">'
                f'<sheetViews><sheetView tabSelected="0" workbookViewId="0"/></sheetViews>'
                f'<sheetFormatPr defaultRowHeight="15"/>'
                f'<cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="2" width="22" customWidth="1"/><col min="3" max="3" width="16" customWidth="1"/></cols>'
                f'<sheetData>{"".join(self._rows)}</sheetData>'
                f'</worksheet>')

class _SheetTemp:
    """单张数据表的流式写入器, 由 FastXlsxBook 管理, 共享字符串表/样式"""
    __slots__ = ("book", "name", "headers", "col_styles", "widths",
                 "_row_count", "_tmp", "_buf", "active")

    def __init__(self, book, name: str, headers, col_styles, widths, active: bool = False):
        self.book = book
        self.name = name
        self.headers = headers
        self.col_styles = list(col_styles)
        self.widths = list(widths)
        self.active = active
        self._row_count = 0
        self._tmp = tempfile.NamedTemporaryFile(
            mode="w", encoding="utf-8", suffix=".xml", delete=False, newline="\n")
        self._buf = []
        self._write_head()

    def _write_head(self):
        w = self._tmp
        w.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n')
        w.write(f'<worksheet xmlns="{_XML_NS}" xmlns:r="{_REL_NS}">')
        sel = ' tabSelected="1"' if self.active else ''
        if self.book.freeze_header:
            w.write(f'<sheetViews><sheetView{sel} workbookViewId="0">'
                    '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                    '</sheetView></sheetViews>')
        else:
            w.write(f'<sheetViews><sheetView{sel} workbookViewId="0"/></sheetViews>')
        w.write('<sheetFormatPr defaultRowHeight="15"/>')
        if self.widths:
            w.write("<cols>")
            for i, cw in enumerate(self.widths, start=1):
                w.write(f'<col min="{i}" max="{i}" width="{cw}" customWidth="1"/>')
            w.write("</cols>")
        w.write("<sheetData>")

    def _flush_buf(self):
        if self._buf:
            self._tmp.write("".join(self._buf))
            self._buf.clear()

    def append_row(self, values, row_index=None, styles=None):
        parts = [f'<row r="{row_index or (self._row_count + 1)}">']
        use_styles = styles if styles is not None else self.col_styles
        for i, v in enumerate(values):
            st = use_styles[i]
            if v is None or v == "":
                parts.append(f'<c s="{st}"/>')
            elif isinstance(v, (int, float)):
                parts.append(f'<c s="{st}"><v>{v}</v></c>')
            else:
                sidx = self.book._string_index(str(v))
                self.book._string_cell_count += 1
                parts.append(f'<c s="{st}" t="s"><v>{sidx}</v></c>')
        parts.append("</row>")
        self._buf.append("".join(parts))
        self._row_count += 1
        if len(self._buf) >= self.book.chunk:
            self._flush_buf()

    def build_frame_cells(self, t: float, ch: str, cid: str,
                          dr: str, ft: str, dlc: int, data, num_bytes: int) -> str:
        """生成一行帧数据的单元格串(<row> 内), 供总表/分表复用, 减少重复构建"""
        idx = self.book._str_idx
        strings = self.book._strings
        ch_i = idx.get(ch)
        if ch_i is None:
            ch_i = len(strings); idx[ch] = ch_i; strings.append(ch)
        id_i = idx.get(cid)
        if id_i is None:
            id_i = len(strings); idx[cid] = id_i; strings.append(cid)
        dr_i = idx.get(dr)
        if dr_i is None:
            dr_i = len(strings); idx[dr] = dr_i; strings.append(dr)
        ft_i = idx.get(ft)
        if ft_i is None:
            ft_i = len(strings); idx[ft] = ft_i; strings.append(ft)

        cells = ['<c s="1"><v>%.6f</v></c>' % t,
                 '<c s="3" t="s"><v>%d</v></c>' % ch_i,
                 '<c s="3" t="s"><v>%d</v></c>' % id_i,
                 '<c s="3" t="s"><v>%d</v></c>' % dr_i,
                 '<c s="3" t="s"><v>%d</v></c>' % ft_i,
                 '<c s="4"><v>%d</v></c>' % dlc]
        bcell = self.book._BYTE_CELLS
        self.book._string_cell_count += 4 + len(data)
        cells.extend(bcell[b] for b in data)
        nbytes = len(data)
        if nbytes < num_bytes:
            cells.extend([self.book._EMPTY_CELL] * (num_bytes - nbytes))
        return "".join(cells)

    def append_prebuilt(self, cells: str) -> None:
        """把预生成的单元格串作为一行写入当前 Sheet"""
        self._buf.append('<row r="%d">%s</row>' % (self._row_count + 1, cells))
        self._row_count += 1
        if len(self._buf) >= self.book.chunk:
            self._flush_buf()

    def append_frame_row(self, t: float, ch: str, cid: str,
                         dr: str, ft: str, dlc: int, data, num_bytes: int) -> None:
        self.append_prebuilt(
            self.build_frame_cells(t, ch, cid, dr, ft, dlc, data, num_bytes))

    def close(self):
        self._flush_buf()
        w = self._tmp
        w.write("</sheetData>")
        last_col = len(self.headers)
        last_row = self._row_count
        if last_row > 0:
            if self.book.auto_filter:
                ref = f"A1:{FastXlsxWriter._col_letter(last_col)}{last_row}"
                w.write(f'<autoFilter ref="{ref}"/>')
            if self.book.banded:
                w.write(
                    f'<conditionalFormatting sqref="A2:{FastXlsxWriter._col_letter(last_col)}{last_row}">'
                    '<cfRule type="expression" dxfId="0" priority="1">'
                    "<formula>MOD(ROW(),2)=0</formula></cfRule>"
                    "</conditionalFormatting>"
                )
        w.write("</worksheet>")
        w.close()

    @property
    def tmp_name(self):
        return self._tmp.name


class FastXlsxBook:
    """
    多 Sheet 流式 xlsx 写入器(用于 ID 分表)。

    每张数据表独立流式写入临时文件, 所有 Sheet 共享同一 sharedStrings + styles,
    内存 O(Sheet 数量), 可在一次流式解析中把不同 ID 的报文分发到不同 Sheet。
    """
    def __init__(self, path: str, freeze_header: bool = True,
                 auto_filter: bool = True, banded: bool = False,
                 chunk: int = 20000):
        self.path = path
        self.freeze_header = freeze_header
        self.auto_filter = auto_filter
        self.banded = banded
        self.chunk = chunk
        self._strings: List[str] = []
        self._str_idx: Dict[str, int] = {}
        self._string_cell_count = 0
        self._preload_strings()
        self._sheets: List[_SheetTemp] = []

    def _preload_strings(self):
        for b in range(256):
            self._string_index(f"{b:02X}")
        for s in ("Rx", "Tx", "d", "r", "e", "x", "CAN", "CANFD"):
            self._string_index(s)
        self._BYTE_CELLS = {}
        for b in range(256):
            self._BYTE_CELLS[f"{b:02X}"] = (
                f'<c s="3" t="s"><v>{self._str_idx[f"{b:02X}"]}</v></c>')
        self._EMPTY_CELL = '<c s="3"/>'

    def _string_index(self, s: str) -> int:
        idx = self._str_idx.get(s)
        if idx is None:
            idx = len(self._strings)
            self._str_idx[s] = idx
            self._strings.append(s)
        return idx

    def add_sheet(self, name: str, headers, col_styles, widths) -> _SheetTemp:
        for h in headers:
            self._string_index(h)
        # 第一张数据表(总表)作为默认聚焦的活动表
        active = len(self._sheets) == 0
        sh = _SheetTemp(self, name, headers, col_styles, widths, active=active)
        self._sheets.append(sh)
        return sh

    def _cleanup_tmp(self) -> None:
        """取消时清理所有已打开的临时表文件"""
        for s in self._sheets:
            try:
                s._tmp.close()
            except OSError:
                pass
            try:
                os.unlink(s.tmp_name)
            except OSError:
                pass

    def finish(self, summary: Optional["SummarySheet"] = None) -> None:
        for s in self._sheets:
            s.close()
        self._assemble_zip(summary)
        for s in self._sheets:
            try:
                os.unlink(s.tmp_name)
            except OSError:
                pass

    # ---------- 组装 xlsx ----------
    def _assemble_zip(self, summary: Optional["SummarySheet"]) -> None:
        os.makedirs(os.path.dirname(self.path) or ".", exist_ok=True)
        n = len(self._sheets)
        with zipfile.ZipFile(self.path, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as zf:
            zf.writestr("[Content_Types].xml", self._content_types(n, summary))
            zf.writestr("_rels/.rels", self._root_rels())
            zf.writestr("xl/workbook.xml", self._workbook_xml(n, summary))
            zf.writestr("xl/_rels/workbook.xml.rels", self._workbook_rels(n, summary))
            zf.writestr("xl/styles.xml", self._styles_xml())
            zf.writestr("xl/sharedStrings.xml", self._shared_strings_xml())
            data_start = 2 if summary is not None else 1
            if summary is not None:
                zf.writestr("xl/worksheets/sheet1.xml", summary.to_xml())
            for i, sh in enumerate(self._sheets, start=data_start):
                with open(sh.tmp_name, "rb") as src, zf.open(
                        f"xl/worksheets/sheet{i}.xml", "w") as dst:
                    shutil.copyfileobj(src, dst, 1 << 20)
            zf.writestr("docProps/core.xml", self._core_xml())
            zf.writestr("docProps/app.xml", self._app_xml())

    def _shared_strings_xml(self) -> str:
        parts = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                 f'<sst xmlns="{_XML_NS}" count="{self._string_cell_count}" uniqueCount="{len(self._strings)}">']
        for s in self._strings:
            parts.append(f"<si><t>{_esc(s)}</t></si>")
        parts.append("</sst>")
        return "".join(parts)

    def _styles_xml(self) -> str:
        return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="{_XML_NS}">
<numFmts count="1"><numFmt numFmtId="164" formatCode="0.000000"/></numFmts>
<fonts count="2">
<font><sz val="10"/><name val="Consolas"/><color rgb="FF000000"/></font>
<font><b/><sz val="10"/><name val="Microsoft YaHei"/><color rgb="FF000000"/></font>
</fonts>
<fills count="3">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="{BAND_BG}"/></patternFill></fill>
</fills>
<borders count="2">
<border><left/><right/><top/><bottom/><diagonal/></border>
<border><left style="thin"><color rgb="{BORDER_RGB}"/></left><right style="thin"><color rgb="{BORDER_RGB}"/></right><top style="thin"><color rgb="{BORDER_RGB}"/></top><bottom style="thin"><color rgb="{BORDER_RGB}"/></bottom><diagonal/></border>
</borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="5">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
<dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="{BAND_BG}"/></patternFill></fill></dxf></dxfs>
</styleSheet>'''

    def _content_types(self, n_sheets: int, summary) -> str:
        total = n_sheets + (1 if summary is not None else 0)
        overrides = ['/xl/workbook.xml', '/xl/styles.xml', '/xl/sharedStrings.xml']
        for i in range(1, total + 1):
            overrides.append(f'/xl/worksheets/sheet{i}.xml')
        parts = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
                 f'<Types xmlns="{_CT_NS}">',
                 '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
                 '<Default Extension="xml" ContentType="application/xml"/>']
        for o in overrides:
            if o.startswith('/xl/worksheets/'):
                ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'
            elif o == '/xl/workbook.xml':
                ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
            elif o == '/xl/styles.xml':
                ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'
            else:
                ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml'
            parts.append(f'<Override PartName="{o}" ContentType="{ct}"/>')
        parts.append("</Types>")
        return "".join(parts)

    def _root_rels(self) -> str:
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Relationships xmlns="{_PKG_REL_NS}">'
                f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                f'</Relationships>')

    def _workbook_xml(self, n_sheets: int, summary) -> str:
        sheets = []
        sid = 0
        if summary is not None:
            sid += 1
            sheets.append(f'<sheet name="{_esc(summary.name)}" sheetId="{sid}" r:id="rId{sid}"/>')
        for i in range(1, n_sheets + 1):
            sid += 1
            name = self._sheets[i - 1].name
            sheets.append(f'<sheet name="{_esc(name)}" sheetId="{sid}" r:id="rId{sid}"/>')
        active = 1 if summary is not None else 0
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<workbook xmlns="{_XML_NS}" xmlns:r="{_REL_NS}">'
                f'<bookViews><workbookView activeTab="{active}"/></bookViews>'
                f'<sheets>{"".join(sheets)}</sheets></workbook>')

    def _workbook_rels(self, n_sheets: int, summary) -> str:
        total = n_sheets + (1 if summary is not None else 0)
        rels = []
        for i in range(1, total + 1):
            rels.append(f'<Relationship Id="rId{i}" Type="{_REL_NS}/worksheet" Target="worksheets/sheet{i}.xml"/>')
        rels.append(f'<Relationship Id="rId{total+1}" Type="{_REL_NS}/styles" Target="styles.xml"/>')
        rels.append(f'<Relationship Id="rId{total+2}" Type="{_REL_NS}/sharedStrings" Target="sharedStrings.xml"/>')
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Relationships xmlns="{_PKG_REL_NS}">{"".join(rels)}</Relationships>')

    def _core_xml(self) -> str:
        now = datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ")
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                f'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
                f'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                f'<dc:creator>asc2excel</dc:creator>'
                f'<cp:lastModifiedBy>asc2excel</cp:lastModifiedBy>'
                f'<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>'
                f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>'
                f'</cp:coreProperties>')

    def _app_xml(self) -> str:
        return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
                f'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
                f'<Application>asc2excel</Application></Properties>')


