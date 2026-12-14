"""统一报告站点标题，使用ZIP定点写入保护浮动图及单元格图片。"""
from copy import copy
from pathlib import Path
import tempfile
from xml.dom import minidom
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText

from shared.asin_collection_links import infer_workbook_site,normalize_site
from shared.marketplaces import get_marketplace
from shared.product_identity import title_for_site


def resolve_report_site(book,site=None):
    """用户指定优先，其次源商品链接、竞品链接，最后默认US。"""
    if site is not None:
        try:return get_marketplace(site).code
        except ValueError:return normalize_site(site)
    return infer_workbook_site(book)[0]


def normalize_competitor_title(workbook,output,site=None):
    """只更新竞品A1的站点文字，不覆盖输入、不改变其它工作簿部件。"""
    from competitor_analysis.annotate_review_export import worksheet_part
    workbook,output=Path(workbook),Path(output)
    book=load_workbook(workbook,rich_text=True)
    try:
        selected=resolve_report_site(book,site)
        sheets=[s for s in book if s.title.strip().endswith('竞品分析')]
        if len(sheets)>1:raise ValueError('竞品分析工作表不唯一')
        if not sheets:return {'workbook':str(workbook),'site':selected,'changed':False}
        sheet=sheets[0]
        value=title_for_site(sheet['A1'].value,selected)
        title=sheet.title
        if str(value)==str(sheet['A1'].value):return {'workbook':str(workbook),'site':selected,'changed':False}
    finally:book.close()
    if output.exists() or output.resolve()==workbook.resolve():raise ValueError('标题修正输出必须是不存在的独立工作簿')
    output.parent.mkdir(parents=True,exist_ok=True)
    with ZipFile(workbook) as archive:
        part=worksheet_part(archive,title)
        doc=minidom.parseString(archive.read(part))
        cell=next(c for c in doc.getElementsByTagNameNS('*','c') if c.getAttribute('r')=='A1')
        for node in list(cell.childNodes):cell.removeChild(node)
        cell.setAttribute('t','inlineStr')
        if isinstance(value,CellRichText):
            node=doc.importNode(minidom.parseString(ET.tostring(value.to_tree())).documentElement,True)
        else:
            node=doc.createElement('is');text=doc.createElement('t');text.setAttribute('xml:space','preserve')
            text.appendChild(doc.createTextNode(str(value)));node.appendChild(text)
        cell.appendChild(node)
        with tempfile.TemporaryDirectory(dir=output.parent) as temporary:
            staged=Path(temporary)/'title.xlsx'
            with ZipFile(staged,'w') as target:
                for info in archive.infolist():target.writestr(copy(info),doc.toxml(encoding='utf-8') if info.filename==part else archive.read(info.filename))
            staged.replace(output)
    return {'workbook':str(output),'site':selected,'changed':True}
