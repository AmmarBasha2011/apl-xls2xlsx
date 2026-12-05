"""مولّد تلقائياً — مكتبة xls2xlsx لـ APL.

مكتبة xls2xlsx للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية xls2xlsx، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

XLS2XLSX_FUNCS = {
    "كسلس_2_كسلسكس_كسلس_2_كسلسكس_كسلس2كسلسكس": "xls2xlsx.xls2xlsx.XLS2XLSX",
    "كسلس_2_كسلسكس_كسلس_2_كسلسكس_كسلس2كسلسكس_إلى_كسلسكس": "xls2xlsx.xls2xlsx.XLS2XLSX.to_xlsx",
    "كسلس_2_كسلسكس_كسلس_2_كسلسكس_كسلس2كسلسكس_اقرأ": "xls2xlsx.xls2xlsx.XLS2XLSX.read",
    "كسلس_2_كسلسكس_كسلس_2_كسلسكس_كسلس2كسلسكس_كسلس_تاريخ_إلى_كسلسكس": "xls2xlsx.xls2xlsx.XLS2XLSX.xls_date_to_xlsx",
    "كسلس_2_كسلسكس_كسلس_2_كسلسكس_كسلس2كسلسكس_كسلس_ستيل_إلى_كسلسكس": "xls2xlsx.xls2xlsx.XLS2XLSX.xls_style_to_xlsx",
    "كسلس_2_كسلسكس_كسلس_2_كسلسكس_كسلس2كسلسكس_كسلس_كولور_إلى_كسلسكس": "xls2xlsx.xls2xlsx.XLS2XLSX.xls_color_to_xlsx",
    "كسلس_2_كسلسكس_كسلس_2_كسلسكس_كسلس2كسلسكس_كسلس_هيغت_إلى_كسلسكس": "xls2xlsx.xls2xlsx.XLS2XLSX.xls_height_to_xlsx",
    "كسلس_2_كسلسكس_كسلس_2_كسلسكس_كسلس2كسلسكس_كسلس_ويدث_إلى_كسلسكس": "xls2xlsx.xls2xlsx.XLS2XLSX.xls_width_to_xlsx",
    "كسلس_2_كسلسكس_كلي_مين": "xls2xlsx.cli.main",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل": "xls2xlsx.htmlxls2xlsx.CSSStyle",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_أضف_ستيل_شيت": "xls2xlsx.htmlxls2xlsx.CSSStyle.add_style_sheet",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_إلى_كسلسكس_كولور": "xls2xlsx.htmlxls2xlsx.CSSStyle.to_xlsx_color",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_ابلي_ستيل": "xls2xlsx.htmlxls2xlsx.CSSStyle.apply_style",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_اربط": "xls2xlsx.htmlxls2xlsx.CSSStyle.join",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_اقرأ": "xls2xlsx.htmlxls2xlsx.CSSStyle.read",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_بارس_ستيل": "xls2xlsx.htmlxls2xlsx.CSSStyle.parse_style",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_بكس_إلى_ونيتس": "xls2xlsx.htmlxls2xlsx.CSSStyle.px_to_units",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_جلب_بت": "xls2xlsx.htmlxls2xlsx.CSSStyle.get_pt",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_جلب_بكس": "xls2xlsx.htmlxls2xlsx.CSSStyle.get_px",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_جلب_قيمة": "xls2xlsx.htmlxls2xlsx.CSSStyle.get_value",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_جلب_ونيتس": "xls2xlsx.htmlxls2xlsx.CSSStyle.get_units",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_حدّث_ستيل": "xls2xlsx.htmlxls2xlsx.CSSStyle.update_style",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_ستيل_إلى_كسلسكس": "xls2xlsx.htmlxls2xlsx.CSSStyle.style_to_xlsx",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_طبّق_فونت": "xls2xlsx.htmlxls2xlsx.CSSStyle.map_font",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_فورمات_ستيل": "xls2xlsx.htmlxls2xlsx.CSSStyle.format_style",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_فيكسوب_يكسيل_ويدث": "xls2xlsx.htmlxls2xlsx.CSSStyle.fixup_excel_width",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_كس_يسكاب_ونيكود": "xls2xlsx.htmlxls2xlsx.CSSStyle.css_escape_unicode",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_هتمل_يسكاب_ونيكود": "xls2xlsx.htmlxls2xlsx.CSSStyle.html_escape_unicode",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_ونيتس_إلى_بكس": "xls2xlsx.htmlxls2xlsx.CSSStyle.units_to_px",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_فونت_وتيلس": "xls2xlsx.htmlxls2xlsx.FontUtils",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_فونت_وتيلس_أسطر_نيديد": "xls2xlsx.htmlxls2xlsx.FontUtils.lines_needed",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_فونت_وتيلس_بت_إلى_بكس": "xls2xlsx.htmlxls2xlsx.FontUtils.pt_to_px",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_فونت_وتيلس_بكس_إلى_بت": "xls2xlsx.htmlxls2xlsx.FontUtils.px_to_pt",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_فونت_وتيلس_جلب_ريل_فونت_اسم": "xls2xlsx.htmlxls2xlsx.FontUtils.get_real_font_name",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_فونت_وتيلس_جلب_فونت": "xls2xlsx.htmlxls2xlsx.FontUtils.get_font",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_فونت_وتيلس_جلب_فونت_حجم": "xls2xlsx.htmlxls2xlsx.FontUtils.get_font_size",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_فونت_وتيلس_جلب_فونت_مسار": "xls2xlsx.htmlxls2xlsx.FontUtils.get_font_path",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_فونت_وتيلس_نص_إلى_فيلينام": "xls2xlsx.htmlxls2xlsx.FontUtils.str_to_filename",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_هتملكسلس2كسلسكس": "xls2xlsx.htmlxls2xlsx.HTMLXLS2XLSX",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_هتملكسلس2كسلسكس_إلى_كسلسكس": "xls2xlsx.htmlxls2xlsx.HTMLXLS2XLSX.to_xlsx",
    "كسلس_2_كسلسكس_وتيلس_بيرفورم_رقم_فورمات": "xls2xlsx.utils.perform_number_format",
    "كسلس_2_كسلسكس_وتيلس_هل_تاريخ_فورمات": "xls2xlsx.utils.is_date_format",
}

XLS2XLSX_CONSTS = {
    "كسلس_2_كسلسكس_كسلس_2_كسلسكس_ريتريس": "xls2xlsx.xls2xlsx.RETRIES",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_MAX_CELL_WIDTH_UNITS": "xls2xlsx.htmlxls2xlsx.CSSStyle.MAX_CELL_WIDTH_UNITS",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_MAX_CELL_هيغت_PT": "xls2xlsx.htmlxls2xlsx.CSSStyle.MAX_CELL_HEIGHT_PT",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_MIN_CELL_WIDTH_PX": "xls2xlsx.htmlxls2xlsx.CSSStyle.MIN_CELL_WIDTH_PX",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_MIN_CELL_هيغت_PT": "xls2xlsx.htmlxls2xlsx.CSSStyle.MIN_CELL_HEIGHT_PT",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_افتراضي_CELL_WIDTH_PX": "xls2xlsx.htmlxls2xlsx.CSSStyle.DEFAULT_CELL_WIDTH_PX",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_افتراضي_POINT_SIZE": "xls2xlsx.htmlxls2xlsx.CSSStyle.DEFAULT_POINT_SIZE",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_ريتريس": "xls2xlsx.htmlxls2xlsx.CSSStyle.RETRIES",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_سبريدشيت_WIDTH_PX": "xls2xlsx.htmlxls2xlsx.CSSStyle.SPREADSHEET_WIDTH_PX",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_CSS_ستيل_سبريدشيت_هيغت_PX": "xls2xlsx.htmlxls2xlsx.CSSStyle.SPREADSHEET_HEIGHT_PX",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_TRACE": "xls2xlsx.htmlxls2xlsx.TRACE",
    "كسلس_2_كسلسكس_هتملكسلس_2_كسلسكس_فونت_وتيلس_LINE_هيغت_عامل": "xls2xlsx.htmlxls2xlsx.FontUtils.LINE_HEIGHT_FACTOR",
    "كسلس_2_كسلسكس_وتيلس_TRACE": "xls2xlsx.utils.TRACE",
}

IMPORT_MODULES = ['xls2xlsx', 'xls2xlsx.cli', 'xls2xlsx.htmlxls2xlsx', 'xls2xlsx.utils', 'xls2xlsx.xls2xlsx']
IMPORT_CHECK = r"(?<![\w.])(?:xls2xlsx)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

XLS2XLSX_HELP = [
    "# xls2xlsx - مكتبة xls2xlsx للغة APL",
]

_XLS2XLSX_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _xls2xlsx_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in XLS2XLSX_CONSTS:
        return XLS2XLSX_CONSTS[word]
    if word in XLS2XLSX_FUNCS:
        return XLS2XLSX_FUNCS[word] + (open_paren or "")
    return match.group(0)


def XLS2XLSX_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _XLS2XLSX_TOKEN.sub(_xls2xlsx_replace, text)
