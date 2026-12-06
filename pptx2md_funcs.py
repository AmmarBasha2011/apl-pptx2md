"""مولّد تلقائياً — مكتبة pptx2md لـ APL.

مكتبة pptx2md للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية pptx2md، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

PPTX2MD_FUNCS = {
    "بتكس_2_مد_أنواع_أساس_يليمينت": "pptx2md.types.BaseElement",
    "بتكس_2_مد_أنواع_باراجراف_يليمينت": "pptx2md.types.ParagraphElement",
    "بتكس_2_مد_أنواع_بارسيد_بريسينتاتيون": "pptx2md.types.ParsedPresentation",
    "بتكس_2_مد_أنواع_بوسيتيون": "pptx2md.types.Position",
    "بتكس_2_مد_أنواع_تابل_يليمينت": "pptx2md.types.TableElement",
    "بتكس_2_مد_أنواع_تيتل_يليمينت": "pptx2md.types.TitleElement",
    "بتكس_2_مد_أنواع_جينيرال_سليد": "pptx2md.types.GeneralSlide",
    "بتكس_2_مد_أنواع_سليد_نوع": "pptx2md.types.SlideType",
    "بتكس_2_مد_أنواع_قائمة_عنصر_يليمينت": "pptx2md.types.ListItemElement",
    "بتكس_2_مد_أنواع_كونفيرسيون_إعداد": "pptx2md.types.ConversionConfig",
    "بتكس_2_مد_أنواع_مولتي_كولومن_سليد": "pptx2md.types.MultiColumnSlide",
    "بتكس_2_مد_أنواع_نص_ستيل": "pptx2md.types.TextStyle",
    "بتكس_2_مد_أنواع_نص_شغّل": "pptx2md.types.TextRun",
    "بتكس_2_مد_أنواع_يليمينت_نوع": "pptx2md.types.ElementType",
    "بتكس_2_مد_أنواع_يماج_يليمينت": "pptx2md.types.ImageElement",
    "بتكس_2_مد_اوتبوتير_فورماتير": "pptx2md.outputter.Formatter",
    "بتكس_2_مد_اوتبوتير_فورماتير_أغلق": "pptx2md.outputter.Formatter.close",
    "بتكس_2_مد_اوتبوتير_فورماتير_اكتب": "pptx2md.outputter.Formatter.write",
    "بتكس_2_مد_اوتبوتير_فورماتير_اوتبوت": "pptx2md.outputter.Formatter.output",
    "بتكس_2_مد_اوتبوتير_فورماتير_بوت_بارا": "pptx2md.outputter.Formatter.put_para",
    "بتكس_2_مد_اوتبوتير_فورماتير_بوت_تابل": "pptx2md.outputter.Formatter.put_table",
    "بتكس_2_مد_اوتبوتير_فورماتير_بوت_تيتل": "pptx2md.outputter.Formatter.put_title",
    "بتكس_2_مد_اوتبوتير_فورماتير_بوت_قائمة": "pptx2md.outputter.Formatter.put_list",
    "بتكس_2_مد_اوتبوتير_فورماتير_بوت_قائمة_فوتير": "pptx2md.outputter.Formatter.put_list_footer",
    "بتكس_2_مد_اوتبوتير_فورماتير_بوت_قائمة_هيدير": "pptx2md.outputter.Formatter.put_list_header",
    "بتكس_2_مد_اوتبوتير_فورماتير_بوت_هيدير": "pptx2md.outputter.Formatter.put_header",
    "بتكس_2_مد_اوتبوتير_فورماتير_بوت_يماج": "pptx2md.outputter.Formatter.put_image",
    "بتكس_2_مد_اوتبوتير_فورماتير_جلب_اكسينت": "pptx2md.outputter.Formatter.get_accent",
    "بتكس_2_مد_اوتبوتير_فورماتير_جلب_سترونج": "pptx2md.outputter.Formatter.get_strong",
    "بتكس_2_مد_اوتبوتير_فورماتير_جلب_فورماتيد_رونس": "pptx2md.outputter.Formatter.get_formatted_runs",
    "بتكس_2_مد_اوتبوتير_فورماتير_جلب_كولوريد": "pptx2md.outputter.Formatter.get_colored",
    "بتكس_2_مد_اوتبوتير_فورماتير_جلب_هيبيرلينك": "pptx2md.outputter.Formatter.get_hyperlink",
    "بتكس_2_مد_اوتبوتير_فورماتير_جلب_يسكابيد": "pptx2md.outputter.Formatter.get_escaped",
    "بتكس_2_مد_اوتبوتير_فورماتير_فلوش": "pptx2md.outputter.Formatter.flush",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير": "pptx2md.outputter.QuartoFormatter",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_اوتبوت": "pptx2md.outputter.QuartoFormatter.output",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_بارا": "pptx2md.outputter.QuartoFormatter.put_para",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_تابل": "pptx2md.outputter.QuartoFormatter.put_table",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_تيتل": "pptx2md.outputter.QuartoFormatter.put_title",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_قائمة": "pptx2md.outputter.QuartoFormatter.put_list",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_هيدير": "pptx2md.outputter.QuartoFormatter.put_header",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_بوت_يماج": "pptx2md.outputter.QuartoFormatter.put_image",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_جلب_اكسينت": "pptx2md.outputter.QuartoFormatter.get_accent",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_جلب_سترونج": "pptx2md.outputter.QuartoFormatter.get_strong",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_جلب_كولوريد": "pptx2md.outputter.QuartoFormatter.get_colored",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_جلب_هيبيرلينك": "pptx2md.outputter.QuartoFormatter.get_hyperlink",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_جلب_يسكابيد": "pptx2md.outputter.QuartoFormatter.get_escaped",
    "بتكس_2_مد_اوتبوتير_كوارتو_فورماتير_يسك_ريبل": "pptx2md.outputter.QuartoFormatter.esc_repl",
    "بتكس_2_مد_اوتبوتير_مادوكو_فورماتير": "pptx2md.outputter.MadokoFormatter",
    "بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_بوت_بارا": "pptx2md.outputter.MadokoFormatter.put_para",
    "بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_بوت_تيتل": "pptx2md.outputter.MadokoFormatter.put_title",
    "بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_بوت_قائمة": "pptx2md.outputter.MadokoFormatter.put_list",
    "بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_بوت_يماج": "pptx2md.outputter.MadokoFormatter.put_image",
    "بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_جلب_اكسينت": "pptx2md.outputter.MadokoFormatter.get_accent",
    "بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_جلب_سترونج": "pptx2md.outputter.MadokoFormatter.get_strong",
    "بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_جلب_كولوريد": "pptx2md.outputter.MadokoFormatter.get_colored",
    "بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_جلب_هيبيرلينك": "pptx2md.outputter.MadokoFormatter.get_hyperlink",
    "بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_جلب_يسكابيد": "pptx2md.outputter.MadokoFormatter.get_escaped",
    "بتكس_2_مد_اوتبوتير_مادوكو_فورماتير_يسك_ريبل": "pptx2md.outputter.MadokoFormatter.esc_repl",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير": "pptx2md.outputter.MarkdownFormatter",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_بوت_بارا": "pptx2md.outputter.MarkdownFormatter.put_para",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_بوت_تابل": "pptx2md.outputter.MarkdownFormatter.put_table",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_بوت_تيتل": "pptx2md.outputter.MarkdownFormatter.put_title",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_بوت_قائمة": "pptx2md.outputter.MarkdownFormatter.put_list",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_بوت_يماج": "pptx2md.outputter.MarkdownFormatter.put_image",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_جلب_اكسينت": "pptx2md.outputter.MarkdownFormatter.get_accent",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_جلب_سترونج": "pptx2md.outputter.MarkdownFormatter.get_strong",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_جلب_كولوريد": "pptx2md.outputter.MarkdownFormatter.get_colored",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_جلب_هيبيرلينك": "pptx2md.outputter.MarkdownFormatter.get_hyperlink",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_جلب_يسكابيد": "pptx2md.outputter.MarkdownFormatter.get_escaped",
    "بتكس_2_مد_اوتبوتير_ماركدون_فورماتير_يسك_ريبل": "pptx2md.outputter.MarkdownFormatter.esc_repl",
    "بتكس_2_مد_اوتبوتير_ويكي_فورماتير": "pptx2md.outputter.WikiFormatter",
    "بتكس_2_مد_اوتبوتير_ويكي_فورماتير_بوت_بارا": "pptx2md.outputter.WikiFormatter.put_para",
    "بتكس_2_مد_اوتبوتير_ويكي_فورماتير_بوت_تيتل": "pptx2md.outputter.WikiFormatter.put_title",
    "بتكس_2_مد_اوتبوتير_ويكي_فورماتير_بوت_قائمة": "pptx2md.outputter.WikiFormatter.put_list",
    "بتكس_2_مد_اوتبوتير_ويكي_فورماتير_بوت_يماج": "pptx2md.outputter.WikiFormatter.put_image",
    "بتكس_2_مد_اوتبوتير_ويكي_فورماتير_جلب_اكسينت": "pptx2md.outputter.WikiFormatter.get_accent",
    "بتكس_2_مد_اوتبوتير_ويكي_فورماتير_جلب_سترونج": "pptx2md.outputter.WikiFormatter.get_strong",
    "بتكس_2_مد_اوتبوتير_ويكي_فورماتير_جلب_كولوريد": "pptx2md.outputter.WikiFormatter.get_colored",
    "بتكس_2_مد_اوتبوتير_ويكي_فورماتير_جلب_هيبيرلينك": "pptx2md.outputter.WikiFormatter.get_hyperlink",
    "بتكس_2_مد_اوتبوتير_ويكي_فورماتير_جلب_يسكابيد": "pptx2md.outputter.WikiFormatter.get_escaped",
    "بتكس_2_مد_اوتبوتير_ويكي_فورماتير_يسك_ريبل": "pptx2md.outputter.WikiFormatter.esc_repl",
    "بتكس_2_مد_بارسير_بارس": "pptx2md.parser.parse",
    "بتكس_2_مد_بارسير_بروسيس_بيكتور": "pptx2md.parser.process_picture",
    "بتكس_2_مد_بارسير_بروسيس_تابل": "pptx2md.parser.process_table",
    "بتكس_2_مد_بارسير_بروسيس_تيتل": "pptx2md.parser.process_title",
    "بتكس_2_مد_بارسير_بروسيس_شابيس": "pptx2md.parser.process_shapes",
    "بتكس_2_مد_بارسير_بروسيس_نص_بلوكس": "pptx2md.parser.process_text_blocks",
    "بتكس_2_مد_بارسير_جلب_نص_رونس": "pptx2md.parser.get_text_runs",
    "بتكس_2_مد_بارسير_هل_اكسينت": "pptx2md.parser.is_accent",
    "بتكس_2_مد_بارسير_هل_تيتل": "pptx2md.parser.is_title",
    "بتكس_2_مد_بارسير_هل_سترونج": "pptx2md.parser.is_strong",
    "بتكس_2_مد_بارسير_هل_قائمة_بلوك": "pptx2md.parser.is_list_block",
    "بتكس_2_مد_بارسير_هل_نص_بلوك": "pptx2md.parser.is_text_block",
    "بتكس_2_مد_بارسير_ونجراوب_شابيس": "pptx2md.parser.ungroup_shapes",
    "بتكس_2_مد_سجل_تقدم_تدفق_هاندلير": "pptx2md.log.TqdmStreamHandler",
    "بتكس_2_مد_سجل_تقدم_تدفق_هاندلير_يميت": "pptx2md.log.TqdmStreamHandler.emit",
    "بتكس_2_مد_سجل_سيتوب_تسجيل": "pptx2md.log.setup_logging",
    "بتكس_2_مد_مولتي_كولومن_اسيجن_شابيس": "pptx2md.multi_column.assign_shapes",
    "بتكس_2_مد_مولتي_كولومن_جلب_مولتي_كولومن_سليد_يف_بريسينت": "pptx2md.multi_column.get_multi_column_slide_if_present",
    "بتكس_2_مد_مولتي_كولومن_ف": "pptx2md.multi_column.f",
    "بتكس_2_مد_مولتي_كولومن_ف_جاوس_1": "pptx2md.multi_column.f_gauss1",
    "بتكس_2_مد_مولتي_كولومن_ف_جاوس_2": "pptx2md.multi_column.f_gauss2",
    "بتكس_2_مد_مولتي_كولومن_ف_جاوس_3": "pptx2md.multi_column.f_gauss3",
    "بتكس_2_مد_مولتي_كولومن_فيت_كولومن_موديل": "pptx2md.multi_column.fit_column_model",
    "بتكس_2_مد_مولتي_كولومن_كومبوت_بدف_وفيرلاب": "pptx2md.multi_column.compute_pdf_overlap",
    "بتكس_2_مد_مولتي_كولومن_نورمال_بدف": "pptx2md.multi_column.normal_pdf",
    "بتكس_2_مد_مولتي_كولومن_هل_تو_كولومن_نص": "pptx2md.multi_column.is_two_column_text",
    "بتكس_2_مد_مولتي_كولومن_ونجراوب_شابيس": "pptx2md.multi_column.ungroup_shapes",
    "بتكس_2_مد_وتيلس_بريبار_تيتليس": "pptx2md.utils.prepare_titles",
    "بتكس_2_مد_وتيلس_حمّل_بتكس": "pptx2md.utils.load_pptx",
    "بتكس_2_مد_وتيلس_رجب_إلى_هيكس": "pptx2md.utils.rgb_to_hex",
    "بتكس_2_مد_وتيلس_فيكس_نول_ريلس": "pptx2md.utils.fix_null_rels",
    "بتكس_2_مد_يماج_كونفيرت_ومف_إلى_بنج": "pptx2md.image.convert_wmf_to_png",
    "بتكس_2_مد_ينتري_كونفيرت": "pptx2md.entry.convert",
}

PPTX2MD_CONSTS = {
}

IMPORT_MODULES = ['pptx2md', 'pptx2md.entry', 'pptx2md.image', 'pptx2md.log', 'pptx2md.multi_column', 'pptx2md.outputter', 'pptx2md.parser', 'pptx2md.types', 'pptx2md.utils']
IMPORT_CHECK = r"(?<![\w.])(?:pptx2md)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

PPTX2MD_HELP = [
    "# pptx2md - مكتبة pptx2md للغة APL",
]

_PPTX2MD_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _pptx2md_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in PPTX2MD_CONSTS:
        return PPTX2MD_CONSTS[word]
    if word in PPTX2MD_FUNCS:
        return PPTX2MD_FUNCS[word] + (open_paren or "")
    return match.group(0)


def PPTX2MD_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _PPTX2MD_TOKEN.sub(_pptx2md_replace, text)
