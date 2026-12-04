"""مولّد تلقائياً — مكتبة docxtpl لـ APL.

مكتبة docxtpl للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية docxtpl، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

DOCXTPL_FUNCS = {
    "دوكستبل_تيمبلات_دوكس_تيمبلات": "docxtpl.template.DocxTemplate",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_اكتب_كسمل": "docxtpl.template.DocxTemplate.write_xml",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_باتش_كسمل": "docxtpl.template.DocxTemplate.patch_xml",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_بر_بروسيسينج": "docxtpl.template.DocxTemplate.pre_processing",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_بوست_بروسيسينج": "docxtpl.template.DocxTemplate.post_processing",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_بويلد_كسمل": "docxtpl.template.DocxTemplate.build_xml",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_بويلد_هيديرس_فوتيرس_كسمل": "docxtpl.template.DocxTemplate.build_headers_footers_xml",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_بويلد_ورل_يد": "docxtpl.template.DocxTemplate.build_url_id",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_جديد_سوبدوك": "docxtpl.template.DocxTemplate.new_subdoc",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_جلب_بيك_طبّق": "docxtpl.template.DocxTemplate.get_pic_map",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_جلب_جزء_كسمل": "docxtpl.template.DocxTemplate.get_part_xml",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_جلب_دوكس": "docxtpl.template.DocxTemplate.get_docx",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_جلب_كسمل": "docxtpl.template.DocxTemplate.get_xml",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_جلب_ملف_كرك": "docxtpl.template.DocxTemplate.get_file_crc",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_جلب_هيديرس_فوتيرس": "docxtpl.template.DocxTemplate.get_headers_footers",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_جلب_هيديرس_فوتيرس_ينكودينج": "docxtpl.template.DocxTemplate.get_headers_footers_encoding",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_جلب_ونديكلاريد_تيمبلات_فاريابليس": "docxtpl.template.DocxTemplate.get_undeclared_template_variables",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ريبلاك_بيك": "docxtpl.template.DocxTemplate.replace_pic",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ريبلاك_زيبنام": "docxtpl.template.DocxTemplate.replace_zipname",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ريبلاك_ميديا": "docxtpl.template.DocxTemplate.replace_media",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ريبلاك_يمبيديد": "docxtpl.template.DocxTemplate.replace_embedded",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ريسولف_ليستينج": "docxtpl.template.DocxTemplate.resolve_listing",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ريسيت_ريبلاسيمينتس": "docxtpl.template.DocxTemplate.reset_replacements",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ريندير": "docxtpl.template.DocxTemplate.render",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ريندير_بروبيرتيس": "docxtpl.template.DocxTemplate.render_properties",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ريندير_فوتنوتيس": "docxtpl.template.DocxTemplate.render_footnotes",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ريندير_كسمل_جزء": "docxtpl.template.DocxTemplate.render_xml_part",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ريندير_ينيت": "docxtpl.template.DocxTemplate.render_init",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ساف": "docxtpl.template.DocxTemplate.save",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_طبّق_تري": "docxtpl.template.DocxTemplate.map_tree",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_طبّق_هيديرس_فوتيرس_كسمل": "docxtpl.template.DocxTemplate.map_headers_footers_xml",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_فيكس_تابليس": "docxtpl.template.DocxTemplate.fix_tables",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_فيكس_دوكبر_يدس": "docxtpl.template.DocxTemplate.fix_docpr_ids",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_كسمل_إلى_نص": "docxtpl.template.DocxTemplate.xml_to_string",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_ينيت_دوكس": "docxtpl.template.DocxTemplate.init_docx",
    "دوكستبل_ريتشتيكست_ريتش_نص": "docxtpl.richtext.RichText",
    "دوكستبل_ريتشتيكست_ريتش_نص_أضف": "docxtpl.richtext.RichText.add",
    "دوكستبل_ريتشتيكست_ريتش_نص_باراجراف": "docxtpl.richtext.RichTextParagraph",
    "دوكستبل_ريتشتيكست_ريتش_نص_باراجراف_أضف": "docxtpl.richtext.RichTextParagraph.add",
    "دوكستبل_ليستينج_ليستينج": "docxtpl.listing.Listing",
    "دوكستبل_ينلين_يماج_ينلين_يماج": "docxtpl.inline_image.InlineImage",
}

DOCXTPL_CONSTS = {
    "دوكستبل_تيمبلات_TYPE_تشيكينج": "docxtpl.template.TYPE_CHECKING",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_فوتير_URI": "docxtpl.template.DocxTemplate.FOOTER_URI",
    "دوكستبل_تيمبلات_دوكس_تيمبلات_هيدير_URI": "docxtpl.template.DocxTemplate.HEADER_URI",
}

IMPORT_MODULES = ['docxtpl', 'docxtpl.inline_image', 'docxtpl.listing', 'docxtpl.richtext', 'docxtpl.template']
IMPORT_CHECK = r"(?<![\w.])(?:docxtpl)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

DOCXTPL_HELP = [
    "# docxtpl - مكتبة docxtpl للغة APL",
]

_DOCXTPL_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _docxtpl_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in DOCXTPL_CONSTS:
        return DOCXTPL_CONSTS[word]
    if word in DOCXTPL_FUNCS:
        return DOCXTPL_FUNCS[word] + (open_paren or "")
    return match.group(0)


def DOCXTPL_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _DOCXTPL_TOKEN.sub(_docxtpl_replace, text)
