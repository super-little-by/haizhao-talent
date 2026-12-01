# -*- coding: utf-8 -*-
"""从简历正文里识别第一作者论文。作者名单里第一个出现的姓名即第一作者。"""
import os
import re

import fitz
import numpy as np
from docx import Document
from PIL import Image
from pypinyin import lazy_pinyin

SYLLABLES = (
    "zhuang", "zhuan", "zhang", "zhai", "zhan", "zhao", "zheng", "zhen", "zhe", "zhuo",
    "zhong", "zhou", "zhua", "zhuai", "zhui", "zhun", "zhu", "zhi", "zong", "zou",
    "zuan", "zui", "zun", "zuo", "chuang", "chuan", "chang", "cheng", "chen", "chao",
    "chai", "chan", "chong", "chou", "chua", "chuai", "chui", "chun", "chuo", "chu",
    "chi", "cong", "cou", "cuan", "cui", "cun", "cuo", "shuang", "shuan", "shang",
    "shao", "shai", "shan", "sheng", "shen", "shei", "shou", "shua", "shuai", "shui",
    "shun", "shuo", "shu", "shi", "song", "sou", "suan", "sui", "sun", "suo", "guang",
    "guan", "gang", "geng", "gong", "guai", "kuang", "kuan", "kang", "keng", "kong",
    "kuai", "huang", "huan", "hang", "heng", "hong", "huai", "jiang", "jian", "jiong",
    "jing", "jiao", "jia", "liang", "lian", "long", "ling", "liao", "niang", "nian",
    "nong", "ning", "niao", "qiang", "qian", "qiong", "qing", "qiao", "xiang", "xian",
    "xiong", "xing", "xiao", "yang", "yuan", "yong", "ying", "yao", "wang", "weng",
    "ang", "bai", "ban", "bang", "bao", "bei", "ben", "beng", "bian", "biao", "bie",
    "bin", "bing", "cai", "can", "cang", "cao", "cen", "ceng", "cha", "che", "chi",
    "chou", "chu", "cong", "cou", "cui", "cun", "cuo", "dan", "dang", "dao", "dei",
    "den", "deng", "dia", "dian", "diao", "die", "ding", "diu", "dong", "dou", "duan",
    "dui", "dun", "duo", "eng", "fan", "fang", "fei", "fen", "feng", "fou", "gai",
    "gan", "gang", "gao", "gei", "gen", "geng", "gou", "gua", "guai", "gui", "gun",
    "guo", "hai", "han", "hao", "hei", "hen", "hong", "hou", "hua", "huai", "hui",
    "hun", "huo", "jia", "jie", "jin", "jing", "jiu", "juan", "jue", "jun", "kai",
    "kan", "kang", "kao", "ken", "keng", "kong", "kou", "kua", "kuai", "kui", "kun",
    "kuo", "lai", "lan", "lang", "lao", "lei", "leng", "lia", "lian", "liang", "liao",
    "lie", "lin", "ling", "liu", "lou", "luan", "lue", "lun", "luo", "mai", "man",
    "mang", "mao", "mei", "men", "meng", "mian", "miao", "mie", "min", "ming", "miu",
    "mou", "nai", "nan", "nang", "nao", "nei", "nen", "neng", "nian", "niang", "niao",
    "nie", "nin", "ning", "niu", "nong", "nou", "nuan", "nue", "nun", "nuo", "pai",
    "pan", "pang", "pao", "pei", "pen", "peng", "pian", "piao", "pie", "pin", "ping",
    "pou", "qia", "qian", "qiang", "qiao", "qie", "qin", "qing", "qiong", "qiu",
    "quan", "que", "qun", "ran", "rang", "rao", "ren", "reng", "rong", "rou", "rua",
    "ruan", "rui", "run", "ruo", "sai", "san", "sang", "sao", "sen", "seng", "sha",
    "shai", "shan", "shang", "shao", "she", "shei", "shen", "sheng", "shi", "shou",
    "shu", "shua", "shuai", "shuan", "shuang", "shui", "shun", "shuo", "song", "sou",
    "suan", "sui", "sun", "suo", "tai", "tan", "tang", "tao", "teng", "tian", "tiao",
    "tie", "ting", "tong", "tou", "tuan", "tui", "tun", "tuo", "wai", "wan", "wang",
    "wei", "wen", "weng", "xia", "xian", "xiang", "xiao", "xie", "xin", "xing",
    "xiong", "xiu", "xuan", "xue", "xun", "yan", "yang", "yao", "yin", "ying", "yong",
    "you", "yuan", "yue", "yun", "zai", "zan", "zang", "zao", "zei", "zen", "zeng",
    "zha", "zhai", "zhan", "zhang", "zhao", "zhe", "zhei", "zhen", "zheng", "zhi",
    "zhong", "zhou", "zhu", "zhua", "zhuai", "zhuan", "zhuang", "zhui", "zhun",
    "zhuo", "zong", "zou", "zuan", "zui", "zun", "zuo", "ai", "an", "ao", "ba", "bi",
    "bo", "bu", "ca", "ce", "ci", "cu", "da", "de", "di", "du", "ei", "en", "er",
    "fa", "fo", "fu", "ga", "ge", "gu", "ha", "he", "hu", "ji", "ju", "ka", "ke",
    "ku", "la", "le", "li", "lu", "lv", "ma", "me", "mi", "mo", "mu", "na", "ne",
    "ni", "nu", "nv", "ou", "pa", "pi", "po", "pu", "qi", "qu", "re", "ri", "ru",
    "sa", "se", "si", "su", "ta", "te", "ti", "tu", "wa", "wo", "wu", "xi", "xu",
    "ya", "ye", "yi", "yo", "yu", "za", "ze", "zi", "zu", "a", "e", "o",
)
SYLLABLE_SET = set(SYLLABLES)
SYLLABLES_LONG_FIRST = tuple(sorted(SYLLABLE_SET, key=len, reverse=True))

HEADING_CJK = re.compile(
    r"^\s*(?:代表性论文|期刊论文|学术论文|发表论文|已发表论文|论文发表|论文成果|科研论文|出版物|发表的论文)"
)
HEADING = re.compile(
    r"^\s*[^\w\u4e00-\u9fff]{0,8}\s*(?:"
    r"selected publications|representative publications|journal articles|"
    r"peer[- ]reviewed (?:publications|papers)|publication list|publications|publication|"
    r"代表性论文|期刊论文|学术论文|发表论文|已发表论文|论文专利|论文成果|科研论文|"
    r"出版物|发表的论文|论文"
    r")\b",
    re.IGNORECASE,
)
STOP = re.compile(
    r"^\s*[^\w\u4e00-\u9fff]{0,8}\s*(?:"
    r"patents?|conferences?|awards?|honou?rs?|teaching|skills|work experience|"
    r"references|education|research experience|"
    r"专利|获奖|荣誉|教学|技能|工作经历|科研项目|项目经历|教育背景|教育经历"
    r")\b",
    re.IGNORECASE,
)
UNPUBLISHED = re.compile(
    r"under review|in preparation|in revision|submitted|待投|在投|审稿|准备中|未发表|拟投稿",
    re.IGNORECASE,
)
ENTRY_SPLIT = re.compile(
    r"(?:\[\d{1,2}\]|[［【]\d{1,2}[］】]|(?:(?<=\s)|^)\d{1,2}\s*[\.、．\)）](?!\d))\s*"
)


_OCR = None
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"}


def ocr_engine():
    global _OCR
    if _OCR is None:
        from rapidocr_onnxruntime import RapidOCR

        _OCR = RapidOCR(text_score=0.15)
    return _OCR


def reread_low_score(engine, band, item, text):
    """斜体行在整页里容易认错，把这一行单独放大再认一次。"""
    score = float(item[2]) if len(item) > 2 and item[2] is not None else 1.0
    letters = re.findall(r"[A-Za-z]", text)
    xs = [point[0] for point in item[0]]
    ys = [point[1] for point in item[0]]
    wide_failure = score < 0.4 and (max(xs) - min(xs)) > 500
    if score >= 0.75 or (len(letters) < 6 and not wide_failure):
        return text
    pad = 12
    box = band.crop((
        max(0, min(xs) - pad),
        max(0, min(ys) - pad),
        min(band.size[0], max(xs) + pad),
        min(band.size[1], max(ys) + pad),
    ))
    if box.width < 30 or box.height < 10:
        return text
    box = box.resize((box.width * 2, box.height * 2), Image.Resampling.LANCZOS)
    again, _elapse = engine(np.asarray(box)[:, :, ::-1])
    pieces = []
    best = 0.0
    for part in again or []:
        piece = re.sub(r"\s+", " ", part[1] or "").strip()
        if piece:
            pieces.append(piece)
            best = max(best, float(part[2] or 0))
    alt = " ".join(pieces)
    if (
        best > score
        and len(re.findall(r"[A-Za-z]{3,}", alt)) >= 4
        and len(re.findall(r"[A-Za-z]", alt)) > len(letters) + 3
    ):
        return alt
    return text


def ocr_pil(image):
    """放大后按横条识别，并沿用识别器自己的阅读顺序。"""
    image = image.convert("RGB")
    if image.width <= 1500:
        image = image.resize((image.width * 2, image.height * 2), Image.Resampling.LANCZOS)
    width, height = image.size
    band_height = 1400
    overlap = 420
    kept = []
    top = 0
    engine = ocr_engine()
    while top < height:
        bottom = min(height, top + band_height)
        band = image.crop((0, top, width, bottom))
        result, _elapse = engine(np.asarray(band)[:, :, ::-1])
        lines = []
        for item in result or []:
            text = re.sub(r"\s+", " ", item[1] or "").strip()
            if not text:
                continue
            score = float(item[2]) if len(item) > 2 and item[2] is not None else 1.0
            recovered = reread_low_score(engine, band, item, text)
            if score < 0.4 and recovered == text:
                continue
            text = recovered
            if re.fullmatch(r"[a-z]{1,2}", text) and text not in {
                "a", "an", "as", "at", "be", "by", "in", "is", "of", "on", "or", "to", "we",
            }:
                continue
            lines.append(text)
        if kept:
            tail = kept[-16:]
            index = 0
            while index < len(lines) and lines[index] in tail:
                index += 1
            lines = lines[index:]
        kept.extend(lines)
        if bottom >= height:
            break
        top = bottom - overlap
    text = "\n".join(kept)
    text = re.sub(r"pr0visi[0o]nal", "provisional", text, flags=re.IGNORECASE)
    text = re.sub(r"\bD0[lI1]\b", "DOI", text)
    text = re.sub(r"\bUL[l1]-", "ULI-", text)
    return text


def ocr_path(path):
    with Image.open(path) as image:
        return ocr_pil(image)


def extract_pdf(path):
    doc = fitz.open(path)
    parts = []
    try:
        for page in doc:
            text = page.get_text()
            if len(text.strip()) >= 80:
                parts.append(text)
                continue
            pixmap = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            image = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)
            parts.append(ocr_pil(image))
    finally:
        doc.close()
    return "\n".join(parts)


def extract_text(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        return extract_pdf(path)
    if ext == ".docx":
        document = Document(path)
        return "\n".join(paragraph.text for paragraph in document.paragraphs)
    if ext == ".doc":
        return extract_doc(path)
    if ext in IMAGE_EXTS:
        return ocr_path(path)
    return ""


def extract_doc(path):
    try:
        import win32com.client
    except ImportError:
        return ""
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    document = None
    try:
        document = word.Documents.Open(os.path.abspath(path), ReadOnly=True)
        return document.Content.Text
    except Exception:
        return ""
    finally:
        if document is not None:
            document.Close(False)
        word.Quit()


def split_syllables(token):
    text = (token or "").lower()
    if not text or text in SYLLABLE_SET:
        return [text] if text else []
    parts = []
    index = 0
    while index < len(text):
        matched = ""
        for syllable in SYLLABLES_LONG_FIRST:
            if text.startswith(syllable, index):
                matched = syllable
                break
        if not matched:
            return [text]
        parts.append(matched)
        index += len(matched)
    if 1 < len(parts) <= 3:
        return parts
    return [text]


def _add_name_forms(found, surname, given):
    surname = surname.lower()
    given = [part.lower() for part in given if part]
    if not surname or not given:
        return
    initials = [part[0] for part in given if part]
    if given:
        found.add(" ".join(given + [surname]))
        found.add(" ".join([surname] + given))
        found.add(surname + " " + "".join(given))
        found.add("".join(given) + " " + surname)
    if initials:
        found.add(surname + " " + " ".join(initials))
        found.add(" ".join(initials + [surname]))
        found.add(surname + " " + initials[0])
        found.add(initials[0] + " " + surname)


def name_forms(display_name):
    found = set()
    chinese = "".join(re.findall(r"[\u4e00-\u9fff]", display_name or ""))
    if 2 <= len(chinese) <= 4:
        found.add(chinese)
        pieces = lazy_pinyin(chinese)
        if pieces:
            _add_name_forms(found, pieces[0], pieces[1:])
    english = re.sub(r"\([^)]*\)", " ", display_name or "")
    tokens = re.findall(r"[A-Za-z]+", english)
    if len(tokens) >= 2:
        _add_name_forms(found, tokens[-1], [piece for token in tokens[:-1] for piece in split_syllables(token)])
        _add_name_forms(found, tokens[0], [piece for token in tokens[1:] for piece in split_syllables(token)])
        found.add(" ".join(token.lower() for token in tokens))
    found.discard("")
    return found


def normalize_author(text):
    text = (text or "").lower().replace("’", "'")
    text = re.sub(r"[#*†‡∗★※0-9]", " ", text)
    text = re.sub(r"[^a-z\u4e00-\u9fff]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def looks_like_name(text):
    compact = re.sub(r"\s+", " ", text or "").strip()
    if re.fullmatch(r"[\u4e00-\u9fff]{2,4}", compact):
        return True
    words = re.findall(r"[A-Za-z]+", compact)
    if not 1 <= len(words) <= 5:
        return False
    blocked = {"the", "and", "for", "with", "from", "journal", "using", "via", "into", "under"}
    return not any(word.lower() in blocked for word in words)


def clean_author_token(text):
    return re.sub(r"[*#†‡∗★※]", "", text or "").strip(" .。")


def parenthetical_first_author(text):
    for group in re.findall(r"\(([^()]{0,240})\)", text or ""):
        if not re.search(r"\band\b|[,，]", group, flags=re.IGNORECASE):
            continue
        head = clean_author_token(re.split(r",|，|;|；|\band\b", group, maxsplit=1, flags=re.IGNORECASE)[0])
        words = re.findall(r"[A-Za-z]+", head)
        if looks_like_name(head) and len(head) <= 40 and len(words) >= 2:
            return head
    return ""


def first_author(entry):
    text = re.sub(r"\s+", " ", entry or "").strip()
    text = re.sub(r"^(?:\[\d{1,2}\]|[［【]\d{1,2}[］】]|\d{1,2}\s*[\.、．\)）]|[•●])\s*", "", text)
    matched = re.match(r"([\u4e00-\u9fff]{2,4})(?=[，,、\s]|$)", text)
    if matched and not re.match(r"[\u4e00-\u9fff]{2,4}(?:大学|学院|论文|期刊|发表|年)", text):
        return matched.group(1)
    matched = re.match(
        r"([A-Z][\w'’\-]+,\s*(?:[A-Z](?:\.-?[A-Z])?\.?\s*){1,4})",
        text,
    )
    if matched:
        return matched.group(1).strip(" ,;；")
    piece = clean_author_token(re.split(r"[,，;；]", text, maxsplit=1)[0])
    if looks_like_name(piece) and len(piece) <= 40 and len(re.findall(r"[A-Za-z]+", piece)) <= 4:
        return piece
    listed = parenthetical_first_author(text)
    if listed:
        return listed
    matched = re.match(r"((?:[A-Z][\w'’\-]+\s+){1,3}[A-Z][\w'’\-]+)\.", text)
    if matched and looks_like_name(matched.group(1)):
        return matched.group(1)
    return ""


def is_person(author, forms):
    key = normalize_author(author)
    return bool(key) and key in forms


def looks_published(entry):
    if UNPUBLISHED.search(entry or ""):
        return False
    if re.search(r"\baccepted\b|已接收", entry or "", flags=re.IGNORECASE):
        if not re.search(r"\d{2,}\s*[-–]\s*\d{2,}|,\s*\d+\s*\(|\d+\s*\(\d+\)", entry or ""):
            return False
    return re.search(r"(19|20)\d{2}", entry or "") is not None


def looks_like_citation(entry):
    if not looks_published(entry):
        return False
    if re.search(r"\bet al\b", entry, flags=re.IGNORECASE):
        return True
    if len(re.findall(r"[,，;；]", entry)) >= 2:
        return True
    if re.search(r"journal|nature|science|letters|review|acta|学报|communications|chem", entry, flags=re.IGNORECASE):
        return True
    return False


def publication_sections(text):
    lines = (text or "").splitlines()
    indexes = [
        index for index, line in enumerate(lines)
        if len(line.strip()) <= 80 and (HEADING.search(line.strip()) or HEADING_CJK.search(line.strip()))
    ]
    sections = []
    for position, start in enumerate(indexes):
        end = len(lines)
        next_heading = indexes[position + 1] if position + 1 < len(indexes) else len(lines)
        for cursor in range(start + 1, len(lines)):
            if cursor == next_heading:
                end = cursor
                break
            stripped = lines[cursor].strip()
            if re.match(r"^(?:课题|专利|实用新型|学术交流|荣誉奖励|获奖情况)", stripped):
                end = cursor
                break
            if STOP.search(stripped) and len(stripped) <= 40:
                end = cursor
                break
        sections.append("\n".join(lines[start:end]))
    return sections


def trim_profile_noise(entry):
    return re.split(
        r"邮箱|电话|手机|教育经历|教育背景|Phone\s*:|Email\s*:|E-mail\s*:|ORCID|出生日期|Curriculum Vitae|个人简历",
        entry or "",
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0].strip()


def strip_pub_heading(text):
    return re.sub(
        r"^(?:selected publications(?: and patents)?|publications and patents|"
        r"representative publications|journal articles|publication list|publications|publication)\b[:\s\-]*",
        "",
        text or "",
        count=1,
        flags=re.IGNORECASE,
    ).strip()


def split_on_next_citation(text):
    pattern = re.compile(
        r"(?<=[)）.。])\s+(?="
        r"(?:"
        r"[A-Z][\w'’\-]+(?:\s+[A-Z][\w'’\-]+){0,3}\*"
        r"|[A-Z][A-Za-z'’\-]{1,24}\s+(?:[A-Z]\.){1,4},"
        r"|[A-Z][A-Za-z'’\-]{0,24}\s+[A-Z][A-Za-z'’\-]+,"
        r"|[A-Z][\w'’\-]+,\s*[A-Z](?:\.|\s*[A-Z])"
        r"))"
    )
    return [part.strip(" ;；") for part in pattern.split(text or "") if part and len(part.strip()) > 30]


def split_entries(section):
    text = (section or "").replace("\u00ad", "")
    text = re.sub(r"([A-Za-z])-\n([A-Za-z])", r"\1\2", text)
    text = re.sub(r"[ \t]*\n[ \t]*", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    text = strip_pub_heading(text)
    parts = [strip_pub_heading(part.strip(" ;；")) for part in ENTRY_SPLIT.split(text) if part and len(part.strip()) > 30]
    bullets = [strip_pub_heading(part.strip(" ;；")) for part in re.split(r"\s*[•●·]\s+", text) if part and len(part.strip()) > 30]
    cites = [strip_pub_heading(part) for part in split_on_next_citation(text)]
    parts = [part for part in parts if len(part) > 30]
    bullets = [part for part in bullets if len(part) > 30]
    cites = [part for part in cites if len(part) > 30]
    if len(parts) >= 2:
        return parts
    if len(bullets) >= 2:
        return bullets
    if len(cites) >= 2:
        return cites
    return [text] if len(text) > 30 else []


def labeled_first_author_entries(text):
    """简历里直接写了“第一作者”的条目，即使没有作者名单也要保留。"""
    raw = re.sub(r"[ \t]*\n[ \t]*", " ", text or "")
    raw = re.sub(r"\s+", " ", raw)
    parts = re.split(r"\s*[➢►▸•●·]\s*", raw)
    found = []
    for part in parts:
        pieces = re.split(r"(?<=第一作者[）)])\s+(?=[A-Z\u4e00-\u9fff])", part)
        for piece in pieces:
            piece = piece.strip(" ;；")
            if len(piece) < 40 or "非第一作者" in piece:
                continue
            if not re.search(r"第一作者|(?<![A-Za-z])first author\b", piece, flags=re.IGNORECASE):
                continue
            if re.search(r"海报展示|墙报", piece):
                continue
            if not re.search(r"(?:19|20)\d{2}|under review|审稿", piece, flags=re.IGNORECASE):
                continue
            if len(re.findall(r"[A-Za-z]{3,}", piece)) < 4 and len(re.findall(r"[\u4e00-\u9fff]", piece)) < 8:
                continue
            found.append(piece)
    return found


def matching_papers(text, display_name):
    forms = name_forms(display_name)
    if not forms:
        return []
    found = []
    seen = set()

    def remember(entry):
        entry = re.sub(r"\s+", " ", entry).strip()
        key = entry.lower()[:180]
        if not key or key in seen:
            return
        seen.add(key)
        found.append(entry)

    def take(section):
        for entry in split_entries(section):
            entry = trim_profile_noise(entry)
            if not looks_like_citation(entry):
                continue
            author = first_author(entry)
            if not is_person(author, forms):
                continue
            remember(entry)

    sections = publication_sections(text)
    for section in sections:
        take(section)
    if not found:
        take(text or "")
    for entry in labeled_first_author_entries(text):
        entry = trim_profile_noise(entry)
        if len(entry) < 40 or entry == (display_name or "").strip():
            continue
        if not re.search(r"(?:19|20)\d{2}|under review|审稿", entry, flags=re.IGNORECASE):
            continue
        remember(entry)
    return found[:20]


def is_author_piece(segment):
    text = re.sub(r"[*†‡#※ǂ]", " ", segment or "")
    text = re.sub(r"\b(?:and|et|al)\b", " ", text, flags=re.IGNORECASE)
    words = re.findall(r"[A-Za-z][\w'’\-]*", text)
    chinese = re.findall(r"[\u4e00-\u9fff]+", text)
    if chinese and not words:
        return len("".join(chinese)) <= 4
    if not words or len(words) > 4:
        return not words
    for word in words:
        parts = [part for part in re.split(r"-", word) if part]
        if any(len(part) > 10 for part in parts):
            return False
        if any(re.match(r"[a-z]{4,}", part) for part in parts):
            return False
    return True


def drop_author_list(entry):
    if re.match(r"[A-Z\u4e00-\u9fff]", entry or ""):
        for match in re.finditer(r"(?<![A-Z])\.\s+(?=[A-Z])", entry or ""):
            left = entry[:match.start()]
            if re.search(r"(?<![A-Za-z])[a-z]{5,}", left):
                continue
            if re.search(r"[A-Z][a-z]{4,}(?:\s+[A-Z][a-z]{4,}){2,}", left):
                continue
            if len(left) > 10:
                return entry[match.end():]
    for group in re.finditer(r"\(([^()]{0,240})\)", entry or ""):
        inside = group.group(1)
        if not re.search(r"\band\b|[,，]", inside, flags=re.IGNORECASE):
            continue
        head = clean_author_token(re.split(r",|，|;|；|\band\b", inside, maxsplit=1, flags=re.IGNORECASE)[0])
        if (
            re.match(r"[A-Z]", head)
            and looks_like_name(head)
            and len(re.findall(r"[A-Za-z]+", head)) >= 2
            and group.start() > 12
        ):
            title = entry[:group.start()].strip(" .。")
            tail = entry[group.end():].strip(" ,;；")
            note = " patent" if re.search(r"专利|\bpatent\b", entry or "", flags=re.IGNORECASE) else ""
            years = re.findall(r"(?:19|20)\d{2}", entry or "")
            year = years[0] if years else ""
            return f"{title}. {tail} {year}{note}".strip()
    apa = re.search(r"[（(]((?:19|20)\d{2})[）)]\s*[\.。．]?\s*(?=[A-Z\u4e00-\u9fff])", entry or "")
    if apa and 0 < apa.start() < 220 and len(entry) - apa.end() > 8:
        head = entry[:apa.start()]
        if not re.search(r"(?<![A-Za-z])[a-z]{4,}\s+[a-z]{3,}", head):
            return entry[apa.end():].lstrip(" ,;；.。")
    matched = re.search(r"\bet\s*al\.?\s*", entry or "", flags=re.IGNORECASE)
    if matched and len(entry) - matched.end() > 12:
        return entry[matched.end():].lstrip(" ,;；.。")
    segments = re.split(r"[,，;；]", entry)
    for index, segment in enumerate(segments):
        nxt = segments[index + 1] if index + 1 < len(segments) else ""
        if is_author_piece(segment) and not re.search(r"[a-z]{4,}", nxt):
            continue
        remainder = ", ".join(part.strip() for part in segments[index:]).lstrip("* ").strip()
        if len(remainder) > 12:
            return remainder
    return entry


def polish_chunk(entry):
    years = re.findall(r"(?:19|20)\d{2}", entry or "")
    text = entry or ""
    if not re.search(r"专利号|\bWO\b|发明专利|\bpatent\b", text, flags=re.IGNORECASE):
        text = re.sub(r"\s+(?:专利|专著|综述|奖项)\s*$", "", text)
    text = drop_author_list(text)
    text = re.sub(r"([A-Za-z])-\s+(\d)", r"\1-\2", text)
    text = re.sub(r"(?<=[a-z]{3})(?=[A-Z])", " ", text)
    text = re.sub(r"(?<=[a-z]{5})(?=for\b)", " ", text)
    text = re.sub(
        r"(?i)a\s*systematic\s*review\s*and\s*meta\s*-?\s*analysis",
        "systematic review and meta-analysis",
        text,
    )
    text = re.sub(
        r"^(?:[A-Z][a-z]+\s+){0,2}[A-Z][a-z]+-[A-Z][a-z]+\s+(?=[A-Z][a-z]{3,}\s)",
        "",
        text,
    )
    text = re.sub(r"(?<=[A-Za-z]{2}[:：.。])(?=[A-Za-z\u4e00-\u9fff])", " ", text)
    text = re.sub(r"(?<=[\u4e00-\u9fff][.。：:])(?=[A-Za-z\u4e00-\u9fff])", " ", text)
    text = re.sub(
        r"(?<=[a-z])(?=anti(?:cancer|tumor|tumour|bacterial|viral|microbial|oxidant|inflammatory)\b)",
        " ",
        text,
        flags=re.IGNORECASE,
    )
    text = re.sub(r"\s+", " ", text)
    text = re.sub(r"\s+\d{1,4}\s*\(((?:19|20)\d{2})\)\s*[\d:–\-]*", r" \1", text)
    text = re.sub(r"\s*(?:IF|JIF|影响因子)\s*[:：].*$", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\s*\(?10\.\d{4,}/\S+\)?", " ", text)
    text = re.sub(r"\s*\((?:中科院|JCR|SCI|Q\d|一区|二区|三区|四区)[^)]*\)", " ", text)
    text = re.sub(r"(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])", "", text)
    text = re.sub(r"(?i)patientderived", "patient-derived", text)
    text = re.split(r"高校人才网整理|Curriculum Vitae|Page \d+ of \d+", text, maxsplit=1)[0]
    text = re.split(
        r"课题参与|国家实用新型|学术交流|专利情况|参与的科研项目|科研项目与资助|大学教学|学术会议|短期课程",
        text,
        maxsplit=1,
    )[0]
    text = re.sub(r"\s+", " ", text).strip(" ;；")
    if years and not re.search(r"(?:19|20)\d{2}", text):
        text = f"{text} {years[0]}"
    return text
