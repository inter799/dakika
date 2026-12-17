# -*- coding: utf-8 -*-
"""
文件上传 → 题目生成器（纯本地模式，无需登录、无需API）
- 内置纯本地规则生成题目（无需任何 API Key）
- 支持 txt / doc / docx / pdf / rtf / md / html / json / csv / xlsx / pptx / jpg / png / gif 等文件
"""

import os, json, re, base64, zipfile, shutil
import socket
import urllib.request
import urllib.error
import xml.etree.ElementTree as ET
from io import BytesIO
from pathlib import Path
from datetime import datetime

from flask import Flask, render_template, request, jsonify
from flask_cors import CORS

# ==================== 可选依赖检测 ====================
try:
    from docx import Document as DocxDocument
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    from PIL import Image
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

try:
    import pytesseract
    HAS_TESSERACT = True
except ImportError:
    HAS_TESSERACT = False

# PDF 解析（可选）
try:
    import PyPDF2
    HAS_PYPDF2 = True
except ImportError:
    HAS_PYPDF2 = False

try:
    import pdfplumber
    HAS_PDFPLUMBER = True
except ImportError:
    HAS_PDFPLUMBER = False

# Excel / PPT 解析（可选）
try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    from pptx import Presentation
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

# ==================== 平台检测 ====================
import platform as _platform
_IS_WINDOWS = _platform.system() == 'Windows'
_IS_SERVERLESS = bool(os.environ.get('RAILWAY_ENVIRONMENT') or os.environ.get('RENDER'))

# ==================== 初始化 ====================
app = Flask(__name__)
app.config['JSON_AS_ASCII'] = False  # 关键：确保中文JSON输出不被转义为\uXXXX
CORS(app)

# 纯本地模式：所有请求共用一个数据目录（无需登录、无用户隔离）
if _IS_SERVERLESS:
    DATA_ROOT = Path('/tmp/data')
    UPLOAD_FOLDER = Path('/tmp/uploads')
    BANK_FILE = Path('/tmp/question_bank.json')
else:
    DATA_ROOT = Path(os.environ.get('DATA_DIR', Path(__file__).parent / 'data'))
    UPLOAD_FOLDER = DATA_ROOT / 'uploads'
    BANK_FILE = DATA_ROOT / 'question_bank.json'

DATA_ROOT.mkdir(parents=True, exist_ok=True)
UPLOAD_FOLDER.mkdir(parents=True, exist_ok=True)


# ==================== 题库存储辅助（前端 localStorage 模式，服务端不再持久化） ====================
def load_bank():
    # 方案A：题库由浏览器 localStorage 管理，服务端返回空 bank（保持API兼容）
    return _new_bank()


def _new_bank():
    return {"spaces": {}, "questions": [], "next_id": 1}


def save_bank(bank):
    # 纯前端存储模式：服务端不写文件
    pass


def _generate_space_id(name):
    """根据文档名生成唯一 space_id"""
    base = re.sub(r'[^a-zA-Z0-9\u4e00-\u9fa5]', '_', name)[:30]
    ts = datetime.now().strftime('%Y%m%d%H%M%S')
    return f"{base}_{ts}"


ALLOWED_EXTENSIONS = {
    # 文本文档
    'txt', 'md', 'json', 'csv', 'xml', 'log', 'yaml', 'yml',
    # 富文本文档
    'rtf', 'html', 'htm',
    # Word
    'doc', 'docx',
    # PDF
    'pdf',
    # Excel
    'xlsx', 'xlsm', 'xls',
    # PowerPoint
    'pptx',
    # 图片
    'jpg', 'jpeg', 'png', 'bmp', 'gif'
}
MAX_FILE_SIZE = 10 * 1024 * 1024  # 10MB


def safe_filename(filename):
    """保留中文等非ASCII字符的安全文件名处理"""
    unsafe_chars = '<>:"/\\|?*'
    name = filename
    for ch in unsafe_chars:
        name = name.replace(ch, '_')
    name = name.strip(' .')
    if len(name) > 200:
        base, ext = (name.rsplit('.', 1) if '.' in name else (name, ''))
        name = base[:195] + ('.' + ext if ext else '')
    return name or 'unnamed_file'


# ==================== 文本提取 ====================
def extract_text_from_txt(filepath):
    for enc in ['utf-8', 'utf-16', 'utf-16le', 'utf-16be', 'gbk', 'gb2312', 'latin-1']:
        try:
            with open(filepath, 'r', encoding=enc) as f:
                return f.read()
        except UnicodeDecodeError:
            continue
    try:
        with open(filepath, 'r', encoding='utf-8', errors='replace') as f:
            return f.read()
    except Exception:
        return "[错误] 无法解码该文本文件"


def _is_zip_docx(filepath):
    """检测文件是否为 zip 格式的 docx（即使扩展名不是 .docx）"""
    try:
        with zipfile.ZipFile(filepath, 'r') as z:
            return 'word/document.xml' in z.namelist()
    except Exception:
        return False


def _extract_text_from_docx_xml(filepath):
    """不依赖 python-docx，直接从 zip + XML 中提取文本（兼容非标准 docx）"""
    try:
        with zipfile.ZipFile(filepath, 'r') as z:
            xml_content = z.read('word/document.xml')
        # 注册命名空间，防止解析时前缀丢失
        namespaces = {
            'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        }
        root = ET.fromstring(xml_content)
        texts = []
        # 提取所有 <w:t> 节点的文本
        for t_elem in root.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t'):
            if t_elem.text:
                texts.append(t_elem.text)
        text = ''.join(texts)
        # 将段落分隔符恢复为换行（<w:p> 代表段落）
        paragraphs = []
        for p_elem in root.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p'):
            p_texts = []
            for t_elem in p_elem.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t'):
                if t_elem.text:
                    p_texts.append(t_elem.text)
            if p_texts:
                paragraphs.append(''.join(p_texts))
        result = '\n'.join(paragraphs)
        return result if result.strip() else ""
    except Exception:
        return ""


def _extract_text_from_binary(filepath, min_length=8):
    """从任意二进制文件中提取可读文本字符串（通用最终回退）"""
    try:
        with open(filepath, 'rb') as f:
            raw = f.read()
        results = []
        # 尝试多种编码提取
        for enc in ['utf-8', 'gbk', 'gb2312', 'utf-16-le', 'utf-16-be', 'latin-1']:
            try:
                decoded = raw.decode(enc, errors='ignore')
                # 提取连续的可读字符段
                if enc.startswith('utf-16'):
                    # UTF-16 可能有大量\x00，放宽条件
                    pattern = r'[一-龥a-zA-Z0-9\s，。！？；：、""''《》（）…—.,!?;:()\[\]【】]{%d,}' % min_length
                else:
                    pattern = r'[一-龥a-zA-Z0-9\s，。！？；：、""''《》（）…—.,!?;:()\[\]【】]{%d,}' % min_length
                matches = re.findall(pattern, decoded)
                if matches:
                    results.extend(matches)
            except Exception:
                continue
        if results:
            return '\n\n'.join(results)
        return ""
    except Exception:
        return ""


def extract_text_from_docx(filepath):
    """提取 .docx 文本（兼容标准 docx、非标准 zip docx、损坏文件、扩展名错误）"""
    errors = []

    # 策略1：python-docx（标准 OOXML）
    if HAS_DOCX and _is_zip_docx(filepath):
        try:
            doc = DocxDocument(filepath)
            paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            paras.append(cell.text.strip())
            text = '\n'.join(paras)
            if text.strip():
                return text
        except Exception as e:
            errors.append(f"python-docx: {e}")

    # 策略2：直接 zip + XML 读取（python-docx 无法处理的非标准 docx）
    if _is_zip_docx(filepath):
        text = _extract_text_from_docx_xml(filepath)
        if text:
            return text
        errors.append("zip XML 解析未提取到文本")

    # 策略3：作为旧版二进制 .doc 处理（可能是 .doc 被重命名为 .docx）
    text = _extract_text_from_binary(filepath, min_length=10)
    if text and len(text) >= 100:
        return text

    # 策略4：Windows COM（Word / WPS）
    if _IS_WINDOWS:
        try:
            import pythoncom
            pythoncom.CoInitialize()
            import win32com.client as win32
            word = None
            for progid in ["Word.Application", "KWPS.Application", "WPS.Application", "Kwps.Application"]:
                try:
                    word = win32.Dispatch(progid)
                    break
                except Exception:
                    continue
            if word:
                word.Visible = False
                word.DisplayAlerts = 0
                abs_path = os.path.abspath(filepath)
                doc = word.Documents.Open(abs_path, ReadOnly=True)
                text = doc.Content.Text
                doc.Close(SaveChanges=False)
                word.Quit()
                if text and text.strip():
                    return text.strip()
            errors.append("未找到 Word/WPS COM 组件")
        except Exception as e:
            errors.append(f"COM: {e}")
        finally:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass

    # 策略5：Linux antiword
    try:
        import subprocess
        proc = subprocess.run(['antiword', str(filepath)], capture_output=True, text=True, timeout=10)
        if proc.returncode == 0 and proc.stdout.strip():
            return proc.stdout.strip()
    except (FileNotFoundError, subprocess.TimeoutExpired):
        pass
    except Exception as e:
        errors.append(f"antiword: {e}")

    err_msg = "; ".join(errors) if errors else "未知原因"
    return (f"[错误] 无法解析 Word 文档。\n"
            f"[建议] 请用 Word/WPS 打开后另存为 .docx 或 .txt 再上传。\n"
            f"[详情] {err_msg}")


def extract_text_from_doc(filepath):
    """提取 .doc 文本（兼容旧版二进制 .doc、被重命名的 docx、损坏文件）"""
    errors = []

    # 策略1：先检测是否实际为 zip 格式 docx（扩展名被错误修改）
    if _is_zip_docx(filepath):
        return extract_text_from_docx(filepath)

    # 策略2：二进制可读文本提取
    text = _extract_text_from_binary(filepath, min_length=10)
    if text and len(text) >= 100:
        return text

    # 策略3：Windows COM（Word / WPS）
    if _IS_WINDOWS:
        try:
            import pythoncom
            pythoncom.CoInitialize()
            import win32com.client as win32
            word = None
            for progid in ["Word.Application", "KWPS.Application", "WPS.Application", "Kwps.Application"]:
                try:
                    word = win32.Dispatch(progid)
                    break
                except Exception:
                    continue
            if word:
                word.Visible = False
                word.DisplayAlerts = 0
                abs_path = os.path.abspath(filepath)
                doc = word.Documents.Open(abs_path, ReadOnly=True)
                text = doc.Content.Text
                doc.Close(SaveChanges=False)
                word.Quit()
                if text and text.strip():
                    return text.strip()
            errors.append("未找到 Word/WPS COM 组件")
        except Exception as e:
            errors.append(f"COM: {e}")
        finally:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass

    # 策略4：Linux antiword
    try:
        import subprocess
        proc = subprocess.run(['antiword', str(filepath)], capture_output=True, text=True, timeout=10)
        if proc.returncode == 0 and proc.stdout.strip():
            return proc.stdout.strip()
    except (FileNotFoundError, subprocess.TimeoutExpired):
        pass
    except Exception as e:
        errors.append(f"antiword: {e}")

    err_msg = "; ".join(errors) if errors else "未知原因"
    return (f"[错误] 无法解析旧版 .doc 文件。\n"
            f"[建议] 请用 Word/WPS 打开后另存为 .docx 或 .txt 再上传。\n"
            f"[详情] {err_msg}")


def extract_text_from_image(filepath):
    if not HAS_PIL:
        return "[错误] 请安装 Pillow: pip install Pillow"
    try:
        img = Image.open(filepath)
        if img.mode != 'RGB':
            img = img.convert('RGB')
        if HAS_TESSERACT:
            text = pytesseract.image_to_string(img, lang='chi_sim+eng')
            return text if text.strip() else "[提示] 图片中未检测到文字"
        else:
            buffered = BytesIO()
            img.save(buffered, format='PNG')
            return "[IMAGE_BASE64]" + base64.b64encode(buffered.getvalue()).decode('utf-8')
    except Exception as e:
        return f"[错误] 解析图片失败: {e}"


def extract_text_from_pdf(filepath):
    """解析 PDF 文件：支持文本 PDF、加密 PDF、扫描版/图片 PDF OCR"""
    errors = []

    # 策略1：pdfplumber（最佳文本提取）
    if HAS_PDFPLUMBER:
        try:
            pages_text = []
            with pdfplumber.open(filepath) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        pages_text.append(page_text)
            text = '\n\n'.join(pages_text)
            if text.strip():
                return text
        except Exception as e:
            errors.append(f"pdfplumber: {e}")

    # 策略2：PyPDF2（支持加密 PDF 空密码解密）
    if HAS_PYPDF2:
        try:
            pages_text = []
            with open(filepath, 'rb') as f:
                reader = PyPDF2.PdfReader(f)
                # 尝试解密（空密码）
                if reader.is_encrypted:
                    try:
                        reader.decrypt('')
                    except Exception:
                        pass
                for page in reader.pages:
                    page_text = page.extract_text()
                    if page_text:
                        pages_text.append(page_text)
            text = '\n\n'.join(pages_text)
            if text.strip():
                return text
            # 有页数但无文本 → 可能是扫描版 PDF
            if len(reader.pages) > 0:
                errors.append("PyPDF2 未提取到文本（可能是扫描版图片PDF）")
            else:
                errors.append("PDF 页数为零")
        except Exception as e:
            errors.append(f"PyPDF2: {e}")

    # 策略3：OCR 扫描版 PDF（需要 PIL + pytesseract + pdf2image）
    if HAS_PIL and HAS_TESSERACT:
        try:
            from pdf2image import convert_from_path
            images = convert_from_path(filepath, dpi=200, first_page=1, last_page=min(5, 20))
            if images:
                ocr_texts = []
                for img in images:
                    if img.mode != 'RGB':
                        img = img.convert('RGB')
                    page_text = pytesseract.image_to_string(img, lang='chi_sim+eng')
                    if page_text.strip():
                        ocr_texts.append(page_text.strip())
                if ocr_texts:
                    return '\n\n'.join(ocr_texts)
        except ImportError:
            errors.append("扫描版 PDF OCR 需要 pdf2image: pip install pdf2image（还需安装 poppler）")
        except Exception as e:
            errors.append(f"PDF OCR: {e}")

    # 策略4：最终回退 - 尝试作为二进制提取（某些特殊 PDF）
    text = _extract_text_from_binary(filepath, min_length=12)
    if text and len(text) >= 100:
        return text

    err_msg = "; ".join(errors) if errors else "未知原因"
    return (f"[错误] 无法解析 PDF 文件。\n"
            f"[建议] 若是扫描版/图片PDF，请安装: pip install pdf2image pytesseract Pillow，并安装系统级 poppler 与 tesseract。\n"
            f"[详情] {err_msg}")


def extract_text_from_rtf(filepath):
    """解析 RTF 富文本格式：剥离控制符，保留可见文本"""
    try:
        with open(filepath, 'rb') as f:
            raw = f.read()
        for enc in ['utf-8', 'gbk', 'gb2312', 'latin-1']:
            try:
                text = raw.decode(enc, errors='ignore')
                break
            except Exception:
                text = ''
        if not text:
            return "[错误] 无法读取 RTF 文件"
        text = re.sub(r'\\[a-z]+\d*\s?', '', text)
        text = re.sub(r'\\[*\{\}\~\-]', '', text)
        text = re.sub(r'\{\\[^}]+\}', '', text)
        text = re.sub(r'[\{\}]', '', text)
        text = re.sub(r'\\par\b', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'\\tab\b', '\t', text, flags=re.IGNORECASE)
        text = re.sub(r'\\line\b', '\n', text, flags=re.IGNORECASE)
        text = re.sub(r'\\[0-9a-fA-F]{2}', '', text)
        text = re.sub(r'\\$', '', text)
        text = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', text)
        text = '\n'.join(line.strip() for line in text.splitlines() if line.strip())
        return text if text.strip() else "[提示] RTF 文件中未检测到文字"
    except Exception as e:
        return f"[错误] 解析 RTF 失败: {e}"


def extract_text_from_plain(filepath):
    """读取普通文本类文件：md / html / htm / json / csv / xml / log / yaml / yml"""
    try:
        with open(filepath, 'rb') as f:
            raw = f.read()
        for enc in ['utf-8', 'gbk', 'gb2312', 'latin-1']:
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                text = raw.decode('utf-8', errors='replace')
        return text
    except Exception as e:
        return f"[错误] 读取文本文件失败: {e}"


def extract_text_from_xlsx(filepath):
    """解析 Excel 表格文件（.xlsx / .xlsm），支持损坏文件回退"""
    if not HAS_OPENPYXL:
        return "[错误] 请安装 openpyxl: py -m pip install openpyxl"
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
        lines = []
        for sheet in wb.worksheets:
            for row in sheet.iter_rows(values_only=True):
                row_text = ' '.join(str(cell) for cell in row if cell is not None)
                if row_text.strip():
                    lines.append(row_text)
        text = '\n'.join(lines)
        if text.strip():
            return text
    except Exception:
        pass

    # 回退：openpyxl 失败时尝试 zip + XML 读取（兼容损坏文件）
    try:
        with zipfile.ZipFile(filepath, 'r') as z:
            sheets = [n for n in z.namelist() if n.startswith('xl/worksheets/sheet') and n.endswith('.xml')]
            texts = []
            for sheet_path in sorted(sheets):
                xml_content = z.read(sheet_path)
                root = ET.fromstring(xml_content)
                # OOXML Spreadsheet 命名空间
                ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
                for row_elem in root.iter(f'{{{ns}}}row'):
                    row_texts = []
                    for cell_elem in row_elem.iter(f'{{{ns}}}c'):
                        # 获取 <v> 或 <is><t> 中的文本
                        v_elem = cell_elem.find(f'{{{ns}}}v')
                        if v_elem is not None and v_elem.text:
                            row_texts.append(v_elem.text)
                        else:
                            is_elem = cell_elem.find(f'{{{ns}}}is')
                            if is_elem is not None:
                                t_elem = is_elem.find(f'{{{ns}}}t')
                                if t_elem is not None and t_elem.text:
                                    row_texts.append(t_elem.text)
                    if row_texts:
                        texts.append(' '.join(row_texts))
            result = '\n'.join(texts)
            if result.strip():
                return result
    except Exception:
        pass

    # 最终回退：二进制文本提取
    text = _extract_text_from_binary(filepath, min_length=8)
    if text and len(text) >= 50:
        return text

    return "[提示] Excel 文件中未检测到文字，或文件已损坏"


def extract_text_from_pptx(filepath):
    """解析 PowerPoint 演示文稿（.pptx），支持损坏文件回退"""
    if not HAS_PPTX:
        return "[错误] 请安装 python-pptx: py -m pip install python-pptx"
    try:
        prs = Presentation(filepath)
        texts = []
        for slide_idx, slide in enumerate(prs.slides, 1):
            for shape in slide.shapes:
                if hasattr(shape, 'text') and shape.text.strip():
                    texts.append(shape.text.strip())
        text = '\n\n'.join(texts)
        if text.strip():
            return text
    except Exception:
        pass

    # 回退：python-pptx 失败时尝试 zip + XML 读取（兼容损坏文件）
    try:
        with zipfile.ZipFile(filepath, 'r') as z:
            slides = [n for n in z.namelist() if n.startswith('ppt/slides/slide') and n.endswith('.xml')]
            texts = []
            for slide_path in sorted(slides):
                xml_content = z.read(slide_path)
                root = ET.fromstring(xml_content)
                # DrawingML 命名空间
                ns_a = 'http://schemas.openxmlformats.org/drawingml/2006/main'
                for t_elem in root.iter(f'{{{ns_a}}}t'):
                    if t_elem.text:
                        texts.append(t_elem.text)
            result = '\n'.join(texts)
            if result.strip():
                return result
    except Exception:
        pass

    # 最终回退：二进制文本提取
    text = _extract_text_from_binary(filepath, min_length=8)
    if text and len(text) >= 50:
        return text

    return "[提示] PPT 中未检测到文字，或文件已损坏"


def extract_text_from_xls(filepath):
    """旧版 .xls 二进制格式：尝试提取可读文本"""
    # 旧版 .xls 不是 zip 格式，openpyxl 不支持，只能尝试二进制提取
    text = _extract_text_from_binary(filepath, min_length=8)
    if text and len(text) >= 50:
        return text
    return "[错误] 无法解析旧版 .xls 文件。请用 Excel/WPS 打开后另存为 .xlsx 再上传。"


def extract_text(filepath, original_filename):
    ext = original_filename.rsplit('.', 1)[1].lower() if '.' in original_filename else ''
    handlers = {
        'docx': extract_text_from_docx,
        'doc': extract_text_from_doc,
        'pdf': extract_text_from_pdf,
        'rtf': extract_text_from_rtf,
        'xlsx': extract_text_from_xlsx,
        'xlsm': extract_text_from_xlsx,
        'pptx': extract_text_from_pptx,
        'jpg': extract_text_from_image, 'jpeg': extract_text_from_image,
        'png': extract_text_from_image, 'bmp': extract_text_from_image,
        'gif': extract_text_from_image,
        'txt': extract_text_from_plain,
        'md': extract_text_from_plain,
        'json': extract_text_from_plain,
        'csv': extract_text_from_plain,
        'xml': extract_text_from_plain,
        'log': extract_text_from_plain,
        'yaml': extract_text_from_plain,
        'yml': extract_text_from_plain,
        'html': extract_text_from_plain,
        'htm': extract_text_from_plain,
    }
    return handlers.get(ext, lambda _: f"[错误] 不支持 .{ext} 格式")(filepath)


# ==================== 文本规范化 ====================
_WPS_MARKER_RE = re.compile(r'WpsCustomData', re.IGNORECASE)
_WPS_SIG_RE = re.compile(r'(?:^|\s)\d+\.\d{3,}\s+(?=[0-9A-Fa-f]{16,}\b)')
_BASE64_HINT_RE = re.compile(r'(?<![A-Za-z0-9+/=])eyJ[A-Za-z0-9+/]{12,}={0,2}')
_HEX_BLOB_RE = re.compile(r'(?<![0-9A-Fa-f])[0-9A-Fa-f]{32,}(?![0-9A-Fa-f])')


def _is_noise_blob(tok):
    """判断 token 是否像编码/哈希/云文档ID 等元数据垃圾（而不是正常题目文本）"""
    core = tok.strip('.,;:()[]{}<>"\'')
    if len(core) < 20 or len(core) > 600:
        return False
    if not re.fullmatch(r'[A-Za-z0-9+/=_-]+', core):
        return False
    if len(set(core.lower())) <= 3:
        return False
    digits = sum(ch.isdigit() for ch in core)
    alpha = sum(ch.isalpha() for ch in core)
    upper = sum(ch.isupper() for ch in core)
    lower = sum(ch.islower() for ch in core)
    if alpha < 8 or digits < 2:
        return False
    return (upper >= 3 or lower >= 3)


def sanitize_extracted_text(text):
    """清除 WPS / Word / PDF 提取时混入的元数据乱码（WpsCustomData、base64、哈希、版本号等）"""
    if not text:
        return text
    text = str(text).replace('\r\n', '\n').replace('\r', '\n')
    # 去除不可见控制字符（保留换行和制表符）
    text = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]', '', text)
    out_lines = []
    for line in text.split('\n'):
        if _WPS_MARKER_RE.search(line):
            # "WpsCustomData 期末复习题 选择题" → 保留有意义的标题部分
            rest = _WPS_MARKER_RE.sub(' ', line)
            rest = re.sub(r'\s+', ' ', rest).strip()
            if rest:
                out_lines.append(rest)
            continue
        if not line.strip():
            out_lines.append('')
            continue
        if _WPS_SIG_RE.search(line) or _BASE64_HINT_RE.search(line) or _HEX_BLOB_RE.search(line) or any(_is_noise_blob(t) for t in line.split()):
            # 元数据噪声行：丢弃整行；若同一行还残留中文（如标题），仅保留中文部分
            tokens = [t for t in line.split() if not _is_noise_blob(t) and not re.fullmatch(r'\d+\.\d{3,}', t)]
            rest = ' '.join(tokens).strip()
            if len(re.findall(r'[\u4e00-\u9fff]', rest)) >= 2:
                out_lines.append(rest)
            continue
        out_lines.append(line)
    result = '\n'.join(out_lines)
    # 去掉只包含版本号的孤立行
    result = re.sub(r'(?m)^\s*\d+\.\d{3,}\s*$\n?', '', result)
    result = re.sub(r'\n{3,}', '\n\n', result)
    return result.strip('\n')


def normalize_text(text):
    if not text:
        return text
    text = sanitize_extracted_text(text)
    text = text.translate(str.maketrans(
        'ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ'
        'ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ'
        '０１２３４５６７８９',
        'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
        'abcdefghijklmnopqrstuvwxyz'
        '0123456789'
    ))
    text = text.replace('．', '.').replace('：', ':').replace('，', ',')
    text = text.replace('（', '(').replace('）', ')').replace('【', '[').replace('】', ']')
    text = text.replace('《', '<').replace('》', '>').replace('；', ';')
    text = text.replace('？', '?').replace('！', '!').replace('～', '~')
    text = text.replace('\u3000', ' ')
    text = text.replace('\r\n', '\n').replace('\r', '\n')
    text = re.sub(r'\n{3,}', '\n\n', text)
    lines = [line.strip() for line in text.split('\n')]
    text = '\n'.join(lines)
    return text


# ==================== 题目识别与解析 ====================
_Q_NUM_PAT = (
    r'(?:\d+(?:[\.．](?!\d)|[、\)）])'
    r'|[(（]\s*\d+\s*[)）]'
    r'|第\s*\d+\s*题'
    r'|第\s*[一二三四五六七八九十]+\s*题)'
)
_Q_LINE_START_RE = re.compile(r'^[ \t]*(?:' + _Q_NUM_PAT + r')\s*')
_Q_SPLIT = re.compile(r'(?:^|\n)[ \t]*(?:' + _Q_NUM_PAT + r')\s*')

_HEADING_TYPE_WORDS = (
    (r'多选|不定项', 'multi'),
    (r'单选|选择', 'choice'),
    (r'判断', 'tf'),
    (r'填空', 'fill'),
    (r'简答|问答|论述|计算|名词解释|综合|应用|证明|案例|编程|翻译|材料分析|分析题', 'essay'),
)
_SUBJECTIVE_WORDS_RE = re.compile(r'计算题|简答题|问答题|论述题|名词解释|综合题|应用题|证明题|案例分析|编程题|材料题|翻译题')
_SUBJECTIVE_CUE_RE = re.compile(r'[？?]|请(?:简述|说明|计算|分析|论述|写出|求)|试(?:述|求|计算|证明|说明)|简述|论述|试求|计算|证明|求解|写出|画图|设计')


def _detect_heading(line):
    """识别大题/题型标题：返回 ('type', 题型, 标题) / ('group', 标题) / None"""
    s = (line or '').strip()
    if not s or len(s) > 48:
        return None
    if re.match(r'^[A-Ea-e][\.、．\)）]', s):
        return None
    if _Q_LINE_START_RE.match(s):
        return None
    core = re.sub(r'^[（(]?\s*(?:[一二三四五六七八九十]+|\d+)\s*[)）]?\s*[、\.．:：]?\s*', '', s).strip()
    if not core:
        return None
    # 分组标题：题型一：凯撒密码 / 专题二 xxx / （一）xxx
    if re.match(r'^(?:题型|类型|专题|模块|考点|知识点|第[一二三四五六七八九十\d]+类)\s*[一二三四五六七八九十\d]*\s*(?:[:：、\.．\s]|$)', s):
        return ('group', core if core else s)
    if re.match(r'^[（(]\s*[一二三四五六七八九十\d]+\s*[)）]\s*\S', s) and not re.search(r'[？?]', s):
        if len(core) <= 24 and not _SUBJECTIVE_CUE_RE.search(core) and not re.search(r'[。；;]', core):
            return ('group', core)
    if len(core) <= 24 and not re.search(r'[？?。；;]', core):
        for pat, qtype in _HEADING_TYPE_WORDS:
            if re.search(pat, core):
                return ('type', qtype, core)
    if len(s) <= 24 and not re.search(r'[？?。；;]', s):
        for pat, qtype in _HEADING_TYPE_WORDS:
            if re.search(pat, s) and re.search(r'复习题|试题|练习题|习题|题库|测验|考试|作业|大题|题型|专项|章节', s):
                return ('type', qtype, s)
    return None

_OPT_RE = re.compile(r'([A-E])[\.、．\)）]\s*')
_OPT_PAREN_RE = re.compile(r'[（(]\s*([A-E])\s*[)）]\s*')
_STEM_INLINE_ANSWER_RE = re.compile(
    r'[（(]\s*([A-Ea-e]+)\s*[)）]|'
    r'【\s*答案\s*[：:]\s*([A-Ea-e]+)\s*】|'
    r'[（(]\s*(正确|错误|对|错)\s*[)）]',
    re.IGNORECASE
)

_ANS_RE = re.compile(
    r'(?:标准答案|正确答案|参考答案|答案|建议答案|正确选项)'
    r'[是为]?\s*[：:]\s*[（(]?\s*'
    r'([A-Ea-e]+(?:[、，,\s/]+[A-Ea-e]+)*)\s*[)）]?'
    r'|(?:标准答案|正确答案|参考答案|答案|建议答案)[是为]?\s*[：:]\s*(正确|错误|对|错)'
    r'|[【\[]\s*(?:标准答案|正确答案|参考答案|答案)\s*[】\]]\s*[（(]?\s*([A-Ea-e]+)\s*[)）]?',
    re.IGNORECASE
)
_ANS_TF_RE = re.compile(r'(?:答案|正确答案)[：:是为]?\s*(正确|错误|对|错)')
_ANS_LETTER_RE = re.compile(r'(?:答案|正确答案|参考答案)[：:是为]?\s*[（(]?\s*([A-Ea-e]+)\s*[)）]?')


def _count_question_numbers(text):
    return len(_Q_SPLIT.findall(text))


def detect_existing_questions(text):
    if not text or len(text) < 20:
        return False, 0, ''
    q_count = _count_question_numbers(text)
    if q_count < 1:
        return False, 0, ''
    opt_count = len(_OPT_RE.findall(text)) + len(_OPT_PAREN_RE.findall(text))
    ans_count = len(_ANS_RE.findall(text)) + len(_ANS_TF_RE.findall(text))
    if q_count >= 1 and (opt_count >= 2 or ans_count >= 1):
        if opt_count >= ans_count:
            return True, q_count, 'choice'
        return True, q_count, 'mixed'
    # 主观题文档（计算题/简答题/论述题等）：没有选项和答案，但有大题标题或主观题提示
    if q_count >= 1 and _SUBJECTIVE_WORDS_RE.search(text):
        return True, q_count, 'essay'
    if q_count >= 2:
        cues = len(_SUBJECTIVE_CUE_RE.findall(text))
        if cues >= 2:
            return True, q_count, 'essay'
    return False, 0, ''


def parse_questions_from_text(text, question_type='choice'):
    """按题号 / 大题标题逐行切分，支持客观题与主观题（计算题、简答题等）"""
    if not text or not text.strip():
        return []
    lines = text.split('\n')
    blocks = []  # [(hint_type, section_label, context_text, block_text)]
    has_numbered = False

    section_type = None
    section_label = ''
    group_label = ''
    preamble_lines = []
    block_lines = []
    block_hint = None
    block_section = ''
    block_context = ''

    def flush_block():
        nonlocal block_lines
        if block_lines:
            body = '\n'.join(block_lines).strip()
            if body:
                blocks.append((block_hint, block_section, block_context, body))
        block_lines = []

    for line in lines:
        stripped = line.strip()
        m = _Q_LINE_START_RE.match(line)
        if m and stripped:
            flush_block()
            has_numbered = True
            block_hint = section_type
            parts = [p for p in (section_label, group_label) if p]
            block_section = ' / '.join(parts)
            block_context = '\n'.join(preamble_lines).strip()[:1500]
            block_lines = [line[m.end():]]
            continue
        h = _detect_heading(stripped) if stripped else None
        if h:
            flush_block()
            if h[0] == 'type':
                section_type = h[1]
                section_label = h[2][:40]
                group_label = ''
            else:
                group_label = h[1][:40]
            preamble_lines = []
            continue
        if block_lines:
            block_lines.append(line)
        elif stripped:
            preamble_lines.append(stripped)
    flush_block()

    if not has_numbered or not blocks:
        q = _parse_one_block(text.strip(), 1, hint_type=section_type)
        return [q] if q else []

    questions = []
    q_num = 0
    for hint, sec, ctx, body in blocks:
        if len(body.strip()) < 2:
            continue
        q_num += 1
        q = _parse_one_block(body, q_num, hint_type=hint, section=sec, context=ctx)
        if q:
            questions.append(q)

    if not questions:
        questions = _parse_tf_questions(text)

    return questions


def _looks_like_noise(stem):
    """判断题干是否像机器码/乱码噪声（应丢弃，而不是当成题目）"""
    s = (stem or '').strip()
    if len(s) < 2:
        return True
    cjk = len(re.findall(r'[\u4e00-\u9fff]', s))
    if cjk == 0:
        ascii_letters = len(re.findall(r'[A-Za-z]', s))
        tokens = [t for t in re.split(r'\s+', s) if t]
        if ascii_letters < 3 and not re.search(r'[？?]', s):
            return True
        if len(tokens) == 1 and len(s) >= 16 and sum(ch.isdigit() for ch in s) >= 4:
            return True
    return False


def _parse_one_block(block, q_id, hint_type=None, section='', context=''):
    if len(block) < 2:
        return None
    is_essay_hint = (hint_type == 'essay')

    answer = ''
    ans_pos = len(block)

    if not is_essay_hint:
        inline_m = _STEM_INLINE_ANSWER_RE.search(block)
        if inline_m:
            raw = inline_m.group(1) or inline_m.group(2) or inline_m.group(3)
            raw = (raw or '').strip()
            text_before = block[:inline_m.start()]
            if re.search(r'[A-E][\.、．\)）]', text_before[-200:] if len(text_before) > 200 else text_before):
                answer = ''
            else:
                if raw in ('正确', '对'):
                    answer = '正确'
                elif raw in ('错误', '错'):
                    answer = '错误'
                else:
                    letters = sorted(set(re.findall(r'[A-Ea-e]', raw)))
                    answer = ''.join(letters).upper()
                block = block[:inline_m.start()] + block[inline_m.end():]

    if not answer and not is_essay_hint:
        m_ans = _ANS_RE.search(block)
        if m_ans:
            raw = m_ans.group(1) or m_ans.group(3) or ''
            tf = m_ans.group(2) or ''
            if tf:
                answer = '正确' if tf in ('正确', '对') else '错误'
            elif raw:
                answer = ''.join(re.findall(r'[A-Ea-e]', raw)).upper()
                if len(answer) > 1:
                    answer = ''.join(sorted(set(answer)))
            if answer:
                ans_pos = m_ans.start()

    if not answer and not is_essay_hint:
        m_tf = _ANS_TF_RE.search(block)
        if m_tf:
            tf = m_tf.group(1)
            answer = '正确' if tf in ('正确', '对') else '错误'
            ans_pos = m_tf.start()

    options = []
    opt_start = len(block)

    if not is_essay_hint:
        for m in _OPT_RE.finditer(block):
            if m.start() >= ans_pos:
                break
            letter = m.group(1).upper()
            opt_start = min(opt_start, m.start())
            content_start = m.end()
            next_m = _OPT_RE.search(block, content_start)
            content_end = next_m.start() if (next_m and next_m.start() < ans_pos) else ans_pos
            content = block[content_start:content_end].strip()
            options.append((letter, content))

        if not options:
            for m in _OPT_PAREN_RE.finditer(block):
                if m.start() >= ans_pos:
                    break
                letter = m.group(1).upper()
                opt_start = min(opt_start, m.start())
                content_start = m.end()
                next_m = _OPT_PAREN_RE.search(block, content_start)
                content_end = next_m.start() if (next_m and next_m.start() < ans_pos) else ans_pos
                content = block[content_start:content_end].strip()
                options.append((letter, content))

    if options:
        stem = block[:opt_start]
    else:
        stem = block[:ans_pos] if ans_pos < len(block) else block

    subjective_like = is_essay_hint or (not options)
    stem = _clean_stem(stem, essay=subjective_like)

    # 从主观题文本中拆出“参考答案：xxx”（如果文档附带）
    ref_answer = ''
    if subjective_like:
        m_ref = re.search(r'(?m)^\s*(?:【\s*)?(?:参考|标准|正确)?答案\s*(?:】)?\s*[：:]\s*(.+?)\s*$', stem)
        if not m_ref:
            m_ref = re.search(r'(?:参考|标准|正确)?答案\s*[：:]\s*([^\n]+)$', stem)
        if m_ref and not re.fullmatch(r'[A-Ea-e]+|正确|错误|对|错', m_ref.group(1).strip()):
            ref_answer = m_ref.group(1).strip()
            stem = stem[:m_ref.start()].strip()
            stem = _clean_stem(stem, essay=True)

    if _looks_like_noise(stem):
        return None

    qtype = _detect_type(block, answer, options)

    if hint_type == 'essay':
        answer = ref_answer
        qtype = 'essay'
    elif hint_type == 'multi' and options and len(options) >= 2:
        qtype = 'multi'
    elif hint_type == 'tf' and options and len(options) <= 2:
        qtype = 'tf'
    elif hint_type == 'fill' and not options:
        qtype = 'fill'
        if ref_answer:
            answer = ref_answer
    elif hint_type == 'choice' and options:
        if qtype != 'multi':
            qtype = 'choice'

    if not options and qtype in ('choice', 'multi') and hint_type != 'essay':
        # 没有选项的题目不是选择题：按主观题处理，避免伪造“选项A/B/C/D”
        qtype = 'essay'

    if qtype == 'essay' and ref_answer:
        answer = ref_answer

    opt_list = [f'{letter}. {content}' for letter, content in options]

    if qtype == 'essay':
        stem = re.sub(r'[\s✓✔√]+$', '', stem.strip())
        if not stem or len(stem) < 2:
            return None
        result = {
            'id': q_id,
            'type': 'essay',
            'stem': stem.strip(),
            'options': [],
            'answer': answer or '',
            'analysis': '',
        }
        if not answer:
            result['needs_ai'] = True
        if section:
            result['section'] = section
        if context:
            result['context'] = context
        return result

    if qtype == 'fill':
        opt_list = []

    if qtype in ('choice', 'multi') and not opt_list:
        # 兜底：依然是“没有选项的选择题”→ 按主观题处理
        result = {
            'id': q_id, 'type': 'essay', 'stem': stem.strip(), 'options': [],
            'answer': '', 'analysis': '', 'needs_ai': True,
        }
        if section:
            result['section'] = section
        if context:
            result['context'] = context
        return result

    answer_guessed = False
    if not answer and qtype in ('choice', 'multi', 'tf'):
        answer_guessed = True
        if qtype == 'tf':
            answer = '正确' if q_id % 2 == 0 else '错误'
        else:
            answer = options[0][0] if options else 'A'

    analysis = _gen_analysis(qtype, stem, answer, opt_list) if qtype != 'fill' else ''

    result = {
        'id': q_id,
        'type': qtype,
        'stem': stem.strip(),
        'options': opt_list,
        'answer': answer,
        'analysis': analysis,
    }
    if answer_guessed:
        result['answer_guessed'] = True
    if qtype == 'fill' and not answer:
        result['needs_ai'] = True
    if section:
        result['section'] = section
    if context:
        result['context'] = context
    return result


def _clean_stem(stem, essay=False):
    if essay:
        stem = re.sub(r'[\s✓✔√]+$', '', stem.strip())
        stem = re.sub(r'[ \t]+', ' ', stem)
        stem = re.sub(r'\n{3,}', '\n\n', stem).strip()
        return stem.rstrip('.,，。、;；:：')
    stem = _ANS_RE.sub('', stem)
    stem = _ANS_TF_RE.sub('', stem)
    stem = _ANS_LETTER_RE.sub('', stem)
    stem = _STEM_INLINE_ANSWER_RE.sub('', stem)
    stem = _OPT_RE.sub(' ', stem)
    stem = _OPT_PAREN_RE.sub(' ', stem)
    stem = re.sub(r'\s+[（(]?\s*[A-Ea-e]\s*[)）]?\s*$', '', stem)
    stem = re.sub(r'(?:标准答案|正确答案|参考答案|答案|建议答案)\s*[：:是为]?\s*$', '', stem)
    stem = re.sub(r'\s+', ' ', stem)
    stem = stem.strip().rstrip('.,，。、;；:：')
    return stem


def _detect_type(block, answer, options):
    if len(options) == 2:
        texts = ' '.join(o[1] for o in options if isinstance(o, tuple) and len(o) > 1)
        if re.search(r'正确|错误|对|错', texts):
            if answer in ('正确', '错误', '对', '错'):
                return 'tf'

    if len(answer) >= 2 and re.match(r'^[A-E]+$', answer):
        return 'multi'

    if re.search(r'多选|不定项|多项|至少.*选|选出.?包括', block):
        return 'multi'

    if len(options) >= 5 and len(answer) >= 2 and re.match(r'^[A-E]+$', answer):
        return 'multi'

    return 'choice'


def _gen_analysis(qtype, stem, answer, opt_list):
    if not opt_list:
        return '请参考原文内容。'

    ans_letters = list(answer) if answer else []
    correct_texts = []
    for opt in opt_list:
        parts = opt.split('.', 1) if '.' in opt else (opt[:1], opt[1:])
        letter = parts[0].strip()
        content = parts[1].strip() if len(parts) > 1 else opt
        if letter in ans_letters:
            correct_texts.append(content)

    correct_str = '；'.join(correct_texts[:3]) if correct_texts else '相关选项'

    if qtype == 'tf':
        state = '符合' if answer == '正确' else '不符合'
        return f'该陈述{state}原文内容。'
    elif qtype == 'multi':
        return f'本题为多选题，共 {len(ans_letters)} 个正确选项。正确答案 {answer}：{correct_str}。'
    else:
        return f'正确答案为 {answer}：{correct_str}。'


def _parse_tf_questions(text):
    questions = []

    blocks = re.split(
        r'(?:^|\n)\s*(?:\d+[\.、．\)]\s*|[(（]\d+[)）]\s*|第[一二三四五六七八九十\d]+题\s*)',
        text
    )
    if len(blocks) < 2:
        return []

    for idx, block in enumerate(blocks[1:], start=1):
        block = block.strip()
        if not block or len(block) < 8:
            continue

        answer = ""
        ans_patterns = [
            r'(?:答案|正确答案)[：:是为]?\s*(正确|错误|对|错|True|False|T|F)',
            r'[（(]\s*(正确|错误|对|错|[×✓✔✗✘√])\s*[)）]',
            r'(正确|错误|对|错)\s*[（(]\s*[)）]',
        ]
        for pat in ans_patterns:
            m = re.search(pat, block)
            if m:
                raw = m.group(1)
                if raw in ('正确', '对', '✓', '✔', '√', 'True', 'T', 'true', 't'):
                    answer = "正确"
                elif raw in ('错误', '错', '×', '✗', '✘', 'False', 'F', 'false', 'f'):
                    answer = "错误"
                break

        stem = block
        for pat in ans_patterns:
            stem = re.sub(pat, '', stem).strip()
        stem = re.sub(r'\s*[（(]\s*[)）]\s*', '', stem).strip()

        if not stem or len(stem) < 4:
            continue

        analysis = ""
        am = re.search(r'(?:解析|分析)[：:]\s*(.+?)(?=\n|$)', block)
        if am:
            analysis = am.group(1).strip()

        questions.append({
            "id": len(questions) + 1,
            "type": "tf",
            "stem": stem,
            "answer": answer if answer else ("正确" if idx % 2 == 0 else "错误"),
            "analysis": analysis if analysis else "从原文解析提取"
        })

    return questions


def _guess_answer(options):
    return options[0][0] if options else "A"


# ==================== 智能题数估算 ====================
def estimate_question_count(text, max_count=50):
    text_len = len(text)
    sentences = re.split(r'[。！？\n；;]+', text)
    sentence_count = len([s for s in sentences if len(s.strip()) >= 10])
    estimated = max(3, min(max_count, sentence_count // 2))
    return estimated


# ==================== 纯本地模式（无需API） ====================
def _split_sentences(text):
    sents = re.split(r'[。！？\n；;]+', text)
    return [s.strip() for s in sents if len(s.strip()) >= 12]


def _extract_keywords(text, topn=5):
    cn_words = re.findall(r'[\u4e00-\u9fa5]{2,4}', text)
    en_words = re.findall(r'[a-zA-Z]{3,}', text)
    all_words = cn_words + en_words

    freq = {}
    for w in all_words:
        if w.lower() not in {'这是', '不是', '一个', '可以', '进行', '使用', '没有',
                              '他们', '我们', '这个', '那个', '什么', '因为', '所以',
                              '而且', '但是', '如果', '就是', '已经', '还是', '或者'}:
            freq[w] = freq.get(w, 0) + 1

    sorted_words = sorted(freq.items(), key=lambda x: x[1], reverse=True)
    return [w for w, _ in sorted_words[:topn]]


def _extract_numbers(text):
    patterns = [
        r'(\d+\.?\d*\s*[%％])',
        r'(\d{4}\s*年)',
        r'([约近超达]?\s*\d+\.?\d*\s*[万亿千百]?\s*[个只条项次元美元吨米克])'
    ]
    results = []
    for p in patterns:
        results.extend(re.findall(p, text))
    return results[:5]


def generate_choice_local(text, count):
    sents = _split_sentences(text)
    if not sents:
        return []

    keywords = _extract_keywords(text, 10)
    numbers = _extract_numbers(text)

    max_q = min(len(sents), 50) if count == 0 else min(count, len(sents))

    questions = []
    for i in range(max_q):
        sent = sents[i % len(sents)]
        words = re.findall(r'[\u4e00-\u9fa5a-zA-Z]{2,}', sent)
        if not words:
            words = re.findall(r'\S+', sent)
        if not words:
            words = ['核心要素']

        kw = words[i % len(words)]

        templates = [
            {
                "stem": f'根据原文内容，"{sent[:45]}..."，以下哪项说法是正确的？',
                "options": [
                    f"A. {kw}是核心要素",
                    f"B. 相关内容与{kw}无关",
                    f"C. 以上说法均不正确",
                    f"D. 需要结合上下文综合判断"
                ],
                "answer": "A",
                "analysis": f'原文"{sent[:80]}..."明确指出{kw}的关键地位。'
            },
            {
                "stem": f'"{sent[:45]}..."，在这段内容中主要强调的是？',
                "options": [
                    f"A. 方法论的重要性",
                    f"B. {kw}的核心作用",
                    f"C. 外部因素的影响",
                    f"D. 历史背景的分析"
                ],
                "answer": "B",
                "analysis": f'内容重点围绕"{kw}"展开论述。'
            },
            {
                "stem": f'以下哪项最符合原文中"{sent[:35]}..."的表述？',
                "options": [
                    f"A. 原文明确否定此观点",
                    f"B. {kw}在其中起决定性作用",
                    f"C. 没有足够信息判断",
                    f"D. 此观点需要更多证据支持"
                ],
                "answer": "B",
                "analysis": f'根据上下文，"{kw}"是核心概念。'
            },
            {
                "stem": f'关于"{sent[:45]}..."，以下理解最准确的是？',
                "options": [
                    f"A. 该描述主要指{kw}",
                    f"B. 该描述缺乏明确指向",
                    f"C. 该描述与主题无关",
                    f"D. 该描述存在歧义"
                ],
                "answer": "A",
                "analysis": f'综合分析，原文讨论的核心是{kw}。'
            }
        ]

        tmpl = templates[i % len(templates)]
        questions.append({
            "id": len(questions) + 1,
            "type": "choice",
            "stem": tmpl["stem"],
            "options": tmpl["options"],
            "answer": tmpl["answer"],
            "analysis": tmpl["analysis"]
        })

        if len(questions) >= count:
            break

    return questions


def generate_essay_local(text, count):
    sents = _split_sentences(text)
    if not sents:
        return []

    keywords = _extract_keywords(text, 15)
    questions = []

    for i in range(count):
        sent = sents[i % len(sents)]
        kw = keywords[i % len(keywords)] if keywords else "相关内容"
        kw2 = keywords[(i + 1) % len(keywords)] if keywords else "相关概念"

        templates = [
            {
                "stem": f'请简述"{sent[:60]}..."的主要内容，并说明{kw}在其中的作用。',
                "answer": sent if len(sent) < 300 else sent[:300] + "...",
                "key_points": [
                    f"准确概括核心内容",
                    f"阐述{kw}的定义与内涵",
                    f"分析{kw}与整体内容的关系",
                    f"给出自己的理解或总结"
                ],
                "difficulty": "medium"
            },
            {
                "stem": f'结合原文分析，{kw}与{kw2}之间存在怎样的关系？请举例说明。',
                "answer": f"根据原文内容，{kw}和{kw2}存在相互关联。{sent[:200]}",
                "key_points": [
                    f"明确{kw}的定义",
                    f"分析{kw2}的内涵",
                    f"阐述两者之间的关系",
                    f"举出原文中的具体例子"
                ],
                "difficulty": "hard"
            },
            {
                "stem": f'阅读"{sent[:50]}..."，请用简洁的语言概括其表达的核心观点（不超过100字）。',
                "answer": f"核心观点：{sent[:150]}",
                "key_points": [
                    "准确提取核心观点",
                    "表述清晰简洁",
                    "不超过字数限制",
                    "不遗漏关键信息"
                ],
                "difficulty": "easy"
            }
        ]

        tmpl = templates[i % len(templates)]
        questions.append({
            "id": len(questions) + 1,
            "type": "essay",
            "stem": tmpl["stem"],
            "options": [],
            "answer": tmpl["answer"],
            "analysis": "参考要点：" + "；".join(tmpl["key_points"]),
            "key_points": tmpl["key_points"],
            "difficulty": tmpl["difficulty"]
        })

        if len(questions) >= count:
            break

    return questions


def generate_fill_local(text, count):
    sents = _split_sentences(text)
    keywords = _extract_keywords(text, 20)

    questions = []
    for i in range(count):
        sent = sents[i % len(sents)]
        kw = keywords[i % len(keywords)] if keywords else "___"
        blank_sent = sent.replace(kw, "___", 1) if kw in sent else sent[:40] + "___" + sent[40:80]
        questions.append({
            "id": len(questions) + 1,
            "type": "fill",
            "stem": blank_sent[:150],
            "options": [],
            "answer": kw,
            "analysis": f'根据原文语境，此处应填入"{kw}"。'
        })
        if len(questions) >= count:
            break
    return questions


def generate_tf_local(text, count):
    sents = _split_sentences(text)
    if not sents:
        return []

    keywords = _extract_keywords(text, 10)

    max_q = min(len(sents), 50) if count == 0 else min(count, len(sents))

    questions = []
    for i in range(max_q):
        sent = sents[i % len(sents)]
        kw = keywords[i % len(keywords)] if keywords else "核心要素"
        is_true = i % 2 == 0

        if is_true:
            stem = f'{kw}{"" if kw in sent else "在原文内容中"}可以找到相关依据。'
            answer = "正确"
            analysis = f'原文"{sent[:60]}..."证实了这一点。'
        else:
            opposite_kw = keywords[(i + 1) % len(keywords)] if len(keywords) > 1 else "无关因素"
            stem = f'{opposite_kw}是影响{kw}的唯一决定因素。'
            answer = "错误"
            analysis = f'原文表明{kw}受多种因素影响，并非仅由{opposite_kw}决定。'

        questions.append({
            "id": len(questions) + 1,
            "type": "tf",
            "stem": stem,
            "options": ["正确. 正确", "错误. 错误"],
            "answer": answer,
            "analysis": analysis
        })
    return questions


def generate_questions_local(text, question_type, question_count=5):
    generators = {
        "choice": generate_choice_local,
        "tf": generate_tf_local,
        "fill": generate_fill_local,
        "essay": generate_essay_local,
    }

    if question_type == 'all':
        if question_count == 0:
            per_type = max(3, min(15, estimate_question_count(text, max_count=50) // 4))
        else:
            per_type = max(2, question_count // 4)
        grouped = {}
        total = 0
        for t in ['choice', 'tf', 'fill', 'essay']:
            arr = generators[t](text, per_type)
            grouped[t] = arr
            total += len(arr)
        return {
            "error": None,
            "grouped": grouped,
            "total": total,
            "provider_used": "本地模式（无需API）",
        }

    gen = generators.get(question_type, generate_choice_local)
    questions = gen(text, question_count)
    return {
        "error": None,
        "questions": questions,
        "provider_used": "本地模式（无需API）",
    }


# ==================== AI 联网解答（OpenAI 兼容接口） ====================
AI_CONFIG_FILE = DATA_ROOT / 'ai_config.json'
AI_PRESETS = {
    'deepseek': {'name': 'DeepSeek', 'base_url': 'https://api.deepseek.com/v1', 'model': 'deepseek-chat'},
    'qwen': {'name': '通义千问（阿里云百炼）', 'base_url': 'https://dashscope.aliyuncs.com/compatible-mode/v1', 'model': 'qwen-plus'},
    'kimi': {'name': '月之暗面 Kimi', 'base_url': 'https://api.moonshot.cn/v1', 'model': 'moonshot-v1-8k'},
    'zhipu': {'name': '智谱 GLM', 'base_url': 'https://open.bigmodel.cn/api/paas/v4', 'model': 'glm-4-flash'},
    'openai': {'name': 'OpenAI', 'base_url': 'https://api.openai.com/v1', 'model': 'gpt-4o-mini'},
    'custom': {'name': '自定义（OpenAI 兼容接口）', 'base_url': '', 'model': ''},
}
DEFAULT_AI_CONFIG = {
    'provider': 'deepseek',
    'base_url': AI_PRESETS['deepseek']['base_url'],
    'model': AI_PRESETS['deepseek']['model'],
    'api_key': '',
}


def _load_ai_config():
    cfg = dict(DEFAULT_AI_CONFIG)
    try:
        if AI_CONFIG_FILE.exists():
            saved = json.loads(AI_CONFIG_FILE.read_text(encoding='utf-8'))
            if isinstance(saved, dict):
                for k in ('provider', 'base_url', 'model', 'api_key'):
                    v = saved.get(k)
                    if isinstance(v, str):
                        cfg[k] = v.strip()
    except Exception:
        pass
    return cfg


def _save_ai_config(cfg):
    try:
        DATA_ROOT.mkdir(parents=True, exist_ok=True)
        AI_CONFIG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding='utf-8')
        return True
    except Exception:
        return False


def _mask_key(key):
    key = key or ''
    if not key:
        return ''
    if len(key) <= 8:
        return '****'
    return key[:3] + '****' + key[-4:]


def _ai_public_config(cfg=None):
    cfg = cfg or _load_ai_config()
    key = cfg.get('api_key', '')
    configured = bool(cfg.get('base_url') and cfg.get('model') and key)
    return {
        'configured': configured,
        'provider': cfg.get('provider', 'custom'),
        'base_url': cfg.get('base_url', ''),
        'model': cfg.get('model', ''),
        'has_key': bool(key),
        'api_key_masked': _mask_key(key),
        'presets': AI_PRESETS,
    }


def _ai_chat(messages, cfg, temperature=0.2, max_tokens=2500, timeout=120):
    """调用 OpenAI 兼容的 /chat/completions 接口，返回 (content, error_message)"""
    base = (cfg.get('base_url') or '').strip().rstrip('/')
    key = (cfg.get('api_key') or '').strip()
    model = (cfg.get('model') or '').strip()
    if not base or not key or not model:
        return None, 'AI 尚未配置，请先在「AI 设置」中填写接口地址、模型和 API Key'
    url = base if base.endswith('/chat/completions') else base + '/chat/completions'
    payload = {
        'model': model,
        'messages': messages,
        'temperature': temperature,
        'stream': False,
        'max_tokens': max_tokens,
    }
    req = urllib.request.Request(
        url,
        data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
        headers={
            'Content-Type': 'application/json',
            'Authorization': 'Bearer ' + key,
            'Accept': 'application/json',
            'User-Agent': 'dakika-local/1.2',
        },
        method='POST',
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode('utf-8', errors='replace')
        data = json.loads(raw)
        choices = data.get('choices') or []
        if not choices:
            err = data.get('error') or {}
            msg = err.get('message') if isinstance(err, dict) else str(err)
            return None, f"AI 返回为空：{msg or raw[:200]}"
        msg = choices[0].get('message') or {}
        content = (msg.get('content') or '').strip()
        if not content:
            content = (msg.get('reasoning_content') or '').strip()
        if not content:
            return None, 'AI 返回了空内容'
        return content, None
    except urllib.error.HTTPError as e:
        try:
            body = e.read().decode('utf-8', errors='replace')
            err_obj = json.loads(body).get('error') or {}
            msg = err_obj.get('message') or body[:300]
        except Exception:
            msg = str(e)
        hints = {
            400: '请求被拒绝（请检查模型名与参数）',
            401: 'API Key 无效或未授权',
            403: '访问被拒绝（检查 Key 权限或账户余额）',
            404: '接口地址或模型名不正确',
            429: '请求过于频繁或账户额度不足',
        }
        hint = hints.get(e.code, '')
        return None, f"AI 接口错误 HTTP {e.code}{('：' + hint) if hint else ''} — {msg}"
    except urllib.error.URLError as e:
        return None, f"无法连接 AI 服务（请检查网络、代理或接口地址）：{getattr(e, 'reason', e)}"
    except (TimeoutError, socket.timeout):
        return None, 'AI 请求超时，请稍后重试或更换更快的模型'
    except Exception as e:
        return None, f'AI 请求失败: {e}'


def _parse_ai_json(content):
    """从 AI 回复中稳健地提取 JSON（兼容 ```json 代码块与前后说明文字）"""
    if not content:
        return None
    s = content.strip()
    s = re.sub(r'^```[a-zA-Z]*\s*', '', s)
    s = re.sub(r'\s*```$', '', s).strip()
    try:
        return json.loads(s)
    except Exception:
        pass
    for open_ch, close_ch in (('[', ']'), ('{', '}')):
        start, end = s.find(open_ch), s.rfind(close_ch)
        if start != -1 and end > start:
            try:
                return json.loads(s[start:end + 1])
            except Exception:
                continue
    return None


_AI_SOLVE_SYSTEM = (
    '你是一位严谨、专业的学科老师，擅长解答各类课程题目。请解答用户给出的题目，并严格遵守：\n'
    '1. 选择题/多选题：answer 为正确选项字母（多选如 "AB"）；analysis 说明理由。\n'
    '2. 判断题：answer 只能是 "正确" 或 "错误"。\n'
    '3. 填空题：answer 为应填入的内容。\n'
    '4. 计算题、简答题、证明题、论述题等主观题：answer 给出完整、分步的参考解答'
    '（计算题必须写出关键公式、代入过程和最终结果）；analysis 给出解题思路、关键步骤与易错点。\n'
    '5. 如果题目提供了 section（大题/题型标题）或 context（共享条件、背景材料、统一规则），必须一并参考。\n'
    '6. 只输出一个 JSON 数组，不要输出 Markdown 代码块或任何额外说明。格式：\n'
    '[{"id": "题目id", "answer": "答案", "analysis": "解析或步骤"}]\n'
    'id 必须与输入题目的 id 完全一致。'
)


def _ai_solve_questions(questions, cfg):
    """批量解答题目，返回 (results_dict, warnings_list)。主观题每 4 题一批，客观题每 15 题一批"""
    results = {}
    errors = []
    essay_qs, objective_qs = [], []
    for q in questions:
        qtype = str(q.get('type') or 'essay').lower()
        if qtype in ('essay', 'fill') or not (q.get('options') or []):
            essay_qs.append(q)
        else:
            objective_qs.append(q)

    chunks = []
    for i in range(0, len(essay_qs), 4):
        chunks.append((essay_qs[i:i + 4], 4000))
    for i in range(0, len(objective_qs), 15):
        chunks.append((objective_qs[i:i + 15], 2500))

    for chunk, max_tokens in chunks:
        items = []
        for q in chunk:
            item = {
                'id': str(q.get('id')),
                'type': q.get('type') or 'essay',
                'stem': str(q.get('stem') or '')[:2000],
            }
            if q.get('options'):
                item['options'] = [str(o)[:300] for o in q.get('options')[:8]]
            if q.get('section'):
                item['section'] = str(q.get('section'))[:150]
            if q.get('context'):
                item['context'] = str(q.get('context'))[:1500]
            items.append(item)
        user_msg = '请解答以下题目：\n' + json.dumps(items, ensure_ascii=False)
        content, err = _ai_chat(
            [{'role': 'system', 'content': _AI_SOLVE_SYSTEM}, {'role': 'user', 'content': user_msg}],
            cfg, temperature=0.2, max_tokens=max_tokens, timeout=240,
        )
        if err:
            errors.append(err)
            continue
        parsed = _parse_ai_json(content)
        if isinstance(parsed, dict):
            parsed = parsed.get('results') or parsed.get('questions') or parsed.get('data') or [parsed]
        if not isinstance(parsed, list):
            errors.append('AI 返回格式无法解析')
            continue
        for item in parsed:
            if not isinstance(item, dict):
                continue
            qid = str(item.get('id', '')).strip()
            ans = item.get('answer')
            ana = item.get('analysis')
            if ans is None:
                ans = item.get('solution') or item.get('内容') or ''
            if ana is None:
                ana = item.get('explanation') or ''
            if isinstance(ans, list):
                ans = '\n'.join(str(x) for x in ans)
            if isinstance(ana, list):
                ana = '\n'.join(str(x) for x in ana)
            if isinstance(ans, dict):
                ans = json.dumps(ans, ensure_ascii=False)
            if isinstance(ana, dict):
                ana = json.dumps(ana, ensure_ascii=False)
            ans = str(ans or '').strip()
            ana = str(ana or '').strip()
            if qid and (ans or ana):
                results[qid] = {'answer': ans, 'analysis': ana}
    return results, errors


_AI_EXTRACT_SYSTEM = (
    '你是题目识别助手。请从用户提供的文档文本中识别出所有题目（包括选择题、判断题、填空题、计算题、简答题、论述题、证明题等）。\n'
    '要求：\n'
    '1. 忽略乱码、页眉页脚、水印、WPS/Word 元数据、重复标题、章节说明等无关内容，不要把它们当成题目。\n'
    '2. 保留题干完整内容；若某大题有共享条件/背景材料/统一规则（例如“统一规则：…”），请放入对应题目的 context 字段；'
    '大题或题型标题（例如“二、计算题”“题型一：凯撒密码”）放入 section 字段。\n'
    '3. 选择题：type 为 "choice"（多选为 "multi"），options 为选项数组并保留 "A. xxx" 形式；answer 为正确选项字母（文档中有答案才填，没有就留空）。\n'
    '4. 判断题：type 为 "tf"，answer 为 "正确"/"错误" 或留空；填空题：type 为 "fill"；计算/简答/论述等主观题：type 为 "essay"，options 为空数组。\n'
    '5. 如果文档本身已有答案或解析，请填入 answer / analysis；没有则留空字符串，不要编造。\n'
    '6. 只输出 JSON 数组，不要输出 Markdown 代码块或任何额外文字。格式：\n'
    '[{"type":"choice|multi|tf|fill|essay","stem":"题干","options":["A. ...","B. ..."],"answer":"","analysis":"","section":"","context":""}]'
)


def _normalize_ai_questions(items):
    """把 AI 返回的题目对象规范化成程序内部的题目结构"""
    questions = []
    type_alias = {
        '单选': 'choice', '单选题': 'choice', 'single': 'choice', 'single_choice': 'choice',
        '多选': 'multi', '多选题': 'multi', 'multiple': 'multi', 'multiple_choice': 'multi',
        '判断': 'tf', '判断题': 'tf', 'truefalse': 'tf', 'true_false': 'tf',
        '填空': 'fill', '填空题': 'fill', 'blank': 'fill', 'blank_fill': 'fill',
        '简答': 'essay', '简答题': 'essay', '问答': 'essay', '问答题': 'essay', '论述': 'essay',
        '论述题': 'essay', '计算': 'essay', '计算题': 'essay', '主观题': 'essay', 'subject': 'essay',
        'subjective': 'essay',
    }
    for it in items:
        if not isinstance(it, dict):
            continue
        stem = str(it.get('stem') or it.get('question') or it.get('content') or '').strip()
        if not stem:
            continue
        stem = normalize_text(stem).strip()
        if not stem:
            continue
        t = str(it.get('type') or '').strip().lower()
        t = type_alias.get(t, t)
        if t not in ('choice', 'multi', 'tf', 'fill', 'essay'):
            t = 'choice' if (it.get('options') or []) else 'essay'
        raw_opts = it.get('options') or []
        if isinstance(raw_opts, str):
            raw_opts = [raw_opts]
        if not isinstance(raw_opts, list):
            raw_opts = []
        opts = []
        for oi, o in enumerate(raw_opts):
            if isinstance(o, dict):
                o = o.get('text') or o.get('content') or o.get('value') or ''
            o = str(o or '').strip()
            if not o:
                continue
            if not re.match(r'^[A-Ea-e][\.、．\)）]\s*', o):
                o = f"{chr(65 + oi)}. {o}"
            opts.append(o)
        if t in ('choice', 'multi') and len(opts) < 2:
            t = 'essay'
            opts = []
        if t in ('essay', 'fill'):
            opts = []
        answer = it.get('answer')
        if isinstance(answer, (list, tuple)):
            answer = ','.join(str(x) for x in answer)
        answer = str(answer or '').strip()
        analysis = it.get('analysis')
        if isinstance(analysis, (list, tuple)):
            analysis = '\n'.join(str(x) for x in analysis)
        analysis = str(analysis or '').strip()
        if t == 'tf':
            if answer in ('正确', '对', '√', '✓', 'T', 'true', 'True', '是', 'A'):
                answer = '正确'
            elif answer in ('错误', '错', '×', '✗', 'F', 'false', 'False', '否', 'B'):
                answer = '错误'
            elif answer:
                answer = ''
            opts = ['正确. 正确', '错误. 错误']
        if t in ('choice', 'multi') and answer:
            letters = re.findall(r'[A-Ea-e]', answer) if len(answer) <= 12 else []
            if letters and re.fullmatch(r'[A-Ea-e,，、\s/]+', answer):
                answer = ''.join(sorted(set(ch.upper() for ch in letters)))
                if t == 'choice' and len(answer) > 1:
                    t = 'multi'
        q = {
            'id': len(questions) + 1,
            'type': t,
            'stem': stem,
            'options': opts,
            'answer': answer,
            'analysis': analysis,
        }
        if t in ('essay', 'fill') and not answer:
            q['needs_ai'] = True
        sec = str(it.get('section') or '').strip()
        ctx = str(it.get('context') or '').strip()
        if sec:
            q['section'] = sec
        if ctx:
            q['context'] = ctx
        questions.append(q)
    return questions


def _ai_extract_questions(text, cfg):
    """调用 AI 从文档全文中识别题目（含主观题），返回 (questions, error)"""
    text = (text or '').strip()
    if not text:
        return None, '文档文本为空'
    if len(text) > 18000:
        text = text[:18000] + '\n...(文本过长，已截断)'
    content, err = _ai_chat(
        [{'role': 'system', 'content': _AI_EXTRACT_SYSTEM}, {'role': 'user', 'content': '文档文本如下：\n' + text}],
        cfg, temperature=0.1, max_tokens=4096, timeout=240,
    )
    if err:
        return None, err
    parsed = _parse_ai_json(content)
    if isinstance(parsed, dict):
        parsed = parsed.get('questions') or parsed.get('data') or []
    if not isinstance(parsed, list):
        return None, 'AI 返回格式无法解析（未找到题目数组）'
    questions = _normalize_ai_questions(parsed)
    if not questions:
        return None, 'AI 未能从文本中识别出题目'
    return questions, None


# ==================== 路由 ====================
@app.after_request
def add_utf8_charset(response):
    content_type = response.headers.get('Content-Type', '')
    if content_type and 'charset' not in content_type:
        if 'text/html' in content_type:
            response.headers['Content-Type'] = 'text/html; charset=utf-8'
        elif 'application/json' in content_type:
            response.headers['Content-Type'] = 'application/json; charset=utf-8'
        elif 'text/plain' in content_type:
            response.headers['Content-Type'] = 'text/plain; charset=utf-8'
    return response


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/upload', methods=['POST'])
def upload_file():
    """统一的文件上传接口，支持 multipart/form-data 和 JSON+base64 两种方式"""
    try:
        filename = None
        filepath = None

        if 'file' in request.files:
            file = request.files['file']
            if not file.filename:
                return jsonify({"error": "文件名为空"}), 400
            ext = file.filename.rsplit('.', 1)[1].lower() if '.' in file.filename else ''
            if ext not in ALLOWED_EXTENSIONS:
                return jsonify({"error": f"不支持 .{ext}，支持: {', '.join(ALLOWED_EXTENSIONS)}"}), 400
            filename = safe_filename(file.filename)
            filepath = UPLOAD_FOLDER / filename
            file.seek(0, os.SEEK_END)
            if file.tell() > MAX_FILE_SIZE:
                return jsonify({"error": "文件超过 10MB"}), 400
            file.seek(0)
            file.save(str(filepath))

        elif request.is_json:
            data = request.get_json(silent=True)
            if data and data.get('file_base64') and data.get('filename'):
                filename = safe_filename(data['filename'])
                ext = filename.rsplit('.', 1)[1].lower() if '.' in filename else ''
                if ext not in ALLOWED_EXTENSIONS:
                    return jsonify({"error": f"不支持 .{ext}"}), 400
                try:
                    file_bytes = base64.b64decode(data['file_base64'])
                except Exception:
                    return jsonify({"error": "Base64 解码失败"}), 400
                if len(file_bytes) > MAX_FILE_SIZE:
                    return jsonify({"error": "文件超过 10MB"}), 400
                filepath = UPLOAD_FOLDER / filename
                with open(str(filepath), 'wb') as f:
                    f.write(file_bytes)
            else:
                return jsonify({"error": "JSON 数据缺少 file_base64 或 filename"}), 400
        else:
            return jsonify({"error": "没有上传文件"}), 400

        if not filepath or not filename:
            return jsonify({"error": "文件保存失败"}), 500

        full_text = extract_text(str(filepath), filename)
        if full_text.startswith("[错误]"):
            return jsonify({"error": full_text.strip("[]错误 ").strip()}), 400
        if full_text.startswith("[提示]"):
            return jsonify({"error": full_text.strip("[]提示 ").strip()}), 400
        full_text = normalize_text(full_text)
        truncated = len(full_text) > 6000
        display_text = full_text[:6000] + ("\n\n...[文本过长已截断]..." if truncated else "")

        has_questions, detected_count, detected_type = detect_existing_questions(full_text)
        parsed_questions = None
        if has_questions:
            parsed = parse_questions_from_text(full_text, detected_type)
            if parsed:
                parsed_questions = {
                    "type": detected_type,
                    "questions": parsed,
                    "count": len(parsed)
                }

        return jsonify({
            "filename": filename,
            "text": display_text,
            "full_text": full_text,
            "full_length": len(full_text),
            "truncated": truncated,
            "has_existing_questions": has_questions,
            "parsed_questions": parsed_questions
        })
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": f"服务器处理上传失败: {str(e)}"}), 500


@app.route('/api/generate', methods=['POST'])
def generate_questions():
    try:
        data = request.get_json()
        if not data:
            return jsonify({"error": "请求体不是有效的 JSON"}), 400

        text = data.get('text', '')
        question_type = data.get('type', 'choice')
        question_count = int(data.get('count', 5))

        valid_types = ('choice', 'tf', 'fill', 'essay', 'all')
        if question_type not in valid_types:
            question_type = 'all'

        if not text.strip():
            return jsonify({"error": "文本内容为空"}), 400

        text = normalize_text(text)

        has_existing, _, detected_type = detect_existing_questions(text)
        if has_existing:
            parsed = parse_questions_from_text(text, detected_type)
            if parsed:
                return jsonify({
                    "error": None,
                    "questions": parsed,
                    "total": len(parsed),
                    "provider_used": "原文档解析（保持原答案）",
                    "notice": "已检测到文件中包含现成题目，直接解析并保留原答案。"
                })

        is_all_mode = (question_count == 0)
        if is_all_mode:
            question_count = estimate_question_count(text, max_count=50)
        else:
            question_count = min(question_count, 50)

        result = generate_questions_local(text, question_type, question_count)
        return jsonify(result)
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": f"生成题目失败: {str(e)}"}), 500


# ==================== 题库管理 API（文档空间） ====================
@app.route('/api/bank', methods=['GET'])
def get_bank():
    bank = load_bank()
    spaces_summary = []
    for sid, sdata in bank.get("spaces", {}).items():
        wrong_book = sdata.get("wrong_book", {})
        spaces_summary.append({
            "space_id": sid,
            "name": sdata.get("name", sid),
            "created_at": sdata.get("created_at", ""),
            "question_count": len(sdata.get("questions", [])),
            "question_types": list(set(q.get("type", "choice") for q in sdata.get("questions", []))),
            "wrong_count": len(wrong_book),
        })
    spaces_summary.sort(key=lambda x: x.get("created_at", ""), reverse=True)
    return jsonify({
        "spaces": spaces_summary,
        "total_spaces": len(spaces_summary),
        "total_questions": sum(s.get("question_count", 0) for s in spaces_summary),
        "questions": bank.get("questions", []),
    })


@app.route('/api/bank/spaces', methods=['GET'])
def list_spaces():
    bank = load_bank()
    result = []
    for sid, sdata in bank.get("spaces", {}).items():
        result.append({
            "space_id": sid,
            "name": sdata.get("name", sid),
            "created_at": sdata.get("created_at", ""),
            "question_count": len(sdata.get("questions", [])),
        })
    result.sort(key=lambda x: x.get("created_at", ""), reverse=True)
    return jsonify(result)


@app.route('/api/bank/space/<space_id>', methods=['GET'])
def get_space(space_id):
    bank = load_bank()
    space = bank.get("spaces", {}).get(space_id)
    if not space:
        return jsonify({"error": "空间未找到"}), 404
    return jsonify({
        "space_id": space_id,
        "name": space.get("name", space_id),
        "created_at": space.get("created_at", ""),
        "questions": space.get("questions", []),
        "total": len(space.get("questions", []))
    })


@app.route('/api/bank/save-batch', methods=['POST'])
def save_batch_to_bank():
    data = request.get_json()
    if not data:
        return jsonify({"error": "请求数据为空"}), 400

    questions = data.get('questions', [])
    space_name = data.get('space_name', '未命名文档')
    space_id = data.get('space_id', None)
    source_text = data.get('source_text', '')

    if not questions or not isinstance(questions, list):
        return jsonify({"error": "没有题目数据"}), 400

    bank = load_bank()

    if not space_id:
        space_id = _generate_space_id(space_name)

    existing = bank.get("spaces", {}).get(space_id, None)
    if existing:
        start_id = existing.get("next_id", len(existing.get("questions", [])) + 1)
        for q in questions:
            q["bank_id"] = start_id
            start_id += 1
            existing["questions"].append(q)
        existing["next_id"] = start_id
        if source_text:
            existing["source_text"] = source_text
    else:
        start_id = 1
        for q in questions:
            q["bank_id"] = start_id
            start_id += 1
        bank["spaces"][space_id] = {
            "name": space_name,
            "created_at": datetime.now().isoformat(),
            "questions": list(questions),
            "next_id": start_id,
            "source_text": source_text
        }

    save_bank(bank)
    return jsonify({
        "success": True,
        "space_id": space_id,
        "space_name": space_name,
        "added": len(questions),
        "total_in_space": len(bank["spaces"][space_id]["questions"])
    })


@app.route('/api/bank', methods=['POST'])
def add_to_bank():
    data = request.get_json()
    if not data:
        return jsonify({"error": "请求数据为空"}), 400

    questions = data.get('questions', [])
    if not isinstance(questions, list):
        questions = [data]
    if not questions:
        return jsonify({"error": "没有题目数据"}), 400

    space_id = data.get('space_id') or data.get('space_name', '未命名文档')
    space_name = data.get('space_name', '未命名文档')
    source_text = data.get('source_text', '')

    if not re.search(r'\d{14}$', space_id or ''):
        space_id = None

    bank = load_bank()

    if not space_id:
        space_id = _generate_space_id(space_name)

    existing = bank.get("spaces", {}).get(space_id)
    if existing:
        start_id = existing.get("next_id", len(existing.get("questions", [])) + 1)
        for q in questions:
            q["bank_id"] = start_id
            start_id += 1
            existing["questions"].append(q)
        existing["next_id"] = start_id
        if source_text:
            existing["source_text"] = source_text
    else:
        start_id = 1
        for q in questions:
            q["bank_id"] = start_id
            start_id += 1
        bank["spaces"][space_id] = {
            "name": space_name,
            "created_at": datetime.now().isoformat(),
            "questions": list(questions),
            "next_id": start_id,
            "source_text": source_text
        }

    save_bank(bank)
    total = len(bank["spaces"][space_id]["questions"])
    return jsonify({
        "success": True,
        "space_id": space_id,
        "space_name": space_name,
        "added": len(questions),
        "total": total,
        "total_in_space": total
    })


@app.route('/api/bank/space/<space_id>', methods=['PUT'])
def rename_space(space_id):
    data = request.get_json()
    if not data:
        return jsonify({"error": "请求数据为空"}), 400

    new_name = data.get('name', '').strip()
    if not new_name:
        return jsonify({"error": "空间名称不能为空"}), 400

    bank = load_bank()
    space = bank.get("spaces", {}).get(space_id)
    if not space:
        return jsonify({"error": "空间未找到"}), 404
    space["name"] = new_name
    save_bank(bank)
    return jsonify({"success": True, "space_id": space_id, "name": new_name})


@app.route('/api/bank/space/<space_id>', methods=['DELETE'])
def delete_space(space_id):
    bank = load_bank()
    if space_id not in bank.get("spaces", {}):
        return jsonify({"error": "空间未找到"}), 404
    del bank["spaces"][space_id]
    save_bank(bank)
    return jsonify({"success": True})


# ==================== 空间错题本 API ====================
@app.route('/api/bank/space/<space_id>/wrong', methods=['POST'])
def record_wrong_answers(space_id):
    bank = load_bank()
    space = bank.get("spaces", {}).get(space_id)
    if not space:
        return jsonify({"error": "空间未找到"}), 404

    data = request.get_json()
    wrong_list = data.get('wrong_questions', [])
    if not wrong_list:
        return jsonify({"error": "没有错题数据"}), 400

    if "wrong_book" not in space:
        space["wrong_book"] = {}

    for wq in wrong_list:
        bank_id = str(wq.get("bank_id", ""))
        if bank_id:
            space["wrong_book"][bank_id] = {
                "bank_id": wq["bank_id"],
                "stem": wq.get("stem", ""),
                "type": wq.get("type", "choice"),
                "options": wq.get("options", []),
                "answer": wq.get("answer", ""),
                "analysis": wq.get("analysis", ""),
                "user_answer": wq.get("user_answer", ""),
                "recorded_at": datetime.now().isoformat()
            }

    save_bank(bank)
    return jsonify({
        "success": True,
        "wrong_count": len(space["wrong_book"]),
        "space_id": space_id
    })


@app.route('/api/bank/space/<space_id>/wrong', methods=['GET'])
def get_wrong_questions(space_id):
    bank = load_bank()
    space = bank.get("spaces", {}).get(space_id)
    if not space:
        return jsonify({"error": "空间未找到"}), 404

    wrong_book = space.get("wrong_book", {})
    wrong_list = list(wrong_book.values())
    wrong_list.sort(key=lambda x: x.get("recorded_at", ""), reverse=True)

    return jsonify({
        "space_id": space_id,
        "space_name": space.get("name", space_id),
        "wrong_questions": wrong_list,
        "wrong_count": len(wrong_list)
    })


@app.route('/api/bank/space/<space_id>/wrong/clear', methods=['POST'])
def clear_wrong_questions(space_id):
    bank = load_bank()
    space = bank.get("spaces", {}).get(space_id)
    if not space:
        return jsonify({"error": "空间未找到"}), 404

    space["wrong_book"] = {}
    save_bank(bank)
    return jsonify({"success": True, "space_id": space_id})


@app.route('/api/bank/<int:bank_id>', methods=['DELETE'])
def delete_from_bank(bank_id):
    bank = load_bank()
    for sid, sdata in bank.get("spaces", {}).items():
        before = len(sdata["questions"])
        sdata["questions"] = [q for q in sdata["questions"] if q.get("bank_id") != bank_id]
        if len(sdata["questions"]) < before:
            if not sdata["questions"]:
                del bank["spaces"][sid]
            save_bank(bank)
            return jsonify({"success": True, "deleted_from": sid})
    return jsonify({"error": "题目未找到"}), 404


@app.route('/api/bank/clear', methods=['POST'])
def clear_bank():
    save_bank(_new_bank())
    return jsonify({"success": True, "total": 0})


@app.route('/api/config', methods=['GET'])
def get_config():
    return jsonify({
        "has_docx": HAS_DOCX,
        "has_pil": HAS_PIL,
        "has_tesseract": HAS_TESSERACT,
        "has_pdfplumber": HAS_PDFPLUMBER,
        "has_pypdf2": HAS_PYPDF2,
        "has_openpyxl": HAS_OPENPYXL,
        "has_pptx": HAS_PPTX,
        "allowed_types": list(ALLOWED_EXTENSIONS),
        "max_file_size_mb": MAX_FILE_SIZE // (1024 * 1024),
    })


# ==================== AI 路由 ====================
@app.route('/api/ai/config', methods=['GET', 'POST'])
def ai_config():
    if request.method == 'GET':
        return jsonify(_ai_public_config())
    data = request.get_json(silent=True) or {}
    cfg = _load_ai_config()
    provider = str(data.get('provider') or cfg.get('provider') or 'custom').strip()
    base_url = str(data.get('base_url') or '').strip()
    model = str(data.get('model') or '').strip()
    api_key = str(data.get('api_key') or '').strip()
    if provider in AI_PRESETS and provider != 'custom':
        if not base_url:
            base_url = AI_PRESETS[provider]['base_url']
        if not model:
            model = AI_PRESETS[provider]['model']
    if base_url and not re.match(r'^https?://', base_url):
        return jsonify({'error': '接口地址需以 http:// 或 https:// 开头'}), 400
    if api_key:
        cfg['api_key'] = api_key
    cfg['provider'] = provider
    cfg['base_url'] = base_url
    cfg['model'] = model
    if not _save_ai_config(cfg):
        return jsonify({'error': '保存 AI 配置失败（数据目录不可写）'}), 500
    out = _ai_public_config(cfg)
    out['success'] = True
    return jsonify(out)


@app.route('/api/ai/test', methods=['POST'])
def ai_test():
    cfg = _load_ai_config()
    if not _ai_public_config(cfg)['configured']:
        return jsonify({'error': '请先填写并保存接口地址、模型和 API Key'}), 400
    content, err = _ai_chat(
        [{'role': 'user', 'content': '请只回复"OK"两个字。'}],
        cfg, temperature=0, max_tokens=16, timeout=45,
    )
    if err:
        return jsonify({'error': err}), 502
    return jsonify({'success': True, 'message': f'连接成功（模型 {cfg.get("model")}）：{content[:80]}'})


@app.route('/api/ai/solve', methods=['POST'])
def ai_solve():
    cfg = _load_ai_config()
    if not _ai_public_config(cfg)['configured']:
        return jsonify({'error': '尚未配置 AI 接口，请先点击页面右上角「AI 设置」'}), 400
    data = request.get_json(silent=True) or {}
    questions = data.get('questions') or []
    if not isinstance(questions, list) or not questions:
        return jsonify({'error': '没有需要解答的题目'}), 400
    if len(questions) > 30:
        questions = questions[:30]
    results, errors = _ai_solve_questions(questions, cfg)
    if not results:
        msg = errors[0] if errors else 'AI 未能解答任何题目'
        return jsonify({'error': msg}), 502
    return jsonify({
        'success': True,
        'results': results,
        'model': cfg.get('model'),
        'warnings': errors,
    })


@app.route('/api/ai/extract', methods=['POST'])
def ai_extract():
    cfg = _load_ai_config()
    if not _ai_public_config(cfg)['configured']:
        return jsonify({'error': '尚未配置 AI 接口，请先点击页面右上角「AI 设置」'}), 400
    data = request.get_json(silent=True) or {}
    text = str(data.get('text') or '')
    questions, err = _ai_extract_questions(text, cfg)
    if err:
        code = 400 if '文本为空' in err else 502
        return jsonify({'error': err}), code
    return jsonify({
        'success': True,
        'questions': questions,
        'total': len(questions),
        'provider_used': f"AI（{cfg.get('model')}）",
    })


if __name__ == '__main__':
    _OS_INFO = f"Windows {_platform.release()}" if _IS_WINDOWS else _platform.platform()
    print("=" * 60)
    print("  文件上传 → 题目生成器（纯本地模式）")
    print(f"  运行平台: {_OS_INFO}")
    print("  访问: http://127.0.0.1:5000")
    print("  无需登录，无需API，打开即用")
    print("=" * 60)
    # Railway/Render 等平台通过 gunicorn 启动时会读取 $PORT
    port = int(os.environ.get('PORT', 5000))
    app.run(debug=False, host='0.0.0.0', port=port)
