"""
Обработчик xlsx-файлов.
Работает без MS Office / LibreOffice — через распаковку zip и XML-манипуляции.
Зависимости: только стандартная библиотека + openpyxl (системный пакет).
"""

import zipfile
import shutil
import os
import io
import re
import copy
from xml.etree import ElementTree as ET

# msoffcrypto-tool используется только для снятия пароля на открытие.
# Импорт необязательный — если пакет не установлен, остальные функции работают.
try:
    import msoffcrypto  # type: ignore
    _HAS_MSOFFCRYPTO = True
except Exception:
    msoffcrypto = None
    _HAS_MSOFFCRYPTO = False

# Сигнатура CFB (Compound File Binary) — так начинается зашифрованный xlsx.
# Незашифрованный xlsx всегда начинается с сигнатуры zip 'PK\x03\x04'.
_CFB_MAGIC = b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1'


def is_encrypted_file(file_bytes: bytes) -> bool:
    """True, если файл зашифрован паролем на открытие (CFB-контейнер)."""
    return file_bytes[:8] == _CFB_MAGIC


def decrypt_file(file_bytes: bytes, password: str) -> bytes:
    """
    Расшифровывает xlsx с паролем на открытие.
    Возвращает байты обычного незашифрованного xlsx.
    Бросает исключения с понятными сообщениями при ошибках.
    """
    if not is_encrypted_file(file_bytes):
        # Файл не зашифрован — возвращаем как есть.
        return file_bytes

    if not _HAS_MSOFFCRYPTO:
        raise RuntimeError(
            'Для снятия пароля на открытие нужен пакет msoffcrypto-tool. '
            'Установите: apt-get install python3-msoffcrypto-tool '
            '(или pip install msoffcrypto-tool)'
        )

    if not password:
        raise ValueError('Файл зашифрован — нужен пароль на открытие')

    try:
        office_file = msoffcrypto.OfficeFile(io.BytesIO(file_bytes))
        office_file.load_key(password=password)
        out = io.BytesIO()
        office_file.decrypt(out)
        return out.getvalue()
    except msoffcrypto.exceptions.InvalidKeyError:
        raise ValueError('Неверный пароль на открытие файла')
    except Exception as e:
        # Остальные ошибки msoffcrypto (неподдерживаемый формат шифрования и т.п.)
        raise RuntimeError(f'Не удалось расшифровать файл: {e}')



# ---------------------------------------------------------------------------
# Снятие защиты с VBA-проекта (макросов)
# ---------------------------------------------------------------------------
# Контекст: в xlsm/xlsb/xls макросы хранятся в потоке vbaProject.bin
# (CFB-контейнер). Защита проекта паролем — это всего лишь запись вида
#     CMG="..."
#     DPB="..."
#     GC="..."
# в текстовом стриме PROJECT внутри vbaProject.bin. Сами модули НЕ зашифрованы,
# пароль только запрещает Excel показывать редактор VBA.
#
# Стандартный приём снятия защиты: переименовать ключ DPB= в DPx=. При открытии
# Excel увидит «неизвестный ключ», покажет одно предупреждение, после чего
# проект откроется уже без пароля. Достаточно сохранить файл — защиты больше нет.
# Ничего не расшифровывается, никакой пароль не подбирается: меняется один флаг.
#
# Поддерживаются:
#   - .xlsm / .xlsb / .xltm / .xlam (zip-контейнер с xl/vbaProject.bin)
#   - .xls (старый формат, весь файл — CFB)

# Расширения файлов, в которых может быть VBA-проект.
VBA_BEARING_EXTENSIONS = ('.xlsm', '.xlsb', '.xltm', '.xlam', '.xls', '.xla')


def _patch_vba_bytes(vba: bytes):
    """
    Снимает защиту VBA внутри vbaProject.bin (или внутри .xls целиком).
    Возвращает (новые_байты, число_замен).

    Длина файла не меняется (DPB= и DPx= одной длины), поэтому смещения
    стримов в CFB-контейнере остаются валидными.
    """
    n = vba.count(b'DPB=')
    if n == 0:
        return vba, 0
    return vba.replace(b'DPB=', b'DPx='), n


def unlock_vba_project(file_bytes: bytes, filename: str = '') -> dict:
    """
    Снимает пароль с VBA-проекта.

    Возвращает dict:
      - changed (bool)         — была ли снята защита
      - data (bytes)           — итоговый файл (исходный, если защиты не было)
      - patches (int)          — сколько ключей DPB= заменено
      - format (str)           — 'xls' | 'zip' | 'unknown'
      - message (str)          — человекочитаемое описание результата
    """
    # 1. Старый формат .xls — весь файл это CFB-контейнер.
    if file_bytes[:8] == _CFB_MAGIC:
        new_bytes, n = _patch_vba_bytes(file_bytes)
        if n == 0:
            return {
                'changed':  False,
                'data':     file_bytes,
                'patches':  0,
                'format':   'xls',
                'message':  'Защита VBA-проекта в файле не обнаружена '
                            '(ключ DPB не найден). Возможно, в файле нет макросов '
                            'или они не запаролены.',
            }
        return {
            'changed':  True,
            'data':     new_bytes,
            'patches':  n,
            'format':   'xls',
            'message':  f'Защита VBA-проекта снята. Заменено ключей: {n}. '
                        f'Откройте файл в Excel — при первом открытии возможно '
                        f'предупреждение о повреждении проекта, нажмите «Да», '
                        f'затем сохраните файл.',
        }

    # 2. Современный формат — zip-контейнер.
    if file_bytes[:4] != b'PK\x03\x04':
        raise ValueError(
            'Неподдерживаемый формат файла. Поддерживаются .xlsm, .xlsb, '
            '.xltm, .xlam и старый .xls.'
        )

    src = io.BytesIO(file_bytes)
    out = io.BytesIO()
    total_patches = 0
    vba_files_found = []

    with zipfile.ZipFile(src, 'r') as zin:
        vba_names = [
            n for n in zin.namelist()
            if n.lower().endswith('vbaproject.bin')
        ]
        if not vba_names:
            raise ValueError(
                'В файле нет VBA-проекта (vbaProject.bin не найден). '
                'Скорее всего, это обычный .xlsx без макросов — '
                'снимать защиту не с чего.'
            )

        with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in vba_names:
                    new_data, n = _patch_vba_bytes(data)
                    if n > 0:
                        vba_files_found.append(item.filename)
                        total_patches += n
                        data = new_data
                # Сохраняем оригинальные атрибуты (дата, метод сжатия и т.д.)
                zout.writestr(item, data)

    if total_patches == 0:
        return {
            'changed':  False,
            'data':     file_bytes,
            'patches':  0,
            'format':   'zip',
            'message':  'VBA-проект найден, но защита паролем не обнаружена '
                        '(ключ DPB отсутствует). Макросы и так открываются без пароля.',
        }

    return {
        'changed':  True,
        'data':     out.getvalue(),
        'patches':  total_patches,
        'format':   'zip',
        'message':  f'Защита VBA-проекта снята. Обработано файлов: '
                    f'{len(vba_files_found)}, заменено ключей: {total_patches}. '
                    f'Откройте файл в Excel: при первом открытии возможно '
                      f'предупреждение «обнаружена ошибка в проекте» — нажмите '
                      f'«Да», после чего сохраните файл. Пароля на VBA больше нет.',
      }

  
# Пространства имён, используемые в xlsx XML
NS = {
    'main':   'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    'r':      'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'mc':     'http://schemas.openxmlformats.org/markup-compatibility/2006',
    'x14ac':  'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac',
}

# Регистрируем пространства имён, чтобы ET не переименовывал их при записи.
# КРИТИЧНО: основной spreadsheetml-namespace регистрируется под пустым
# префиксом, иначе ET сериализует элементы как <main:workbook ...> /
# <main:worksheet ...> — Excel такие файлы открывает только через
# «восстановление», а в комбинации с потерянной декларацией ns в
# `mc:Ignorable` (см. _serialize_xml_preserve_decls) вообще отказывается.
ET.register_namespace('', NS['main'])
for prefix, uri in NS.items():
    if prefix == 'main':
        continue
    ET.register_namespace(prefix, uri)

# Дополнительные ns, которые могут встречаться в реальных файлах
EXTRA_NS = [
    ('x14',   'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'),
    ('xm',    'http://schemas.microsoft.com/office/excel/2006/main'),
    ('mc',    'http://schemas.openxmlformats.org/markup-compatibility/2006'),
    ('r',     'http://schemas.openxmlformats.org/officeDocument/2006/relationships'),
    ('x15',   'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main'),
]
for prefix, uri in EXTRA_NS:
    try:
        ET.register_namespace(prefix, uri)
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Вспомогательные функции
# ---------------------------------------------------------------------------

def _col_letter_to_num(col: str) -> int:
    """Перевод буквенного обозначения столбца в число (A=1, Z=26, AA=27…)."""
    num = 0
    for ch in col.upper():
        num = num * 26 + (ord(ch) - ord('A') + 1)
    return num


def _cell_ref_to_row_col(ref: str):
    """'C5' → (5, 3). Возвращает (row, col) или None при ошибке."""
    m = re.match(r'^([A-Za-z]+)(\d+)$', ref)
    if not m:
        return None
    return int(m.group(2)), _col_letter_to_num(m.group(1))


def _parse_xml_bytes(data: bytes):
    """Парсим XML, сохраняя объявления пространств имён."""
    return ET.fromstring(data)


def _serialize_xml(root: ET.Element, xml_declaration: bool = True) -> bytes:
    """Сериализуем XML-дерево обратно в байты."""
    return ET.tostring(
        root,
        encoding='UTF-8',
        xml_declaration=xml_declaration,
    )


# Открывающий корневой тег: <name attr="..." attr2="..."> или />.
_ROOT_TAG_RE = re.compile(rb'<([A-Za-z_][\w.-]*(?::[A-Za-z_][\w.-]*)?)\b([^>]*)>',
                          re.DOTALL)
_XMLNS_DECL_RE = re.compile(rb'xmlns(?::[A-Za-z_][\w.-]*)?="[^"]*"')
_MC_IGNORABLE_RE = re.compile(rb'mc:Ignorable="[^"]*"')


def _serialize_xml_preserve_decls(root: ET.Element, original: bytes,
                                  xml_declaration: bool = True) -> bytes:
    """Сериализует XML, восстанавливая декларации `xmlns:*` и `mc:Ignorable`
    из оригинального корневого элемента.

    Зачем: ElementTree не выводит объявления namespace, у которых нет ни
    одного потомка, использующего этот префикс. Но в OOXML они нужны,
    чтобы `mc:Ignorable="x14ac x15"` ссылался на реально объявленные
    префиксы. Без них Excel считает файл повреждённым.
    """
    out = _serialize_xml(root, xml_declaration=xml_declaration)

    orig_match = _ROOT_TAG_RE.search(original)
    new_match = _ROOT_TAG_RE.search(out)
    if not orig_match or not new_match:
        return out

    orig_attrs = orig_match.group(2) or b''
    new_attrs = new_match.group(2) or b''

    orig_xmlns = set(_XMLNS_DECL_RE.findall(orig_attrs))
    new_xmlns = set(_XMLNS_DECL_RE.findall(new_attrs))
    missing_xmlns = [d for d in _XMLNS_DECL_RE.findall(orig_attrs) if d not in new_xmlns]

    extra_attrs = b''
    for decl in missing_xmlns:
        extra_attrs += b' ' + decl

    # mc:Ignorable: если ET выкинул, но в оригинале был — возвращаем.
    orig_ig = _MC_IGNORABLE_RE.search(orig_attrs)
    new_ig = _MC_IGNORABLE_RE.search(new_attrs)
    if orig_ig and not new_ig:
        extra_attrs += b' ' + orig_ig.group(0)

    if not extra_attrs:
        return out

    # Вставляем дополнительные атрибуты в конец открывающего тега.
    start, end = new_match.span()
    tag_name = new_match.group(1)
    self_close = out[end - 2:end] == b'/>'
    if self_close:
        rebuilt = b'<' + tag_name + new_attrs + extra_attrs + b'/>'
    else:
        rebuilt = b'<' + tag_name + new_attrs + extra_attrs + b'>'
    return out[:start] + rebuilt + out[end:]


# ---------------------------------------------------------------------------
# Анализ макросов VBA
# ---------------------------------------------------------------------------
# Контекст: исходники макросов лежат в xl/vbaProject.bin (внутри xlsm/xlsb/
# xltm/xlam) либо в самом .xls (CFB-файл). vbaProject.bin — тоже CFB-контейнер,
# модули внутри сжаты алгоритмом MS-OVBA RLE (см. [MS-OVBA] §2.4).
#
# Лучший вариант — пакет oletools (системный python3-oletools): даёт
# распарсенные исходники для xls/xlsm/xlsb одинаково. Если его нет —
# минимальный fallback: сами читаем CFB и сами разжимаем модули.

import struct as _struct
import sys as _sys
import os as _os

# Если oletools не установлен системно — подхватываем из vendored-копии
# в cleaner/vendor/ (oletools, olefile, colorclass, pyparsing — чистый Python,
# никаких C-расширений и pip не требуется).
_VENDOR_DIR = _os.path.join(_os.path.dirname(_os.path.dirname(__file__)), 'vendor')
if _os.path.isdir(_VENDOR_DIR) and _VENDOR_DIR not in _sys.path:
    _sys.path.append(_VENDOR_DIR)

try:
    from oletools.olevba import VBA_Parser  # type: ignore
    _HAS_OLETOOLS = True
except Exception:
    VBA_Parser = None
    _HAS_OLETOOLS = False


def _extract_vba_bin(file_bytes: bytes) -> bytes:
    """Достаёт vbaProject.bin из xlsm/xlsb или возвращает байты .xls целиком."""
    if file_bytes[:8] == _CFB_MAGIC:
        return file_bytes  # старый .xls — уже CFB-файл с VBA внутри
    if file_bytes[:4] != b'PK\x03\x04':
        return b''
    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes), 'r') as zf:
            for name in zf.namelist():
                if name.lower().endswith('vbaproject.bin'):
                    return zf.read(name)
    except Exception:
        return b''
    return b''


# ----- Минимальный CFB-парсер (только то, что нужно для VBA) ---------------

def _cfb_streams(data: bytes) -> dict:
    """
    Возвращает {имя_стрима: bytes}. Имя — путь от корня через '/'.
    Поддерживает обычные сектора и mini-сектора. Без записи, только чтение.
    """
    if data[:8] != _CFB_MAGIC or len(data) < 512:
        return {}
    try:
        sector_shift = _struct.unpack_from('<H', data, 30)[0]
        mini_shift = _struct.unpack_from('<H', data, 32)[0]
        first_dir = _struct.unpack_from('<I', data, 48)[0]
        mini_cutoff = _struct.unpack_from('<I', data, 56)[0]
        first_mini_fat = _struct.unpack_from('<I', data, 60)[0]
        first_difat = _struct.unpack_from('<I', data, 68)[0]
        num_difat = _struct.unpack_from('<I', data, 72)[0]
    except Exception:
        return {}

    sec_size = 1 << sector_shift
    mini_size = 1 << mini_shift
    if sec_size <= 0 or sec_size > 1 << 20:
        return {}

    def sec_offset(sid: int) -> int:
        return (sid + 1) * sec_size

    def read_sec(sid: int) -> bytes:
        off = sec_offset(sid)
        return data[off:off + sec_size]

    # DIFAT: 109 entries в header + extension chain
    difat = list(_struct.unpack_from('<109I', data, 76))
    sid = first_difat
    safety = 0
    while sid < 0xFFFFFFFE and num_difat > 0 and safety < 10000:
        sec = read_sec(sid)
        if len(sec) < sec_size:
            break
        ents = _struct.unpack('<{}I'.format(sec_size // 4), sec)
        difat.extend(ents[:-1])
        sid = ents[-1]
        num_difat -= 1
        safety += 1

    # FAT
    fat = []
    for fsid in difat:
        if fsid >= 0xFFFFFFFE:
            continue
        sec = read_sec(fsid)
        if len(sec) < sec_size:
            continue
        fat.extend(_struct.unpack('<{}I'.format(sec_size // 4), sec))

    def chain(start: int, fat_arr) -> list:
        ids = []
        cur = start
        seen = set()
        while cur < 0xFFFFFFFE and cur < len(fat_arr) and cur not in seen:
            seen.add(cur)
            ids.append(cur)
            cur = fat_arr[cur]
        return ids

    def read_chain(start: int, size: int = -1) -> bytes:
        chunks = [read_sec(s) for s in chain(start, fat)]
        out = b''.join(chunks)
        return out if size < 0 else out[:size]

    # Mini-FAT и mini-stream (живёт в стриме корневого entry)
    mini_fat_data = read_chain(first_mini_fat) if first_mini_fat < 0xFFFFFFFE else b''
    mini_fat = list(_struct.unpack('<{}I'.format(len(mini_fat_data) // 4), mini_fat_data)) \
        if mini_fat_data else []

    # Directory
    dir_data = read_chain(first_dir)
    n = len(dir_data) // 128
    entries = []
    for i in range(n):
        e = dir_data[i * 128:(i + 1) * 128]
        nm_len = _struct.unpack_from('<H', e, 64)[0]
        if nm_len == 0:
            entries.append(None)
            continue
        try:
            name = e[:max(0, nm_len - 2)].decode('utf-16-le', errors='replace')
        except Exception:
            name = ''
        etype = e[66]
        left, right, child = _struct.unpack_from('<III', e, 68)
        start_sid = _struct.unpack_from('<I', e, 116)[0]
        size = _struct.unpack_from('<Q', e, 120)[0]
        entries.append({
            'name': name, 'type': etype, 'left': left, 'right': right,
            'child': child, 'sid': start_sid, 'size': size,
        })

    if not entries or entries[0] is None:
        return {}
    root = entries[0]
    mini_data = read_chain(root['sid'], root['size']) if root['sid'] < 0xFFFFFFFE else b''

    def read_stream(e):
        if e['size'] < mini_cutoff:
            ids = chain(e['sid'], mini_fat)
            chunks = [mini_data[s * mini_size:(s + 1) * mini_size] for s in ids]
            return b''.join(chunks)[:e['size']]
        return read_chain(e['sid'], e['size'])

    streams = {}

    def walk(idx, path):
        if idx >= len(entries) or entries[idx] is None:
            return
        e = entries[idx]
        full = path + '/' + e['name'] if path else e['name']
        if e['type'] == 2:  # stream
            try:
                streams[full] = read_stream(e)
            except Exception:
                pass
        elif e['type'] in (1, 5) and e['child'] != 0xFFFFFFFF:
            walk(e['child'], full if e['type'] == 1 else '')
        if e['left'] != 0xFFFFFFFF:
            walk(e['left'], path)
        if e['right'] != 0xFFFFFFFF:
            walk(e['right'], path)

    try:
        walk(0, '')
    except RecursionError:
        pass
    return streams


# ----- MS-OVBA RLE декомпрессия --------------------------------------------

def _ovba_decompress(data: bytes) -> bytes:
    """Реализация Decompression согласно [MS-OVBA] 2.4.1."""
    if not data or data[0] != 0x01:
        return b''
    out = bytearray()
    pos = 1
    n = len(data)
    while pos + 1 < n:
        header = _struct.unpack_from('<H', data, pos)[0]
        pos += 2
        chunk_size = (header & 0x0FFF) + 3
        chunk_sig = (header >> 12) & 0x07
        chunk_flag = (header >> 15) & 0x01
        chunk_end = pos + chunk_size - 2
        if chunk_sig != 0b011 or chunk_end > n:
            break
        if chunk_flag == 0:
            out.extend(data[pos:chunk_end])
            pos = chunk_end
            continue
        chunk_decomp_start = len(out)
        while pos < chunk_end:
            flag_byte = data[pos]
            pos += 1
            for bit in range(8):
                if pos >= chunk_end:
                    break
                if not (flag_byte & (1 << bit)):
                    out.append(data[pos])
                    pos += 1
                else:
                    if pos + 1 >= chunk_end + 1:
                        break
                    token = _struct.unpack_from('<H', data, pos)[0]
                    pos += 2
                    diff = len(out) - chunk_decomp_start
                    if diff < 1:
                        diff = 1
                    bit_count = max(4, (diff - 1).bit_length())
                    length_mask = 0xFFFF >> bit_count
                    offset_mask = (~length_mask) & 0xFFFF
                    length = (token & length_mask) + 3
                    offset = ((token & offset_mask) >> (16 - bit_count)) + 1
                    src = len(out) - offset
                    if src < 0:
                        break
                    for i in range(length):
                        out.append(out[src + i])
    return bytes(out)


def _vba_modules_fallback(vba_bin: bytes) -> list:
    """Fallback без oletools: парсим CFB и достаём модули вручную."""
    streams = _cfb_streams(vba_bin)
    if not streams:
        return []
    # Имена и типы модулей перечислены в стриме PROJECT (plain ASCII).
    project = b''
    for k, v in streams.items():
        if k.upper().endswith('/PROJECT') or k.upper() == 'PROJECT':
            project = v
            break
    module_names = []
    if project:
        try:
            txt = project.decode('cp1252', errors='ignore')
        except Exception:
            txt = project.decode('latin-1', errors='ignore')
        for m in re.finditer(r'(?im)^\s*(?:Document|Module|Class|BaseClass|Package)\s*=\s*([^=\r\n]+?)(?:/|$)', txt):
            module_names.append(m.group(1).strip())
    # У каждого модуля в CFB есть отдельный стрим. Пройдём все стримы и
    # разожмём те, чьё имя совпадает с найденным.
    modules = []
    candidate_streams = {k.split('/')[-1]: v for k, v in streams.items()}
    targets = set(module_names) or set(candidate_streams.keys())
    for name in targets:
        raw = candidate_streams.get(name) or candidate_streams.get(name.lower())
        if not raw:
            continue
        # У потоков модулей в начале есть PerformanceCache — нужно найти
        # байт 0x01 (старт сжатого контейнера) и от него разжимать.
        idx = raw.find(b'\x01')
        if idx < 0:
            continue
        src = _ovba_decompress(raw[idx:])
        if not src:
            continue
        try:
            text = src.decode('cp1252', errors='replace')
        except Exception:
            text = src.decode('latin-1', errors='replace')
        modules.append({
            'name': name,
            'kind': 'module',
            'source': text,
            'lines': text.count('\n') + 1,
            'size': len(src),
        })
    return modules


def _scan_vba_findings(source: str, mod_count: int) -> list:
    """Ищем антипаттерны в собранных исходниках."""
    findings = []

    def add(severity, code, message, count=0, examples=None):
        findings.append({
            'severity': severity,        # 'error' | 'warn' | 'info'
            'code': code,
            'message': message,
            'count': count,
            'examples': (examples or [])[:3],
        })

    src = source
    src_lower = src.lower()

    # Option Explicit
    if mod_count and src.count('Option Explicit') < mod_count:
        add('warn', 'no_option_explicit',
            'В части модулей не объявлен Option Explicit. '
            'Без него опечатки в именах переменных молча создают новые Variant — '
            'добавьте «Option Explicit» в начало каждого модуля.',
            count=mod_count - src.count('Option Explicit'))

    # .Select / .Activate
    sel = re.findall(r'\.\s*(Select|Activate)\b', src)
    if sel:
        add('warn', 'select_activate',
            f'Найдено вызовов .Select/.Activate: {len(sel)}. Это самый частый '
            f'тормоз: каждое такое обращение перерисовывает экран и переключает '
            f'фокус. Замените на прямые ссылки: вместо Range("A1").Select : '
            f'Selection.Value = ... — пишите Range("A1").Value = ...',
            count=len(sel))

    # ScreenUpdating / Calculation / EnableEvents — проверяем парность
    for prop, hint in [
        ('ScreenUpdating',
         'Application.ScreenUpdating = False ускоряет цикл по ячейкам '
         'в десятки раз. Не забывайте вернуть True в конце (и в обработчике '
         'ошибок).'),
        ('Calculation',
         'Application.Calculation = xlCalculationManual отключает пересчёт '
         'на время работы макроса. Обязательно верните xlCalculationAutomatic.'),
        ('EnableEvents',
         'Application.EnableEvents = False отключает обработчики событий '
         '(Worksheet_Change и т.п.) — обязательно вернуть True.'),
    ]:
        false_n = len(re.findall(rf'Application\s*\.\s*{prop}\s*=\s*False', src, re.I))
        true_n = len(re.findall(rf'Application\s*\.\s*{prop}\s*=\s*True', src, re.I))
        if false_n == 0 and prop == 'ScreenUpdating':
            add('info', f'no_{prop.lower()}',
                f'Нигде не отключается Application.{prop}. {hint}')
        elif false_n > true_n:
            add('error', f'unbalanced_{prop.lower()}',
                f'Application.{prop} выключается ({false_n} раз), '
                f'но включается обратно ({true_n} раз) — '
                f'после ошибки в макросе пользователь останется с замороженным '
                f'Excel. {hint}',
                count=false_n - true_n)

    # ActiveSheet / ActiveWorkbook в коде (медленнее и ломается при переключении)
    act = len(re.findall(r'\bActive(Sheet|Workbook|Cell|Window)\b', src))
    if act > 5:
        add('info', 'active_objects',
            f'Обращения к Active*: {act}. Это хрупко — стоит пользователю '
            f'переключить вкладку, и макрос пишет не туда. Передавайте '
            f'конкретный Worksheet/Workbook через переменные.',
            count=act)

    # Cells/Range в цикле без Set (типичный признак — много обращений в одной строке)
    in_loop_cells = 0
    in_for = False
    for line in src.split('\n'):
        s = line.strip()
        if re.match(r'^\s*(For|Do|While)\b', s, re.I):
            in_for = True
        elif re.match(r'^\s*(Next|Loop|Wend)\b', s, re.I):
            in_for = False
        elif in_for and re.search(r'\b(Cells|Range)\s*\(', s):
            in_loop_cells += 1
    if in_loop_cells > 20:
        add('warn', 'cells_in_loop',
            f'Обращения к Cells(...) / Range(...) внутри циклов: ~{in_loop_cells}. '
            f'Каждое обращение к ячейке — отдельный COM-вызов. Загрузите диапазон '
            f'в массив: arr = Range("A1:Z1000").Value, обработайте массив, '
            f'затем выгрузите обратно одним присвоением. Ускорение — обычно '
            f'в 50–500 раз.',
            count=in_loop_cells)

    # .Copy + .PasteSpecial xlPasteValues
    if re.search(r'\.Copy\b', src) and re.search(r'PasteSpecial.*xlPasteValues', src, re.I):
        add('info', 'copy_paste_values',
            'Используется .Copy + PasteSpecial xlPasteValues. Прямое '
            'присвоение Destination.Value = Source.Value быстрее и не '
            'затрагивает буфер обмена.')

    # Application.Volatile в UDF
    if re.search(r'Application\s*\.\s*Volatile', src, re.I):
        add('warn', 'application_volatile',
            'Найден Application.Volatile — UDF будет пересчитываться при '
            'любом изменении в книге. Используйте только если функция реально '
            'зависит от «летучих» данных (NOW, RAND).')

    # On Error Resume Next без On Error Goto 0
    on_err_resume = len(re.findall(r'On\s+Error\s+Resume\s+Next', src, re.I))
    on_err_goto0 = len(re.findall(r'On\s+Error\s+GoTo\s+0', src, re.I))
    if on_err_resume > on_err_goto0:
        add('warn', 'silenced_errors',
            f'On Error Resume Next встречается {on_err_resume} раз, '
            f'а On Error GoTo 0 — {on_err_goto0}. Глушение ошибок без '
            f'последующего восстановления маскирует баги. Включайте '
            f'Resume Next точечно и сразу выключайте.',
            count=on_err_resume - on_err_goto0)

    # WinAPI Declare
    declares = re.findall(r'(?im)^\s*(?:Public|Private)?\s*Declare\s+(?:PtrSafe\s+)?(?:Function|Sub)\s+(\w+)', src)
    if declares:
        add('info', 'winapi_declares',
            f'Объявлено WinAPI-функций (Declare): {len(declares)}. '
            f'Проверьте PtrSafe и совместимость с 64-битным Office. '
            f'Часть из них: {", ".join(declares[:5])}.',
            count=len(declares))

    # Подозрительные / тяжёлые API
    for pat, code, sev, msg in [
        (r'CreateObject\s*\(\s*"Scripting\.FileSystemObject"\s*\)',
         'fso', 'info',
         'Используется FileSystemObject — нормально, но требует ссылки '
         'на Microsoft Scripting Runtime, иначе придётся CreateObject.'),
        (r'CreateObject\s*\(\s*"WScript\.Shell"\s*\)',
         'wscript_shell', 'warn',
         'CreateObject("WScript.Shell") — запуск внешних команд. '
         'Антивирусы и групповые политики часто такое блокируют.'),
        (r'\bShell\s*\(',
         'shell', 'warn',
         'Вызов Shell(...) — запуск внешних процессов. Убедитесь, что путь '
         'и аргументы экранированы.'),
        (r'CreateObject\s*\(\s*"ADODB\.',
         'adodb', 'info',
         'Используется ADODB — соединение с БД из макроса. '
         'Закрывайте Connection/Recordset в Cleanup, иначе утечка.'),
        (r'\bDoEvents\b',
         'doevents', 'info',
         'DoEvents в цикле — отдаёт управление UI и сильно замедляет '
         'обработку. Оставьте только в местах, где нужна реакция на отмену.'),
        (r'\bGetObject\s*\(',
         'getobject', 'info',
         'GetObject(...) — обращение к уже открытому файлу/COM-объекту. '
         'Проверьте обработку случая, когда объекта нет.'),
    ]:
        m = re.findall(pat, src, re.I)
        if m:
            add(sev, code, f'{msg} (найдено: {len(m)})', count=len(m))

    # Большие модули
    return findings


def _vba_modules_via_oletools(file_bytes: bytes, filename: str) -> list:
    """Возвращает [{name, kind, source, lines, size}] через oletools."""
    parser = VBA_Parser(filename or 'in.bin', data=file_bytes)
    if not parser.detect_vba_macros():
        return []
    out = []
    for (_fname, stream_path, vba_filename, vba_code) in parser.extract_macros():
        if not vba_code:
            continue
        out.append({
            'name': vba_filename or stream_path or 'Module',
            'kind': 'module',
            'source': vba_code,
            'lines': vba_code.count('\n') + 1,
            'size': len(vba_code.encode('utf-8', errors='ignore')),
        })
    try:
        parser.close()
    except Exception:
        pass
    return out


def analyze_macros(file_bytes: bytes, filename: str = '') -> dict:
    """
    Полный анализ VBA-макросов: список модулей, размеры, антипаттерны,
    рекомендации по оптимизации. Работает для xlsm/xlsb/xltm/xlam/xls.
    """
    result = {
        'has_macros': False,
        'oletools_available': _HAS_OLETOOLS,
        'filename': filename,
        'modules_count': 0,
        'total_lines': 0,
        'modules': [],     # [{name, lines, size, kind, preview}]
        'findings': [],    # [{severity, code, message, count, examples}]
        'note': '',
    }

    # Достаём vbaProject.bin (или сам .xls целиком)
    vba_bin = _extract_vba_bin(file_bytes)
    if not vba_bin and not (file_bytes[:8] == _CFB_MAGIC):
        result['note'] = 'В файле не найден vbaProject.bin — макросов нет.'
        return result

    modules = []
    if _HAS_OLETOOLS:
        try:
            modules = _vba_modules_via_oletools(file_bytes, filename)
        except Exception as e:
            result['note'] = f'oletools не справился ({e}), пробуем встроенный парсер.'
            modules = _vba_modules_fallback(vba_bin or file_bytes)
    else:
        modules = _vba_modules_fallback(vba_bin or file_bytes)
        result['note'] = (
            'Для самого точного разбора макросов установите системный пакет '
            'python3-oletools (apt-get install python3-oletools). '
            'Сейчас используется встроенный парсер — он работает, но реже '
            'видит модули с нестандартной упаковкой.'
        )

    if not modules:
        result['note'] = (result['note'] + ' ').strip() + \
            ' Модули VBA не удалось извлечь — возможно, в файле нет макросов.'
        return result

    result['has_macros'] = True
    result['modules_count'] = len(modules)
    result['total_lines'] = sum(m['lines'] for m in modules)

    # Урезаем превью, чтобы JSON не раздулся
    for m in modules:
        result['modules'].append({
            'name':    m['name'],
            'kind':    m.get('kind', 'module'),
            'lines':   m['lines'],
            'size':    m['size'],
            'preview': m['source'][:1500],
        })

    # Собираем единый текст и ищем антипаттерны
    full_src = '\n'.join(m['source'] for m in modules)
    result['findings'] = _scan_vba_findings(full_src, len(modules))

    # «Тяжёлые» модули
    heavy = [m for m in modules if m['lines'] > 1000]
    if heavy:
        result['findings'].append({
            'severity': 'info',
            'code': 'large_modules',
            'message': (
                f'Крупных модулей (>1000 строк): {len(heavy)}. '
                f'Большие модули сложно поддерживать — разделите по '
                f'ответственности. Самые большие: '
                + ', '.join(f'{m["name"]} ({m["lines"]} стр.)' for m in heavy[:3])
            ),
            'count': len(heavy),
            'examples': [m['name'] for m in heavy[:3]],
        })

    return result


# ---------------------------------------------------------------------------
# Построчный отчёт с готовыми правками (без модификации файла)
# ---------------------------------------------------------------------------

# Шаблоны для построчного сканера: (regex, code, severity, message, suggestion)
# severity: 'crit' / 'warn' / 'info'
_LINE_RULES = [
    (re.compile(r'(?i)\.Select\b'), 'select_activate', 'warn',
     'Использование .Select / Selection.X замедляет код и часто ломается '
     'при сменах активного листа.',
     'Замените цепочку Range("A1").Select : Selection.Value = X '
     'на прямое присвоение Range("A1").Value = X (через With ... End With, '
     'если действий несколько).'),
    (re.compile(r'(?i)\.Activate\b'), 'select_activate', 'warn',
     'Аналогично .Select — лишний COM-вызов, привязка к UI.',
     'Вместо ws.Activate : Range(...) используйте ws.Range(...) напрямую.'),
    (re.compile(r'(?i)\bApplication\s*\.\s*Volatile\b'), 'volatile', 'warn',
     'Application.Volatile делает UDF «летучей» — пересчёт при любом изменении.',
     'Уберите, если функция не зависит от NOW/RAND/INDIRECT. Иначе оставьте, '
     'но вынесите такую UDF в отдельный модуль и не вызывайте из массивов.'),
    (re.compile(r'(?i)On\s+Error\s+Resume\s+Next'), 'silenced_errors', 'warn',
     'On Error Resume Next глушит ВСЕ ошибки до конца процедуры или до '
     'следующей директивы On Error.',
     'Сразу после рискованного блока поставьте On Error GoTo 0, чтобы '
     'дальше ошибки снова всплывали. Идеально — обернуть только нужные '
     'строки и проверить Err.Number.'),
    (re.compile(r'(?im)^\s*(?:Public|Private)?\s*Declare\s+(?!PtrSafe)\s*(?:Function|Sub)\b'),
     'declare_no_ptrsafe', 'crit',
     'Declare без PtrSafe — макрос упадёт в 64-битном Office.',
     'Добавьте PtrSafe и при необходимости тип LongPtr для параметров-'
     'указателей: Declare PtrSafe Function ... Lib "..." (ByVal hWnd As LongPtr) ...'),
    (re.compile(r'(?i)CreateObject\s*\(\s*"WScript\.Shell"\s*\)'), 'wscript_shell', 'warn',
     'CreateObject("WScript.Shell") — антивирус и групповые политики часто '
     'такое блокируют.',
     'Если нужен запуск процесса — используйте Shell с минимальным набором '
     'аргументов и логируйте код возврата. Если можно обойтись — обойдитесь.'),
    (re.compile(r'(?i)\bShell\s*\('), 'shell', 'warn',
     'Shell(...) запускает внешний процесс асинхронно и без проверки результата.',
     'Экранируйте путь и аргументы (кавычки), а лучше используйте '
     'WScript.Shell.Run с bWaitOnReturn = True и проверкой кода возврата.'),
    (re.compile(r'(?i)\bDoEvents\b'), 'doevents', 'info',
     'DoEvents в горячем цикле сильно замедляет обработку.',
     'Оставьте DoEvents только там, где реально нужна реакция UI '
     '(например, кнопка «Отмена»). В обычных циклах удалите.'),
    (re.compile(r'(?i)\.Copy\b.*PasteSpecial.*xlPasteValues'), 'copy_paste_values', 'info',
     'Copy + PasteSpecial xlPasteValues использует буфер обмена и теряет его '
     'содержимое для пользователя.',
     'Замените на прямое присвоение: Destination.Value = Source.Value '
     '(работает для диапазонов одинакового размера, быстрее в разы).'),
]

# Регулярка «обращение к ячейке внутри For» — отслеживается контекстно
_RE_FOR_OPEN  = re.compile(r'(?i)^\s*For\b')
_RE_FOR_CLOSE = re.compile(r'(?i)^\s*Next\b')
_RE_CELL_REF  = re.compile(r'(?i)\b(?:Cells\s*\(|Range\s*\()')

# Точка входа Sub без аргументов — кандидат на обёртку производительности
_RE_SUB_ENTRY = re.compile(
    r'(?im)^\s*(?:Public\s+|Private\s+)?Sub\s+([A-Za-z_]\w*)\s*\(\s*\)\s*$'
)


def _scan_lines(module_name: str, source: str) -> list:
    """
    Построчный скан модуля. Возвращает [{line, severity, code, message,
    original, suggestion, module}].
    """
    out = []
    lines = source.splitlines()
    in_for = 0
    for i, raw in enumerate(lines, start=1):
        line = raw.rstrip()

        # Контекст For ... Next
        if _RE_FOR_OPEN.search(line):
            in_for += 1
        if _RE_FOR_CLOSE.search(line) and in_for > 0:
            in_for -= 1

        # Доступ к ячейкам внутри For — главный источник тормозов
        if in_for > 0 and _RE_CELL_REF.search(line) and not line.lstrip().startswith("'"):
            out.append({
                'module':     module_name,
                'line':       i,
                'severity':   'crit',
                'code':       'cells_in_loop',
                'message':    'Обращение к Cells/Range внутри For — каждое чтение/запись это COM-вызов.',
                'original':   line.strip(),
                'suggestion':
                    'Загрузите весь диапазон в массив ДО цикла: '
                    'arr = Range("A1:Z" & lastRow).Value, работайте с arr(i, j) внутри For, '
                    'а в конце выгрузите обратно одним присвоением: '
                    'Range("A1:Z" & lastRow).Value = arr. Ускорение обычно в 50–500 раз.',
            })

        # Простые «строчные» правила
        for rx, code, sev, msg, sug in _LINE_RULES:
            if rx.search(line) and not line.lstrip().startswith("'"):
                out.append({
                    'module':   module_name,
                    'line':     i,
                    'severity': sev,
                    'code':     code,
                    'message':  msg,
                    'original': line.strip(),
                    'suggestion': sug,
                })
    return out


def _module_missing_option_explicit(source: str) -> bool:
    head = '\n'.join(source.splitlines()[:30])
    return not re.search(r'(?im)^\s*Option\s+Explicit\b', head)


_PERF_WRAPPER_SNIPPET = '''\
' ===== Шаблон обёртки производительности =====
' Вставьте в начало "точки входа" (Sub без аргументов).
' Восстановление состояния обязательно делать в одном месте через GoTo,
' чтобы при любой ошибке настройки Excel вернулись к норме.

Sub ВашSub()
    Dim prevScreen   As Boolean
    Dim prevEvents   As Boolean
    Dim prevCalc     As XlCalculation
    Dim prevDispAlerts As Boolean

    prevScreen     = Application.ScreenUpdating
    prevEvents     = Application.EnableEvents
    prevCalc       = Application.Calculation
    prevDispAlerts = Application.DisplayAlerts

    On Error GoTo CleanExit
    Application.ScreenUpdating = False
    Application.EnableEvents   = False
    Application.Calculation    = xlCalculationManual
    Application.DisplayAlerts  = False

    ' --- ВАШ КОД ЗДЕСЬ ---

CleanExit:
    Application.ScreenUpdating = prevScreen
    Application.EnableEvents   = prevEvents
    Application.Calculation    = prevCalc
    Application.DisplayAlerts  = prevDispAlerts
    If Err.Number <> 0 Then
        MsgBox "Ошибка " & Err.Number & ": " & Err.Description, vbExclamation
    End If
End Sub
'''


def generate_fix_report(file_bytes: bytes, filename: str = '') -> str:
    """
    Текстовый отчёт с построчными правками для VBA. Файл не трогаем.
    Возвращает готовый UTF-8 текст для скачивания.
    """
    out = []
    sep = '=' * 78
    sub = '-' * 78
    out.append(sep)
    out.append(f'  Отчёт по оптимизации макросов VBA — {filename or "файл"}')
    out.append(sep)
    out.append('')
    out.append('Этот отчёт НЕ изменяет ваш файл. Откройте редактор VBA (Alt+F11)')
    out.append('и применяйте правки вручную — так безопаснее. После каждой группы')
    out.append('правок запускайте макрос и проверяйте результат.')
    out.append('')

    # Достаём модули — теми же путями, что и анализатор
    vba_bin = _extract_vba_bin(file_bytes)
    modules = []
    if _HAS_OLETOOLS:
        try:
            modules = _vba_modules_via_oletools(file_bytes, filename)
        except Exception:
            modules = _vba_modules_fallback(vba_bin or file_bytes)
    else:
        modules = _vba_modules_fallback(vba_bin or file_bytes)

    if not modules:
        out.append('Модули VBA не найдены. Возможно, в файле нет макросов или')
        out.append('они хранятся в нестандартном виде. Отчёт пуст.')
        return '\n'.join(out) + '\n'

    # Сводка
    total_lines = sum(m.get('lines', 0) for m in modules)
    out.append(f'Найдено модулей: {len(modules)}')
    out.append(f'Всего строк кода: {total_lines}')
    out.append(f'Точный режим (oletools): {"да" if _HAS_OLETOOLS else "нет — встроенный парсер"}')
    out.append('')

    # Раздел 1: общий шаблон-обёртка
    out.append(sep)
    out.append('  1. ШАБЛОН ОБЁРТКИ ПРОИЗВОДИТЕЛЬНОСТИ (для копирования)')
    out.append(sep)
    out.append('')
    out.append('Скопируйте шаблон ниже и оберните им каждую «точку входа» макроса —')
    out.append('Sub без аргументов, который пользователь запускает с кнопки или из')
    out.append('списка макросов. Это даст ускорение в разы и гарантирует, что')
    out.append('ScreenUpdating/Calculation/Events вернутся в нормальное состояние')
    out.append('даже при ошибке.')
    out.append('')
    out.append(_PERF_WRAPPER_SNIPPET)
    out.append('')

    # Раздел 2: список «точек входа» в проекте
    entry_points = []
    for m in modules:
        for mt in _RE_SUB_ENTRY.finditer(m['source']):
            entry_points.append((m['name'], mt.group(1)))
    if entry_points:
        out.append(sep)
        out.append('  2. КАНДИДАТЫ НА ОБЁРТКУ (Sub без аргументов)')
        out.append(sep)
        out.append('')
        out.append('Эти процедуры выглядят как точки входа — оберните их шаблоном выше:')
        out.append('')
        for mod_name, sub_name in entry_points:
            out.append(f'  • Модуль {mod_name}: Sub {sub_name}()')
        out.append('')

    # Раздел 3: модули без Option Explicit
    no_oe = [m['name'] for m in modules if _module_missing_option_explicit(m['source'])]
    if no_oe:
        out.append(sep)
        out.append('  3. МОДУЛИ БЕЗ Option Explicit')
        out.append(sep)
        out.append('')
        out.append('Без Option Explicit опечатки в именах превращаются в новые')
        out.append('переменные со значением Empty — и баги ловятся уже на проде.')
        out.append('Добавьте первой строкой в каждый из этих модулей:')
        out.append('')
        out.append('    Option Explicit')
        out.append('')
        out.append('Список модулей, где нужно добавить:')
        for n in no_oe:
            out.append(f'  • {n}')
        out.append('')

    # Раздел 4: построчные правки
    out.append(sep)
    out.append('  4. ПОСТРОЧНЫЕ ПРАВКИ ПО МОДУЛЯМ')
    out.append(sep)
    out.append('')
    sev_label = {'crit': '[КРИТ]', 'warn': '[ВАЖНО]', 'info': '[ИНФО]'}
    grand_total = 0

    for m in modules:
        findings = _scan_lines(m['name'], m['source'])
        out.append(sub)
        out.append(f'Модуль: {m["name"]}    ({m.get("lines", 0)} строк, '
                   f'{m.get("size", 0)} Б, тип: {m.get("kind", "module")})')
        out.append(sub)
        if not findings:
            out.append('  Антипаттернов не найдено — модуль выглядит чистым.')
            out.append('')
            continue

        # Сортируем по строке
        findings.sort(key=lambda x: (x['line'], x['code']))
        # Группируем подряд одинаковые правила, чтобы не повторять рекомендацию
        prev_code = None
        for f in findings:
            grand_total += 1
            tag = sev_label.get(f['severity'], '[ИНФО]')
            out.append(f'  {tag}  строка {f["line"]:>5}  [{f["code"]}]')
            out.append(f'         БЫЛО:  {f["original"]}')
            if f['code'] != prev_code:
                # Полное описание + рекомендация только при смене типа правки
                out.append(f'         СУТЬ:  {f["message"]}')
                # Разбиваем длинную рекомендацию по 76 символов с отступом
                wrapped = []
                cur = ''
                for word in f['suggestion'].split():
                    if len(cur) + len(word) + 1 > 70:
                        wrapped.append(cur); cur = word
                    else:
                        cur = (cur + ' ' + word).strip()
                if cur: wrapped.append(cur)
                for j, w in enumerate(wrapped):
                    out.append(('         ПРАВКА:' if j == 0 else '                ') + ' ' + w)
            else:
                out.append('         ПРАВКА: см. выше — то же правило, та же рекомендация.')
            out.append('')
            prev_code = f['code']

    out.append(sep)
    out.append(f'  ИТОГО найдено замечаний: {grand_total}')
    out.append(sep)
    out.append('')
    out.append('Порядок применения по приоритету:')
    out.append('  1) [КРИТ]  — править в первую очередь, иначе макрос медленный/ломается.')
    out.append('  2) [ВАЖНО] — править после критических, измеримый прирост скорости.')
    out.append('  3) [ИНФО]  — стилистика и хорошие практики, на ваше усмотрение.')
    out.append('')
    out.append('После каждой правки запускайте макрос и проверяйте, что результат не')
    out.append('изменился. Перед массовой переделкой сделайте копию файла.')
    out.append('')

    return '\n'.join(out) + '\n'


# ---------------------------------------------------------------------------
# Анализ файла
# ---------------------------------------------------------------------------

def analyze_file(file_bytes: bytes) -> dict:
    """
    Читает xlsx и возвращает информацию:
    - sheets: список листов
    - has_conditional_color: есть ли условное форматирование по цвету (заливка/шрифт)
    - has_external_links: есть ли внешние связи
    - protected_sheets: список защищённых листов
    - used_range_ok: True если используемый диапазон соответствует данным
    - has_comments: есть ли примечания
    - has_hyperlinks: есть ли гиперссылки
    - has_formulas: есть ли формулы
    - has_conditional_formatting: есть ли любое условное форматирование
    """
    result = {
        'sheets': [],
        'has_conditional_color': False,
        'conditional_color_details': [],
        'has_external_links': False,
        'protected_sheets': [],
        'used_range_ok': True,
        'used_range_issues': [],
        'has_comments': False,
        'has_hyperlinks': False,
        'has_formulas': False,
        'has_conditional_formatting': False,
        'has_workbook_protection': False,
        'is_encrypted': False,
    }

    # Если файл зашифрован паролем на открытие — внутрь не заглянуть,
    # сразу возвращаем флаг. Полный анализ возможен только после расшифровки.
    if is_encrypted_file(file_bytes):
        result['is_encrypted'] = True
        return result

    with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
        names = zf.namelist()

        # --- Внешние связи ---
        ext_link_files = [n for n in names if n.startswith('xl/externalLinks/') and n.endswith('.xml')]
        if ext_link_files:
            result['has_external_links'] = True

        # Также проверяем workbook.xml на наметки связей и защиту книги
        if 'xl/workbook.xml' in names:
            wb_xml = zf.read('xl/workbook.xml')
            if b'externalLink' in wb_xml or b'definedName' in wb_xml and b'[' in wb_xml:
                result['has_external_links'] = True
            if b'workbookProtection' in wb_xml:
                result['has_workbook_protection'] = True

        # --- Примечания ---
        comment_files = [n for n in names if re.match(r'xl/comments\d+\.xml', n)
                         or n.startswith('xl/threadedComments/')]
        if comment_files:
            result['has_comments'] = True

        # --- Листы: защита, условное форматирование, диапазон, гиперссылки, формулы ---
        sheet_files = [n for n in names if re.match(r'xl/worksheets/sheet\d+\.xml', n)]

        # Читаем имена листов из workbook.xml
        sheet_names = {}
        if 'xl/workbook.xml' in names:
            try:
                wb_root = _parse_xml_bytes(zf.read('xl/workbook.xml'))
                ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
                for i, sh in enumerate(wb_root.iter(f'{{{ns}}}sheet'), start=1):
                    sheet_names[f'xl/worksheets/sheet{i}.xml'] = sh.get('name', f'Лист{i}')
            except Exception:
                pass

        for sf in sorted(sheet_files):
            sname = sheet_names.get(sf, sf)
            result['sheets'].append(sname)

            try:
                sheet_xml = zf.read(sf)
                sheet_root = _parse_xml_bytes(sheet_xml)
                ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

                # Защита листа
                protection = sheet_root.find(f'{{{ns}}}sheetProtection')
                if protection is not None and protection.get('sheet') == '1':
                    result['protected_sheets'].append(sname)

                # Гиперссылки
                if sheet_root.find(f'{{{ns}}}hyperlinks') is not None:
                    result['has_hyperlinks'] = True

                # Формулы
                if next(sheet_root.iter(f'{{{ns}}}f'), None) is not None:
                    result['has_formulas'] = True

                # Используемый диапазон
                dim_el = sheet_root.find(f'{{{ns}}}dimension')
                if dim_el is not None:
                    dim_ref = dim_el.get('ref', '')
                    max_real_row = 0
                    for row_el in sheet_root.iter(f'{{{ns}}}row'):
                        r = int(row_el.get('r', 0))
                        has_data = False
                        for c_el in row_el:
                            v = c_el.find(f'{{{ns}}}v')
                            if v is not None and v.text:
                                has_data = True
                                break
                            is_el = c_el.find(f'{{{ns}}}is')
                            if is_el is not None:
                                has_data = True
                                break
                        if has_data:
                            max_real_row = max(max_real_row, r)

                    if ':' in dim_ref:
                        end_ref = dim_ref.split(':')[1]
                        rc = _cell_ref_to_row_col(end_ref)
                        if rc:
                            declared_last_row = rc[0]
                            if declared_last_row > max_real_row + 5 and declared_last_row > 100:
                                result['used_range_ok'] = False
                                result['used_range_issues'].append(
                                    f'{sname}: объявлен диапазон до строки {declared_last_row}, '
                                    f'реальные данные заканчиваются на строке {max_real_row}'
                                )

                # Условное форматирование.
                # findall (только прямые потомки), а НЕ iter: iter() рекурсивно
                # пробегает всё дерево листа (включая sheetData со всеми ячейками),
                # что на «грязном» файле в десятки мегабайт XML делает анализ
                # ощутимо медленнее самой очистки. У <worksheet> правила
                # <conditionalFormatting> лежат строго на верхнем уровне.
                #
                # Группировка: один <conditionalFormatting sqref="B151"> часто
                # содержит сотни одинаковых <cfRule> — это типичный артефакт
                # многократного «копировать-вставить» в Excel. Раньше мы для
                # каждого cfRule добавляли строку в conditional_color_details и
                # пользователь видел 50 одинаковых строк подряд. Теперь
                # схлопываем по (sqref, тип) и показываем количество правил.
                cf_list = sheet_root.findall(f'{{{ns}}}conditionalFormatting')
                color_types = {'colorScale', 'dataBar', 'iconSet'}
                # ключ -> {sheet, sqref, rtype, count}
                cf_groups = result.setdefault('_cf_groups', {})
                for cf in cf_list:
                    result['has_conditional_formatting'] = True
                    sqref = cf.get('sqref', '')
                    for rule in cf.findall(f'{{{ns}}}cfRule'):
                        rtype = rule.get('type', '')
                        is_color = rtype in color_types or rule.get('dxfId') is not None
                        if not is_color:
                            continue
                        result['has_conditional_color'] = True
                        if rtype in color_types:
                            key = (sname, '', rtype)
                        else:
                            key = (sname, sqref, rtype or 'cellIs/expression')
                        g = cf_groups.get(key)
                        if g is None:
                            cf_groups[key] = {'count': 1}
                        else:
                            g['count'] += 1

            except Exception:
                pass

    # Превращаем сгруппированные правила условного форматирования в
    # человеко-читаемые строки. Сортируем: сначала по листу, затем по
    # убыванию количества правил, чтобы самые «жирные» проблемные диапазоны
    # были сверху.
    MAX_CF_DETAILS = 50
    cf_groups = result.pop('_cf_groups', {})
    grouped = []
    for (sname, sqref, rtype), info in cf_groups.items():
        count = info['count']
        if rtype in {'colorScale', 'dataBar', 'iconSet'}:
            head = f'{sname}: правило типа «{rtype}»'
        else:
            head = (
                f'{sname}: условное форматирование на диапазоне «{sqref}» '
                f'(тип: {rtype})'
            )
        if count > 1:
            head += f' — {count} одинаковых правил'
        grouped.append((sname, -count, head))
    grouped.sort()
    details = [g[2] for g in grouped[:MAX_CF_DETAILS]]
    if len(grouped) > MAX_CF_DETAILS:
        details.append(
            f'…и ещё {len(grouped) - MAX_CF_DETAILS} групп правил'
        )
    result['conditional_color_details'] = details

    return result


# ---------------------------------------------------------------------------
# Операции очистки
# ---------------------------------------------------------------------------

def process_file(file_bytes: bytes, options: dict) -> bytes:
    """
    Обрабатывает xlsx согласно выбранным опциям.
    options — словарь с bool-значениями:
        clear_all_formatting        — полностью удалить форматирование (стили)
        clear_fills_borders         — удалить только заливки и границы
        fix_used_range              — исправить используемый диапазон
        remove_sheet_protection     — снять защиту листов
        break_external_links        — разорвать внешние связи
        remove_comments             — удалить примечания (обычные и threaded)
        remove_conditional_formatting — удалить условное форматирование
        remove_hyperlinks           — удалить гиперссылки
        remove_formulas_keep_values — удалить формулы, оставив их рассчитанные значения
        remove_workbook_protection  — снять защиту структуры/окон книги (с паролем или без)
        remove_open_password        — снять пароль на открытие файла (требуется password)
        password                    — пароль на открытие (строка), используется только если файл зашифрован
    """
    # --- Снятие пароля на открытие (расшифровка) ---
    # Делаем это первым шагом: после расшифровки файл становится обычным xlsx (zip),
    # и к нему можно применять все остальные опции.
    if is_encrypted_file(file_bytes):
        if not options.get('remove_open_password'):
            raise ValueError(
                'Файл зашифрован паролем на открытие. '
                'Включите опцию «Снять пароль на открытие» и укажите пароль.'
            )
        password = options.get('password') or ''
        file_bytes = decrypt_file(file_bytes, password)

    buf = io.BytesIO(file_bytes)
    out_buf = io.BytesIO()

    rm_comments  = options.get('remove_comments')
    rm_cf        = options.get('remove_conditional_formatting')
    rm_links     = options.get('remove_hyperlinks')
    rm_formulas  = options.get('remove_formulas_keep_values')
    rm_wb_prot   = options.get('remove_workbook_protection')

    with zipfile.ZipFile(buf, 'r') as zin, \
         zipfile.ZipFile(out_buf, 'w', compression=zipfile.ZIP_DEFLATED) as zout:

        names = zin.namelist()

        for item in names:
            # --- Удаление файлов примечаний ---
            if rm_comments and _is_comment_file(item):
                continue

            # --- Оптимизация зависимостей: выкидываем тяжёлые/медленные части ---
            if options.get('optimize_dependencies') and _is_optimize_drop_part(item):
                continue

            data = zin.read(item)

            # --- Разрыв внешних связей ---
            if options.get('break_external_links'):
                if item.startswith('xl/externalLinks/'):
                    continue
                if item == 'xl/workbook.xml':
                    data = _remove_external_links_from_workbook(data)
                if item == 'xl/_rels/workbook.xml.rels':
                    data = _remove_external_link_rels(data)
                # Без чистки [Content_Types].xml в нём остаётся Override
                # на удалённый externalLink*.xml — Excel считает файл битым
                # и предлагает «восстановить».
                if item == '[Content_Types].xml':
                    data = _remove_external_link_overrides(data)

            # --- Оптимизация зависимостей: чистим ссылки на удалённые части ---
            if options.get('optimize_dependencies'):
                if item == 'xl/workbook.xml':
                    data = _strip_workbook_dependencies(data)
                elif item == 'xl/_rels/workbook.xml.rels':
                    data = _strip_workbook_rels_dependencies(data)
                elif item == '[Content_Types].xml':
                    data = _strip_content_types_dependencies(data)
                elif re.match(r'xl/worksheets/_rels/sheet\d+\.xml\.rels', item):
                    data = _strip_sheet_rels_dependencies(data)

            # --- Снятие защиты структуры/окон книги ---
            if rm_wb_prot and item == 'xl/workbook.xml':
                data = _remove_workbook_protection(data)

            # --- Удаление примечаний: чистим Content_Types и rels листов ---
            if rm_comments:
                if item == '[Content_Types].xml':
                    data = _remove_comment_overrides(data)
                if re.match(r'xl/worksheets/_rels/sheet\d+\.xml\.rels', item):
                    data = _remove_comment_rels(data)

            # --- Удаление гиперссылок: чистим rels листов от hyperlink-связей ---
            if rm_links and re.match(r'xl/worksheets/_rels/sheet\d+\.xml\.rels', item):
                data = _remove_hyperlink_rels(data)

            # --- Полная очистка форматирования ---
            if options.get('clear_all_formatting') and item == 'xl/styles.xml':
                data = _build_minimal_styles()

            # --- Очистка только заливок и границ ---
            elif options.get('clear_fills_borders') and not options.get('clear_all_formatting') \
                    and item == 'xl/styles.xml':
                data = _clear_fills_and_borders(data)

            # --- Удаление условного форматирования: dxfs из styles.xml ---
            if rm_cf and item == 'xl/styles.xml' \
                    and not options.get('clear_all_formatting') \
                    and not options.get('clear_fills_borders'):
                data = _remove_dxfs(data)

            # --- Обработка листов ---
            if re.match(r'xl/worksheets/sheet\d+\.xml', item):
                # Какие из выбранных опций реально требуют разобрать XML листа
                # в дерево ElementTree? Если ни одна — не парсим вовсе.
                # На «грязном» 2-МБ xlsx XML листа после распаковки часто
                # превращается в десятки мегабайт, и ET.fromstring + ET.tostring
                # на таком объёме легко съедает минуты на каждый лист — это и
                # была главная причина «бесконечной» обработки.
                needs_et = bool(
                    options.get('remove_sheet_protection')
                    or options.get('fix_used_range')
                    or options.get('clear_all_formatting')
                    or options.get('clear_fills_borders')
                    or rm_comments
                    or rm_links
                    or rm_formulas
                )

                if not needs_et:
                    # Быстрая ветка: пользователь хочет только снять УФ
                    # (или к листу вообще нечего применять).
                    if rm_cf:
                        # Однострочная отметка в stderr/journalctl, по которой
                        # сразу видно, что worker крутит именно ускоренный
                        # путь, а не «старый» парс через ElementTree. Если
                        # этой строки нет в логах при «бесконечной» обработке,
                        # значит gunicorn запущен на старом байт-коде —
                        # нужно перезапустить и снести cleaner/__pycache__.
                        import sys, time as _t
                        _t0 = _t.perf_counter()
                        old_len = len(data)
                        data = _strip_cf_from_sheet_bytes(data)
                        sys.stderr.write(
                            f'[xlsx] fast CF strip {item}: '
                            f'{old_len/1024:.1f}KB -> {len(data)/1024:.1f}KB '
                            f'in {(_t.perf_counter()-_t0)*1000:.1f}ms\n'
                        )
                        sys.stderr.flush()
                else:
                    modified = False
                    original_sheet_bytes = data
                    root = _parse_xml_bytes(data)
                    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

                    # Снять защиту листа
                    if options.get('remove_sheet_protection'):
                        prot = root.find(f'{{{ns}}}sheetProtection')
                        if prot is not None:
                            root.remove(prot)
                            modified = True

                    # Исправить используемый диапазон
                    if options.get('fix_used_range'):
                        root, changed = _fix_dimension(root, ns)
                        if changed:
                            modified = True

                    # Полная очистка
                    if options.get('clear_all_formatting'):
                        for cell in root.iter(f'{{{ns}}}c'):
                            if 's' in cell.attrib:
                                del cell.attrib['s']
                        for cf in root.findall(f'{{{ns}}}conditionalFormatting'):
                            root.remove(cf)
                        # Расширенные правила x14 тоже выкидываем — иначе
                        # после «полной очистки» в файле остаются ссылки на
                        # удалённые dxf и Excel ругается при открытии.
                        _strip_x14_conditional_formatting(root, ns)
                        modified = True

                    # Только заливки/границы — убираем УФ (включая x14)
                    if options.get('clear_fills_borders') and not options.get('clear_all_formatting'):
                        for cf in root.findall(f'{{{ns}}}conditionalFormatting'):
                            root.remove(cf)
                        _strip_x14_conditional_formatting(root, ns)
                        modified = True

                    # Удалить условное форматирование (отдельная опция)
                    if rm_cf:
                        if _strip_x14_conditional_formatting(root, ns):
                            modified = True
                        for cf in root.findall(f'{{{ns}}}conditionalFormatting'):
                            root.remove(cf)
                            modified = True

                    # Удалить примечания: убираем legacyDrawing-ссылку и теги примечаний
                    if rm_comments:
                        if _strip_legacy_drawing_and_comments(root, ns):
                            modified = True

                    # Удалить гиперссылки в листе
                    if rm_links:
                        hl = root.find(f'{{{ns}}}hyperlinks')
                        if hl is not None:
                            root.remove(hl)
                            modified = True

                    # Удалить формулы, оставив значения
                    if rm_formulas:
                        if _strip_formulas_keep_values(root, ns):
                            modified = True

                    if modified:
                        data = _serialize_xml_preserve_decls(root, original_sheet_bytes)

            zout.writestr(item, data)

    return out_buf.getvalue()


# ---------------------------------------------------------------------------
# Вспомогательные функции обработки XML
# ---------------------------------------------------------------------------

def _fix_dimension(root: ET.Element, ns: str):
    dim_el = root.find(f'{{{ns}}}dimension')
    if dim_el is None:
        return root, False

    max_row = 0
    max_col = 0

    for row_el in root.iter(f'{{{ns}}}row'):
        r = int(row_el.get('r', 0))
        for cell in row_el:
            v = cell.find(f'{{{ns}}}v')
            is_el = cell.find(f'{{{ns}}}is')
            has_value = (v is not None and v.text) or (is_el is not None)
            if has_value:
                max_row = max(max_row, r)
                cref = cell.get('r', '')
                m = re.match(r'^([A-Za-z]+)(\d+)$', cref)
                if m:
                    max_col = max(max_col, _col_letter_to_num(m.group(1)))

    if max_row == 0:
        new_ref = 'A1'
    else:
        new_ref = f'A1:{_num_to_col_letter(max_col)}{max_row}'

    old_ref = dim_el.get('ref', '')
    if old_ref == new_ref:
        return root, False

    dim_el.set('ref', new_ref)
    return root, True


def _num_to_col_letter(n: int) -> str:
    result = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        result = chr(ord('A') + r) + result
    return result


def _build_minimal_styles() -> bytes:
    xml = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1">
    <font>
      <sz val="11"/>
      <name val="Calibri"/>
    </font>
  </fonts>
  <fills count="2">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
  </fills>
  <borders count="1">
    <border>
      <left/><right/><top/><bottom/><diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
  </cellXfs>
</styleSheet>'''
    return xml.encode('UTF-8')


def _clear_fills_and_borders(styles_bytes: bytes) -> bytes:
    try:
        root = _parse_xml_bytes(styles_bytes)
        ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'

        fills_el = root.find(f'{{{ns}}}fills')
        if fills_el is not None:
            for child in list(fills_el):
                fills_el.remove(child)
            f1 = ET.SubElement(fills_el, f'{{{ns}}}fill')
            ET.SubElement(f1, f'{{{ns}}}patternFill').set('patternType', 'none')
            f2 = ET.SubElement(fills_el, f'{{{ns}}}fill')
            ET.SubElement(f2, f'{{{ns}}}patternFill').set('patternType', 'gray125')
            fills_el.set('count', '2')

        borders_el = root.find(f'{{{ns}}}borders')
        if borders_el is not None:
            for child in list(borders_el):
                borders_el.remove(child)
            border = ET.SubElement(borders_el, f'{{{ns}}}border')
            for side in ('left', 'right', 'top', 'bottom', 'diagonal'):
                ET.SubElement(border, f'{{{ns}}}' + side)
            borders_el.set('count', '1')

        cell_xfs = root.find(f'{{{ns}}}cellXfs')
        if cell_xfs is not None:
            for xf in cell_xfs.iter(f'{{{ns}}}xf'):
                xf.set('fillId', '0')
                xf.set('borderId', '0')
                xf.attrib.pop('applyFill', None)
                xf.attrib.pop('applyBorder', None)
                for child in list(xf):
                    if child.tag in (f'{{{ns}}}border', f'{{{ns}}}fill', f'{{{ns}}}alignment'):
                        xf.remove(child)

        style_xfs = root.find(f'{{{ns}}}cellStyleXfs')
        if style_xfs is not None:
            for xf in style_xfs.iter(f'{{{ns}}}xf'):
                xf.set('fillId', '0')
                xf.set('borderId', '0')
                xf.attrib.pop('applyFill', None)
                xf.attrib.pop('applyBorder', None)

        dxfs = root.find(f'{{{ns}}}dxfs')
        if dxfs is not None:
            root.remove(dxfs)

        return _serialize_xml(root)
    except Exception:
        return styles_bytes


def _remove_external_links_from_workbook(wb_bytes: bytes) -> bytes:
    try:
        root = _parse_xml_bytes(wb_bytes)
        ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        ext_refs = root.find(f'{{{ns}}}externalReferences')
        if ext_refs is not None:
            root.remove(ext_refs)
        defined = root.find(f'{{{ns}}}definedNames')
        if defined is not None:
            for dn in list(defined):
                text = dn.text or ''
                if '[' in text:
                    defined.remove(dn)
        # Сохраняем все xmlns:* и mc:Ignorable из оригинального корня —
        # иначе ET выкинет «неиспользуемые» декларации (например, x15),
        # на которые ссылается `mc:Ignorable`, и Excel сочтёт файл битым.
        return _serialize_xml_preserve_decls(root, wb_bytes)
    except Exception:
        return wb_bytes


def _remove_external_link_rels(rels_bytes: bytes) -> bytes:
    try:
        ET.register_namespace('', 'http://schemas.openxmlformats.org/package/2006/relationships')
        root = _parse_xml_bytes(rels_bytes)
        ext_type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink'
        for rel in list(root):
            if rel.get('Type') == ext_type:
                root.remove(rel)
        return _serialize_xml(root)
    except Exception:
        return rels_bytes


def _remove_external_link_overrides(content_types_bytes: bytes) -> bytes:
    """Убирает из [Content_Types].xml записи, относящиеся к внешним связям.

    Если этого не сделать, после удаления самих файлов
    `xl/externalLinks/externalLink*.xml` в Content_Types остаётся
    Override на несуществующую часть пакета — Excel при открытии
    показывает «найдено нечитаемое содержимое» и просит починить файл.
    """
    try:
        ns = 'http://schemas.openxmlformats.org/package/2006/content-types'
        ET.register_namespace('', ns)
        root = _parse_xml_bytes(content_types_bytes)

        bad_content_types = {
            'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml',
        }

        for el in list(root):
            tag = el.tag.split('}', 1)[-1]
            if tag != 'Override':
                continue
            pn = el.get('PartName', '')
            ct = el.get('ContentType', '')
            if pn.startswith('/xl/externalLinks/') or ct in bad_content_types:
                root.remove(el)
        return _serialize_xml(root)
    except Exception:
        return content_types_bytes


# ---------------------------------------------------------------------------
# Новые операции: примечания, условное форматирование, гиперссылки, формулы
# ---------------------------------------------------------------------------

def _is_comment_file(item: str) -> bool:
    """
    Файлы, относящиеся к примечаниям:
      xl/comments<N>.xml         — обычные примечания
      xl/threadedComments/...    — современные комментарии (Office 365)
      xl/persons/...             — авторы threaded-комментариев
      xl/drawings/vmlDrawing*.xml — VML-формы для отображения примечаний
    """
    if re.match(r'xl/comments\d+\.xml', item):
        return True
    if item.startswith('xl/threadedComments/'):
        return True
    if item.startswith('xl/persons/'):
        return True
    if re.match(r'xl/drawings/vmlDrawing\d+\.vml$', item) \
            or re.match(r'xl/drawings/vmlDrawing\d+\.xml$', item):
        return True
    return False


def _remove_comment_overrides(content_types_bytes: bytes) -> bytes:
    """Убирает из [Content_Types].xml записи, относящиеся к примечаниям/VML."""
    try:
        ns = 'http://schemas.openxmlformats.org/package/2006/content-types'
        ET.register_namespace('', ns)
        root = _parse_xml_bytes(content_types_bytes)

        bad_starts = (
            '/xl/comments',
            '/xl/threadedComments/',
            '/xl/persons/',
            '/xl/drawings/vmlDrawing',
        )
        bad_content_types = {
            'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
            'application/vnd.ms-excel.threadedcomments+xml',
            'application/vnd.ms-excel.person+xml',
            'application/vnd.openxmlformats-officedocument.vmlDrawing',
        }

        for el in list(root):
            tag = el.tag.split('}', 1)[-1]
            if tag == 'Override':
                pn = el.get('PartName', '')
                ct = el.get('ContentType', '')
                if any(pn.startswith(b) for b in bad_starts) or ct in bad_content_types:
                    root.remove(el)
            elif tag == 'Default':
                ext = (el.get('Extension') or '').lower()
                ct = el.get('ContentType', '')
                if ext == 'vml' or ct == 'application/vnd.openxmlformats-officedocument.vmlDrawing':
                    root.remove(el)
        return _serialize_xml(root)
    except Exception:
        return content_types_bytes


def _remove_comment_rels(rels_bytes: bytes) -> bytes:
    """Убирает из sheetN.xml.rels связи, ведущие к примечаниям и VML-формам."""
    try:
        ns = 'http://schemas.openxmlformats.org/package/2006/relationships'
        ET.register_namespace('', ns)
        root = _parse_xml_bytes(rels_bytes)

        bad_types = {
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
            'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment',
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing',
        }
        for rel in list(root):
            t = rel.get('Type', '')
            target = rel.get('Target', '')
            if t in bad_types:
                root.remove(rel)
                continue
            # Подстраховка по Target
            tl = target.lower()
            if 'comments' in tl or 'vmldrawing' in tl or 'persons' in tl:
                root.remove(rel)
        return _serialize_xml(root)
    except Exception:
        return rels_bytes


def _remove_hyperlink_rels(rels_bytes: bytes) -> bytes:
    """Убирает из sheetN.xml.rels связи типа hyperlink."""
    try:
        ns = 'http://schemas.openxmlformats.org/package/2006/relationships'
        ET.register_namespace('', ns)
        root = _parse_xml_bytes(rels_bytes)
        hl_type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
        for rel in list(root):
            if rel.get('Type') == hl_type:
                root.remove(rel)
        return _serialize_xml(root)
    except Exception:
        return rels_bytes


def _strip_legacy_drawing_and_comments(root: ET.Element, ns: str) -> bool:
    """
    Из листа удаляет ссылки, относящиеся к примечаниям:
      <legacyDrawing r:id=".."/> — VML-форма для всплывающих примечаний.
    Возвращает True, если что-то удалили.
    """
    changed = False
    for tag in ('legacyDrawing',):
        el = root.find(f'{{{ns}}}{tag}')
        if el is not None:
            root.remove(el)
            changed = True
    return changed


def _strip_x14_conditional_formatting(root: ET.Element, ns: str) -> bool:
    """
    Удаляет расширенные правила условного форматирования (x14) из <extLst>.
    """
    changed = False
    ext_lst = root.find(f'{{{ns}}}extLst')
    if ext_lst is None:
        return False
    x14_ns = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
    for ext in list(ext_lst):
        # Внутри <ext> ищем x14:conditionalFormattings
        cfs = ext.find(f'{{{x14_ns}}}conditionalFormattings')
        if cfs is not None:
            ext.remove(cfs)
            changed = True
        # Если <ext> опустел — удаляем сам <ext>
        if len(list(ext)) == 0:
            ext_lst.remove(ext)
            changed = True
    if len(list(ext_lst)) == 0:
        root.remove(ext_lst)
        changed = True
    return changed


# ---------------------------------------------------------------------------
# Быстрое побайтовое удаление условного форматирования
# ---------------------------------------------------------------------------
_CF_BLOCK_RE = re.compile(
    rb'<(?:[A-Za-z_][\w.-]*:)?conditionalFormatting'
    rb'(?:\s[^>]*)?(?:/>|>.*?</(?:[A-Za-z_][\w.-]*:)?conditionalFormatting\s*>)',
    re.DOTALL,
)
_CFS_BLOCK_RE = re.compile(
    rb'<(?:[A-Za-z_][\w.-]*:)?conditionalFormattings'
    rb'(?:\s[^>]*)?(?:/>|>.*?</(?:[A-Za-z_][\w.-]*:)?conditionalFormattings\s*>)',
    re.DOTALL,
)
_EMPTY_EXT_RE = re.compile(
    rb'<(?:[A-Za-z_][\w.-]*:)?ext(?:\s[^>]*)?>\s*</(?:[A-Za-z_][\w.-]*:)?ext\s*>',
    re.DOTALL,
)
_EMPTY_EXTLST_RE = re.compile(
    rb'<(?:[A-Za-z_][\w.-]*:)?extLst(?:\s[^>]*)?>\s*</(?:[A-Za-z_][\w.-]*:)?extLst\s*>',
    re.DOTALL,
)
_DXFS_BLOCK_RE = re.compile(
    rb'<(?:[A-Za-z_][\w.-]*:)?dxfs'
    rb'(?:\s[^>]*)?(?:/>|>.*?</(?:[A-Za-z_][\w.-]*:)?dxfs\s*>)',
    re.DOTALL,
)


def _strip_cf_from_sheet_bytes(data: bytes) -> bytes:
    """
    Быстро удаляет всё условное форматирование из байтов XML листа без
    полного парсинга в ElementTree.
    """
    new_data = _CFS_BLOCK_RE.sub(b'', data)
    new_data = _CF_BLOCK_RE.sub(b'', new_data)
    if new_data == data:
        return data
    prev = None
    while prev != new_data:
        prev = new_data
        new_data = _EMPTY_EXT_RE.sub(b'', new_data)
    prev = None
    while prev != new_data:
        prev = new_data
        new_data = _EMPTY_EXTLST_RE.sub(b'', new_data)
    return new_data


def _remove_dxfs_bytes(styles_bytes: bytes) -> bytes:
    """Быстрое побайтовое удаление блока <dxfs>...</dxfs> из styles.xml."""
    return _DXFS_BLOCK_RE.sub(b'', styles_bytes, count=1)


def _strip_formulas_keep_values(root: ET.Element, ns: str) -> bool:
    """
    Для каждой ячейки удаляет элемент <f> (формула), оставляя <v> (рассчитанное значение).
    Если у ячейки тип 'str' (результат-строка формулы) — оставляем как есть, значение уже в <v>.
    Возвращает True, если хотя бы одна формула удалена.
    """
    changed = False
    for cell in root.iter(f'{{{ns}}}c'):
        f_el = cell.find(f'{{{ns}}}f')
        if f_el is not None:
            cell.remove(f_el)
            changed = True
    return changed


def _remove_workbook_protection(wb_bytes: bytes) -> bytes:
    """
    Снимает защиту структуры/окон книги:
      - удаляет элемент <workbookProtection .../>, в котором лежит хеш пароля
        (workbookPassword / workbookPasswordCharacterSet) и флаги lockStructure/lockWindows.
    Это работает только для классической защиты «Защитить книгу» (структура/окна).
    Шифрование файла паролем на открытие (encrypted xlsx) этим способом не снимается —
    такой файл вообще не открывается как zip и требует знания пароля.
    """
    try:
        root = _parse_xml_bytes(wb_bytes)
        ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        prot = root.find(f'{{{ns}}}workbookProtection')
        if prot is not None:
            root.remove(prot)
            return _serialize_xml_preserve_decls(root, wb_bytes)
        return wb_bytes
    except Exception:
        return wb_bytes


def _remove_dxfs(styles_bytes: bytes) -> bytes:
    """Удаляет блок <dxfs> из styles.xml — стили, используемые условным форматированием.

    Побайтовая регулярка вместо ElementTree: при тысячах правил УФ блок
    <dxfs> разрастается до сотен килобайт, и связка parse + tostring
    становится одним из узких мест очистки.
    """
    return _remove_dxfs_bytes(styles_bytes)


# ---------------------------------------------------------------------------
# Оптимизация зависимостей (ускорение открытия файла)
# ---------------------------------------------------------------------------
# Самые частые причины медленного открытия xlsx/xlsm/xlsb:
#   - внешние связи на другие книги (Excel идёт за ними при открытии)
#   - подключения к внешним данным с обновлением при открытии
#   - тяжёлые кэши сводных таблиц (xl/pivotCache/...)
#   - QueryTables (xl/queryTables/)
#   - встроенные OLE-объекты (xl/embeddings/)
#   - крупные изображения (xl/media/)
#   - волатильные функции (INDIRECT/OFFSET и т.п.) — раздувают пересчёт
# Опция «Оптимизировать зависимости» удаляет первые пять.
# Изображения и волатильные функции — только в отчёте, чтобы не ломать данные.

# Префиксы частей пакета, которые удаляются при оптимизации.
_OPTIMIZE_DROP_PREFIXES = (
    'xl/connections.xml',
    'xl/queryTables/',
    'xl/pivotCache/',
    'xl/pivotTables/',
    'xl/embeddings/',
)


def _is_optimize_drop_part(name: str) -> bool:
    if name == 'xl/connections.xml':
        return True
    return name.startswith(_OPTIMIZE_DROP_PREFIXES[1:])


def _strip_workbook_dependencies(data: bytes) -> bytes:
    """Удаляет из workbook.xml блоки, ссылающиеся на удалённые части."""
    try:
        root = _parse_xml_bytes(data)
        ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        for tag in ('pivotCaches', 'connections'):
            for el in root.findall(ns + tag):
                root.remove(el)
        return _serialize_xml(root)
    except Exception:
        return data


def _strip_workbook_rels_dependencies(data: bytes) -> bytes:
    """Удаляет из workbook.xml.rels связи на pivotCache/connections/queryTables."""
    try:
        root = _parse_xml_bytes(data)
        bad_marks = (
            'pivotCacheDefinition',
            'connections',
            'queryTable',
        )
        for rel in list(root):
            t = (rel.get('Type', '') + ' ' + rel.get('Target', '')).lower()
            if any(m.lower() in t for m in bad_marks):
                root.remove(rel)
        return _serialize_xml(root)
    except Exception:
        return data


def _strip_sheet_rels_dependencies(data: bytes) -> bytes:
    """Удаляет из rels листа ссылки на embeddings/queryTables/pivotTables."""
    try:
        root = _parse_xml_bytes(data)
        for rel in list(root):
            target = (rel.get('Target', '') or '').lower()
            type_  = (rel.get('Type', '') or '').lower()
            if ('embeddings/' in target
                    or 'querytables/' in target
                    or 'pivottables/' in target
                    or 'oleobject' in type_
                    or 'pivottable' in type_
                    or 'querytable' in type_):
                root.remove(rel)
        return _serialize_xml(root)
    except Exception:
        return data


def _strip_content_types_dependencies(data: bytes) -> bytes:
    """Удаляет Override-ы для удалённых частей из [Content_Types].xml."""
    try:
        root = _parse_xml_bytes(data)
        bad_substrings = (
            '/xl/connections.xml',
            '/xl/queryTables/',
            '/xl/pivotCache/',
            '/xl/pivotTables/',
            '/xl/embeddings/',
        )
        ns = '{http://schemas.openxmlformats.org/package/2006/content-types}'
        for ov in list(root.findall(ns + 'Override')):
            pn = ov.get('PartName', '')
            if any(s in pn for s in bad_substrings):
                root.remove(ov)
        return _serialize_xml(root)
    except Exception:
        return data


# ---------------------------------------------------------------------------
# Аудит зависимостей: почему файл медленно открывается
# ---------------------------------------------------------------------------

# Волатильные функции — пересчитываются при любом изменении в книге
# и блокируют многопоточный пересчёт.
_VOLATILE_FUNCS = (
    'INDIRECT', 'OFFSET', 'NOW', 'TODAY',
    'RAND', 'RANDBETWEEN', 'CELL', 'INFO',
)

_BIG_MEDIA_BYTES = 500 * 1024     # >500 КБ считаем «крупным изображением»


def _human_kb(n: int) -> int:
    return int(round(n / 1024))


def inspect_dependencies(file_bytes: bytes, filename: str = '') -> dict:
    """
    Анализирует, что замедляет открытие файла.
    Поддерживает .xlsx / .xlsm / .xlsb (zip-формат).
    """
    if file_bytes[:8] == _CFB_MAGIC:
        return {
            'is_encrypted': True,
            'recommendations': [
                'Файл зашифрован паролем на открытие — снимите пароль '
                'и повторите анализ.',
            ],
        }

    if file_bytes[:4] != b'PK\x03\x04':
        raise ValueError(
            'Поддерживаются только .xlsx / .xlsm / .xlsb '
            '(старый .xls без zip-структуры не анализируется).'
        )

    report = {
        'is_encrypted': False,
        'filename': filename,
        'file_size': len(file_bytes),
        'file_size_kb': _human_kb(len(file_bytes)),
        'uncompressed_size_kb': 0,
        'parts_total': 0,
        'is_macro_enabled': False,
        'is_binary_xlsb': False,
        'external_links': [],
        'connections': [],
        'pivot_cache_parts': 0,
        'pivot_cache_size_kb': 0,
        'query_tables': 0,
        'embedded_objects': 0,
        'embedded_objects_size_kb': 0,
        'media_files': 0,
        'media_size_kb': 0,
        'large_media': [],
        'defined_names_external': [],
        'volatile_functions': {},
        'shared_strings_size_kb': 0,
        'styles_size_kb': 0,
        'biggest_parts': [],
        'recommendations': [],
    }

    with zipfile.ZipFile(io.BytesIO(file_bytes), 'r') as zf:
        infos = zf.infolist()
        report['parts_total'] = len(infos)
        report['uncompressed_size_kb'] = _human_kb(sum(i.file_size for i in infos))

        names = [i.filename for i in infos]
        size_by_name = {i.filename: i.file_size for i in infos}

        report['is_macro_enabled'] = any(
            n.lower().endswith('vbaproject.bin') for n in names
        )
        report['is_binary_xlsb'] = 'xl/workbook.bin' in names

        # Самые крупные части (топ-8) — для общего понимания
        biggest = sorted(infos, key=lambda i: i.file_size, reverse=True)[:8]
        report['biggest_parts'] = [
            {'name': i.filename, 'size_kb': _human_kb(i.file_size)}
            for i in biggest
        ]

        # --- Внешние связи на другие книги ---
        ext_files = sorted(n for n in names
                           if n.startswith('xl/externalLinks/externalLink')
                           and (n.endswith('.xml') or n.endswith('.bin')))
        for ef in ext_files:
            base = ef.rsplit('/', 1)[1]
            rel_name = 'xl/externalLinks/_rels/' + base + '.rels'
            target, target_mode = '', ''
            if rel_name in names:
                try:
                    rels_root = _parse_xml_bytes(zf.read(rel_name))
                    for rel in rels_root:
                        t = rel.get('Target', '')
                        if t:
                            target = t
                            target_mode = rel.get('TargetMode', '')
                            break
                except Exception:
                    pass
            looks_remote = bool(target) and (
                target.startswith(('http://', 'https://', 'ftp://',
                                   'file://', '\\\\'))
                or target_mode == 'External'
            )
            report['external_links'].append({
                'part': ef,
                'target': target,
                'target_mode': target_mode,
                'looks_remote': looks_remote,
            })

        # --- Подключения к данным ---
        if 'xl/connections.xml' in names:
            try:
                root = _parse_xml_bytes(zf.read('xl/connections.xml'))
                ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
                for conn in root.iter(ns + 'connection'):
                    cs_preview = ''
                    db = conn.find(ns + 'dbPr')
                    if db is not None:
                        cs_preview = (db.get('connection', '') or '')[:140]
                    report['connections'].append({
                        'name':            conn.get('name', ''),
                        'type':            conn.get('type', ''),
                        'refresh_on_open': conn.get('refreshOnLoad', '0') == '1',
                        'background':      conn.get('background', '0') == '1',
                        'connection_preview': cs_preview,
                    })
            except Exception:
                pass

        # --- Кэши сводных таблиц ---
        pivot_files = [n for n in names if n.startswith('xl/pivotCache/')]
        report['pivot_cache_parts']   = len(pivot_files)
        report['pivot_cache_size_kb'] = _human_kb(
            sum(size_by_name.get(n, 0) for n in pivot_files)
        )

        # --- QueryTables ---
        report['query_tables'] = sum(
            1 for n in names
            if n.startswith('xl/queryTables/') and (n.endswith('.xml') or n.endswith('.bin'))
        )

        # --- Встроенные OLE-объекты ---
        emb = [n for n in names if n.startswith('xl/embeddings/')]
        report['embedded_objects'] = len(emb)
        report['embedded_objects_size_kb'] = _human_kb(
            sum(size_by_name.get(n, 0) for n in emb)
        )

        # --- Изображения ---
        media = [n for n in names if n.startswith('xl/media/')]
        report['media_files']   = len(media)
        report['media_size_kb'] = _human_kb(sum(size_by_name.get(n, 0) for n in media))
        report['large_media'] = sorted(
            [
                {'name': n, 'size_kb': _human_kb(size_by_name[n])}
                for n in media if size_by_name.get(n, 0) > _BIG_MEDIA_BYTES
            ],
            key=lambda x: -x['size_kb'],
        )[:10]

        # --- Размеры словаря строк и стилей ---
        if 'xl/sharedStrings.xml' in names:
            report['shared_strings_size_kb'] = _human_kb(size_by_name['xl/sharedStrings.xml'])
        if 'xl/styles.xml' in names:
            report['styles_size_kb'] = _human_kb(size_by_name['xl/styles.xml'])

        # --- Именованные диапазоны со ссылками на внешние книги ---
        if 'xl/workbook.xml' in names:
            try:
                root = _parse_xml_bytes(zf.read('xl/workbook.xml'))
                ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
                for dn in root.iter(ns + 'definedName'):
                    refers = (dn.text or '').strip()
                    if '[' in refers and ']' in refers:
                        report['defined_names_external'].append({
                            'name':       dn.get('name', ''),
                            'refers_to':  refers[:200],
                        })
            except Exception:
                pass

        # --- Волатильные функции (только для XML-листов) ---
        sheet_xml_files = [n for n in names if re.match(r'xl/worksheets/sheet\d+\.xml', n)]
        if sheet_xml_files:
            counts = {v: 0 for v in _VOLATILE_FUNCS}
            for sf in sheet_xml_files:
                try:
                    txt = zf.read(sf).decode('utf-8', errors='ignore')
                except Exception:
                    continue
                for v in _VOLATILE_FUNCS:
                    counts[v] += len(re.findall(rf'\b{v}\s*\(', txt))
            report['volatile_functions'] = {k: v for k, v in counts.items() if v > 0}

    # --- Рекомендации ---
    rec = report['recommendations']

    if report['external_links']:
        n_remote = sum(1 for e in report['external_links'] if e['looks_remote'])
        msg = (
            f'Внешних связей на другие книги: {len(report["external_links"])}'
        )
        if n_remote:
            msg += f' (из них «дальних» — сеть/диск: {n_remote})'
        msg += ('. Это самая частая причина долгого открытия — '
                'Excel пытается открыть каждую связанную книгу. '
                'Включите «Разорвать внешние связи».')
        rec.append(msg)

    if any(c['refresh_on_open'] for c in report['connections']):
        rec.append(
            'Есть подключения к данным с авто-обновлением при открытии — '
            'Excel ждёт ответа от источника, прежде чем показать книгу. '
            'Включите «Оптимизировать зависимости» — подключения будут удалены.'
        )
    elif report['connections']:
        rec.append(
            f'Подключений к данным: {len(report["connections"])}. '
            'Даже без авто-обновления Excel проверяет их при открытии. '
            'Если они не нужны — оптимизация уберёт.'
        )

    if report['pivot_cache_size_kb'] > 5 * 1024:
        rec.append(
            f'Кэш сводных таблиц занимает {report["pivot_cache_size_kb"]} КБ. '
            f'Если своды не нужны — оптимизация удалит кэши и сами своды.'
        )

    if report['embedded_objects_size_kb'] > 1024:
        rec.append(
            f'Встроенные OLE-объекты занимают '
            f'{report["embedded_objects_size_kb"]} КБ — '
            f'каждый объект это отдельный COM-вызов при открытии.'
        )

    if report['large_media']:
        rec.append(
            f'Найдено крупных изображений: {len(report["large_media"])} '
            f'(>500 КБ каждое). Проверьте, нужно ли хранить их в исходном размере.'
        )

    if report['defined_names_external']:
        rec.append(
            f'Именованных диапазонов со ссылками на внешние книги: '
            f'{len(report["defined_names_external"])}. '
            f'Разрыв внешних связей очистит их.'
        )

    if report['volatile_functions'].get('INDIRECT', 0) > 50:
        rec.append(
            f'Функция INDIRECT встречается {report["volatile_functions"]["INDIRECT"]} раз. '
            f'INDIRECT волатильна и блокирует многопоточный пересчёт. '
            f'По возможности замените на прямые ссылки или CHOOSE/INDEX.'
        )
    if report['volatile_functions'].get('OFFSET', 0) > 50:
        rec.append(
            f'Функция OFFSET встречается {report["volatile_functions"]["OFFSET"]} раз — '
            f'тоже волатильна. Замените на INDEX там, где возможно.'
        )

    if report['shared_strings_size_kb'] > 5 * 1024:
        rec.append(
            f'Словарь строк sharedStrings.xml — {report["shared_strings_size_kb"]} КБ. '
            f'Возможно, в файле много текстовых дубликатов или мусорных строк.'
        )

    if report['is_binary_xlsb']:
        rec.append(
            'Файл в формате .xlsb (бинарный) — анализ формул и волатильных функций '
            'недоступен, отчёт построен только по структуре пакета.'
        )

    if not rec:
        rec.append(
            'Очевидных причин медленного открытия не найдено. '
            'Если файл всё равно открывается долго — причина может быть '
            'в большом числе ячеек, сложном пересчёте или в железе клиента.'
        )

    return report
