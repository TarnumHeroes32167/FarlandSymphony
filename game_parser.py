import os
import sys
import struct
import json
import re
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# ============================================================
# 常量 - object.dat 解析
# ============================================================
OBJ_BLOCK_SIZE = 276
OBJ_NAME_SIZE = 48
OBJ_NAME_A_SIZE = 32
OBJ_NAME_B_SIZE = 16
OBJ_FIELD_COUNT = 114

# 角色名列表（按 object.dat 块序号索引），由 main() 解析 object.dat 后填充
CHAR_NAMES = []

# object.dat 已知字段说明 (offset索引 -> 字段名)，用于写入第2行表头
OBJ_FIELD_NOTES = {
    0x00: "属性",
    0x01: "等级",
    0x02: "当前HP",
    0x03: "最大HP",
    0x08: "STR",
    0x09: "CON",
    0x0A: "DEX",
    0x0B: "INT",
    0x0C: "LUK",
    0x0D: "SPD",
    0x0E: "红",
    0x0F: "蓝",
    0x10: "绿",
    0x11: "黄",
    0x12: "MOV",
    0x1D: "HP升级\n下限值",
    0x1E: "升级HP上限值*1.5",
    0x1F: "STR升级\n下限值",
    0x20: "STR升级\n上限值",
    0x21: "CON升级\n下限值",
    0x22: "CON升级\n上限值",
    0x23: "DEX升级\n下限值",
    0x24: "DEX升级\n上限值",
    0x25: "INT升级\n下限值",
    0x26: "INT升级\n上限值",
    0x27: "LUK升级\n下限值",
    0x28: "LUK升级\n上限值",
    0x32: "武器",
    0x33: "防具",
    0x34: "饰品1",
    0x35: "饰品2",
}

# object.dat 第2行合并单元格组 (起始offset, 结束offset, 文字)
OBJ_FIELD_MERGES = [
    (0x13, 0x1A, "中毒、麻痺、沉默、燒傷、混亂、睡眠、凍結、石化，\n全8种异常状态抗性？"),
]
FF_FILL_COUNT = 30
ILLEGAL_CHAR_RE = re.compile(r'[\x00-\x08\x0B-\x0C\x0E-\x1F]')

# ============================================================
# 常量 - item.dat 解析
# ============================================================
ITEM_BLOCK_SIZE = 0x1A0  # 416 字节/道具
ITEM_NAME_SIZE = 0x20    # 道具名 32 字节
ITEM_DESC_OFFSET = 0xA0  # 描述文字偏移
ITEM_DESC_SIZE = 0x100   # 描述文字长度（约256字节）
ITEM_FIELD_OFFSET = 0x20  # 数值区起始
ITEM_FIELD_END = 0xA0     # 数值区结束（不含）
ITEM_FIELD_COUNT = (ITEM_FIELD_END - ITEM_FIELD_OFFSET) // 2  # 按WORD计数

# item.dat 已知字段说明 (offset索引 -> 字段名)，用于写入第2行表头
ITEM_FIELD_NOTES = {
    0x00: "购买价",
    0x02: "出售价",
    0x04: "小类",
    0x06: "大类",
    0x07: "攻击力/HP",
    0x08: "防御力",
    0x09: "属性",
    0x12: "STR",
    0x13: "CON",
    0x14: "DEX",
    0x15: "INT",
    0x16: "LUK",
    0x17: "SPD",
    0x18: "红",
    0x19: "蓝",
    0x1A: "绿",
    0x1B: "黄",
    0x1C: "MOV",
    0x2C: "所属",
}

# item.dat 描述列的第2行说明
ITEM_DESC2_NOTE = "效果硬编码"

# item.dat 第2行合并单元格组 (起始offset, 结束offset, 文字)
ITEM_FIELD_MERGES = []

# ============================================================
# 常量 - magic.dat 解析
# ============================================================
MAGIC_BLOCK_SIZE = 0x12C  # 300 字节/魔法
MAGIC_NAME_SIZE = 0x10    # 魔法名 16 字节
MAGIC_FIELD_START = 0x10  # 数值区起始偏移
MAGIC_FIELD_COUNT = 11    # 数值区共 11 个 WORD (0x10~0x25)
MAGIC_FF_OFFSET = 0x26    # FFFF 分隔符 (3个 WORD)
MAGIC_DESC_OFFSET = 0x2C  # 描述文字起始偏移（含FF分隔符后第一个字节）
MAGIC_DESC_SIZE = 0x34    # 描述文字长度（0x2C~0x5F，共52字节）
# 0x60~0x12B 为全0保留区

# magic.dat 已知字段说明 (field_index -> 字段名)，用于写入第2行表头
MAGIC_FIELD_NOTES = {
    0x00: "属性",
    0x02: "消耗",
    0x05: "目标类别",
    0x06: "攻击区域",
    0x07: "施法距离",
    0x08: "施法范围",
    0x09: "吟唱时长",
    0x0A: "效果",
}

# magic.dat 第2行合并单元格组 (起始field_idx, 结束field_idx, 文字)
MAGIC_FIELD_MERGES = []

# ============================================================
# 常量 - acq_mgc.dat 解析
# ============================================================
ACQ_MGC_REC_SIZE = 10  # 每条记录 10 字节（5个WORD）+ FFFF 结束符
# 结构: [角色ID WORD] [魔法ID WORD] [0000] [习得等级 WORD] [0000] FFFF
# 也有短记录的情况（只有2-3个WORD），暂时按完整记录处理

# ============================================================
# 常量 - acq_tech.dat 解析
# ============================================================
ACQ_TECH_REC_SIZE = 8   # 每条记录 8 字节（4个WORD）+ FFFF FFFF 结束符
# 结构: [角色ID WORD] [特技ID WORD] [习得等级 WORD] [0000] FFFF FFFF

# ============================================================
# 常量 - tech.dat 解析
# ============================================================
TECH_BLOCK_SIZE = 0x104  # 260 字节/技能
TECH_DESC_SIZE = 0x40    # 描述文字最大长度（约64字节，实际不到）
# tech.dat 每块只有描述文字，没有数值区，也没有技能名
# 技能名可能在其他文件或EXE中定义

# ============================================================
# 工具函数
# ============================================================
def sanitize_text(s):
    s = s.replace('\ufffd', '')
    return ILLEGAL_CHAR_RE.sub('', s)


# 文件级探测出的 DAT 文本编码：'cp950'(中文big5) / 'cp932'(日文shift_jis) / None(逐字段兜底)。
# 同一个 DAT 文件编码统一，应文件级一次判断，避免逐字段在半角片假名等边界上摇摆误判。
_DAT_ENCODING = None


def _text_quality(s):
    """解码结果质量分：越高越像正确的 CJK/日文文本，越低越像乱码。
    关键点：平假名+全角片假名(0x3040-0x30FF)只可能由正确的 sjis 解码产生，是强信号；
    半角片假名(0xFF61-0xFF9F)是日文合法字符，不作负分——否则会把用半角片假名书写的
    日文名(如 ジャック・オー・ランタン)误判为乱码，反而让 big5 误读的汉字胜出。"""
    if not s:
        return -1
    kana = sum(1 for c in s if 0x3040 <= ord(c) <= 0x30FF)  # 平假名+全角片假名 = sjis 强信号
    half = sum(1 for c in s if 0xFF61 <= ord(c) <= 0xFF9F)   # 半角片假名（日文合法）
    cjk = sum(1 for c in s if 0x4E00 <= ord(c) <= 0x9FFF)    # CJK 汉字
    full = sum(1 for c in s if 0xFF01 <= ord(c) <= 0xFF5E)   # 全角符号
    repl = s.count('\ufffd')                                 # 替换字符 = 解码失败
    return kana * 4 + cjk * 2 + full + half - repl * 8


def detect_file_encoding(samples):
    """对一个 DAT 文件的多条文本字节样本汇总打分，返回该文件的统一编码('cp950'/'cp932')。
    同一文件所有文本字段编码一致，文件级判断远比对每个字段单独判断更稳健。"""
    best_enc, best_tot = 'cp950', -10 ** 18
    for enc in ('cp950', 'cp932'):
        tot = 0
        for raw in samples:
            if not raw:
                continue
            raw = raw.split(b'\x00')[0]
            if not raw:
                continue
            try:
                tot += _text_quality(raw.decode(enc, errors='ignore'))
            except Exception:
                continue
        if tot > best_tot:
            best_enc, best_tot = enc, tot
    return best_enc


def decode_text_auto(raw_bytes, preferred=None):
    """解码 DAT 文本：优先用文件级探测出的编码(preferred 或全局 _DAT_ENCODING)，
    无文件上下文时退化为逐字段在 cp950/cp932 间选质量高者。"""
    global _DAT_ENCODING
    enc = preferred or _DAT_ENCODING
    if enc:
        try:
            return sanitize_text(raw_bytes.decode(enc, errors='ignore'))
        except Exception:
            pass
    if not raw_bytes:
        return ''
    best_score = -999
    best = ''
    for enc in ('cp950', 'cp932'):
        try:
            s = raw_bytes.decode(enc, errors='ignore')
        except Exception:
            continue
        sc = _text_quality(s)
        if sc > best_score:
            best_score = sc
            best = s
    if best_score < 0:
        best = raw_bytes.decode('latin-1', errors='ignore')
    return sanitize_text(best)


def decode_name(raw_bytes, encoding=None):
    # 以第一个 0x00 作为名字结束标记
    null_pos = raw_bytes.find(b'\x00')
    if null_pos >= 0:
        raw = raw_bytes[:null_pos]
    else:
        raw = raw_bytes
    if not raw:
        return ""
    if encoding is not None:
        try:
            return sanitize_text(raw.decode(encoding, errors='ignore'))
        except Exception:
            return sanitize_text(raw.decode('latin-1', errors='ignore'))
    return decode_text_auto(raw)


def to_hex(val, width=4):
    return f"{val:0{width}X}"


def to_dec(val):
    return str(val)


# ============================================================
# DAT 解析
# ============================================================
class CharacterBlock:
    def __init__(self, index, raw_block):
        self.index = index
        self.raw = raw_block
        self.name_a = decode_name(raw_block[0:OBJ_NAME_A_SIZE])
        self.name_b = decode_name(raw_block[OBJ_NAME_A_SIZE:OBJ_NAME_SIZE])
        self.fields = []
        for i in range(OBJ_FIELD_COUNT):
            val = struct.unpack_from('<H', raw_block, OBJ_NAME_SIZE + i * 2)[0]
            self.fields.append(val)


def parse_dat_file(filepath):
    global _DAT_ENCODING
    with open(filepath, 'rb') as f:
        data = f.read()
    total = len(data)
    n_blocks = total // OBJ_BLOCK_SIZE
    remainder = total % OBJ_BLOCK_SIZE
    blocks = []
    samples = [data[i * OBJ_BLOCK_SIZE:i * OBJ_BLOCK_SIZE + OBJ_NAME_SIZE] for i in range(n_blocks)]
    prev_enc = _DAT_ENCODING
    _DAT_ENCODING = detect_file_encoding(samples)
    try:
        for i in range(n_blocks):
            base = i * OBJ_BLOCK_SIZE
            block_data = data[base:base + OBJ_BLOCK_SIZE]
            blocks.append(CharacterBlock(i, block_data))
    finally:
        _DAT_ENCODING = prev_enc
    return blocks


def export_dat_excel(blocks, outpath, use_hex=True):
    wb = openpyxl.Workbook()
    fmt_fn = to_hex if use_hex else to_dec

    header_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=10)
    header_fill = PatternFill(start_color="7B61FF", end_color="7B61FF", fill_type="solid")
    name_fill = PatternFill(start_color="EDE9FF", end_color="EDE9FF", fill_type="solid")
    ff_fill = PatternFill(start_color="FFF0F0", end_color="FFF0F0", fill_type="solid")
    zero_fill = PatternFill(start_color="F7F7F7", end_color="F7F7F7", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin', color='D9D6E4'),
        right=Side(style='thin', color='D9D6E4'),
        top=Side(style='thin', color='D9D6E4'),
        bottom=Side(style='thin', color='D9D6E4')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center')
    text_fmt = '@'

    def set_header(ws, headers):
        for col_idx, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = thin_border
            cell.number_format = text_fmt

    def write_note_row(ws, ncols, notes=None, note_start_col=4):
        """第2行作用说明，浅黄色背景，自动换行。
        notes: dict {offset_index: 说明文字}，从 note_start_col 列开始对应
        """
        note_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        wrap_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        max_lines = 1
        for col_idx in range(1, ncols + 1):
            value = ''
            if notes and col_idx >= note_start_col:
                off_idx = col_idx - note_start_col
                if off_idx in notes:
                    value = notes[off_idx]
                    lines = value.count('\n') + 1
                    if lines > max_lines:
                        max_lines = lines
            cell = ws.cell(row=2, column=col_idx, value=value)
            cell.fill = note_fill
            cell.border = thin_border
            cell.alignment = wrap_align
            cell.number_format = text_fmt
        ws.row_dimensions[2].height = 15 * max_lines

    def write_cell(ws, row, col, value, is_name=False, is_center=False, is_numeric=False, raw_val=None):
        cell = ws.cell(row=row, column=col, value=value)
        cell.number_format = text_fmt
        cell.border = thin_border
        if is_name:
            cell.font = Font(name="微软雅黑", size=10)
            cell.fill = name_fill
            cell.alignment = left_align
        elif is_numeric and raw_val is not None:
            cell.font = Font(name="Consolas", size=10)
            cell.alignment = center_align
            if raw_val == 0xFFFF:
                cell.fill = ff_fill
                cell.font = Font(name="Consolas", size=10, color="CC0000")
            elif raw_val == 0:
                cell.fill = zero_fill
                cell.font = Font(name="Consolas", size=10, color="999999")
        else:
            cell.font = Font(name="Consolas", size=10)
            cell.alignment = center_align if is_center else left_align
        return cell

    def apply_merge_groups(ws, merge_groups, note_start_col=4):
        """在第2行应用合并单元格组"""
        from openpyxl.styles import Alignment
        note_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        wrap_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        max_lines = 1
        for start_off, end_off, text in merge_groups:
            start_col = start_off + note_start_col
            end_col = end_off + note_start_col
            ws.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=end_col)
            cell = ws.cell(row=2, column=start_col, value=text)
            cell.fill = note_fill
            cell.alignment = wrap_align
            cell.border = thin_border
            cell.number_format = text_fmt
            lines = text.count('\n') + 1
            if lines > max_lines:
                max_lines = lines
        # 如果有合并组，重新设置第2行行高
        if merge_groups:
            current_h = ws.row_dimensions[2].height or 15
            new_h = max(current_h, 15 * max_lines)
            ws.row_dimensions[2].height = new_h

    # Sheet 1: 角色数据
    ws = wb.active
    ws.title = "角色数据"
    headers = ["序号", "名称A", "名称B"] + [f"OFFSET_{i}" for i in range(OBJ_FIELD_COUNT)]
    set_header(ws, headers)
    write_note_row(ws, len(headers), notes=OBJ_FIELD_NOTES)
    apply_merge_groups(ws, OBJ_FIELD_MERGES)

    for block in blocks:
        row = block.index + 3
        write_cell(ws, row, 1, fmt_fn(block.index), is_center=True)
        write_cell(ws, row, 2, block.name_a, is_name=True)
        write_cell(ws, row, 3, block.name_b, is_name=True)
        for i, val in enumerate(block.fields):
            write_cell(ws, row, i + 4, fmt_fn(val), is_numeric=True, raw_val=val)

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 16
    ws.column_dimensions['C'].width = 18
    for i in range(OBJ_FIELD_COUNT):
        ws.column_dimensions[get_column_letter(i + 4)].width = 9
    ws.freeze_panes = "D3"

    # Sheet 2: 角色数据（10进制）
    ws2 = wb.create_sheet("角色数据（10进制）")
    dec_headers = ["序号", "名称A", "名称B"] + [f"OFFSET_{i}" for i in range(OBJ_FIELD_COUNT)]
    set_header(ws2, dec_headers)
    write_note_row(ws2, len(dec_headers), notes=OBJ_FIELD_NOTES)
    apply_merge_groups(ws2, OBJ_FIELD_MERGES)

    for block in blocks:
        row = block.index + 3
        write_cell(ws2, row, 1, to_dec(block.index), is_center=True)
        write_cell(ws2, row, 2, block.name_a, is_name=True)
        write_cell(ws2, row, 3, block.name_b, is_name=True)
        for i, val in enumerate(block.fields):
            write_cell(ws2, row, i + 4, to_dec(val), is_numeric=True, raw_val=val)

    ws2.column_dimensions['A'].width = 6
    ws2.column_dimensions['B'].width = 16
    ws2.column_dimensions['C'].width = 18
    for i in range(OBJ_FIELD_COUNT):
        ws2.column_dimensions[get_column_letter(i + 4)].width = 9
    ws2.freeze_panes = "D3"

    wb.save(outpath)


# ============================================================
# item.dat 解析
# ============================================================
class ItemBlock:
    def __init__(self, index, raw_block):
        self.index = index
        self.raw = raw_block
        self.name = decode_name(raw_block[0:ITEM_NAME_SIZE])
        desc_raw = raw_block[ITEM_DESC_OFFSET:ITEM_DESC_OFFSET + ITEM_DESC_SIZE].rstrip(b'\x00')
        try:
            full_desc = decode_text_auto(desc_raw)
        except:
            full_desc = ''
        # 按全角空格「　」(Big5: A140) 分割描述为多段
        parts = [p for p in full_desc.split('\u3000') if p]
        # 描述1 = 前面所有段合并，描述2 = 最后一段（效果总结）
        if len(parts) >= 2:
            self.desc1 = '\u3000'.join(parts[:-1])
            self.desc2 = parts[-1]
        elif len(parts) == 1:
            self.desc1 = parts[0]
            self.desc2 = ''
        else:
            self.desc1 = ''
            self.desc2 = ''
        self.desc = full_desc
        self.fields = []
        for i in range(ITEM_FIELD_COUNT):
            off = ITEM_FIELD_OFFSET + i * 2
            val = struct.unpack_from('<H', raw_block, off)[0]
            self.fields.append(val)


def parse_item_file(filepath):
    global _DAT_ENCODING
    with open(filepath, 'rb') as f:
        data = f.read()
    total = len(data)
    n_blocks = total // ITEM_BLOCK_SIZE
    remainder = total % ITEM_BLOCK_SIZE
    blocks = []
    samples = []
    for i in range(n_blocks):
        base = i * ITEM_BLOCK_SIZE
        samples.append(data[base:base + ITEM_NAME_SIZE])
        samples.append(data[base + ITEM_DESC_OFFSET:base + ITEM_DESC_OFFSET + ITEM_DESC_SIZE])
    prev_enc = _DAT_ENCODING
    _DAT_ENCODING = detect_file_encoding(samples)
    try:
        for i in range(n_blocks):
            base = i * ITEM_BLOCK_SIZE
            block_data = data[base:base + ITEM_BLOCK_SIZE]
            blocks.append(ItemBlock(i, block_data))
    finally:
        _DAT_ENCODING = prev_enc
    return blocks


def export_item_excel(blocks, outpath, use_hex=True):
    wb = openpyxl.Workbook()
    fmt_fn = to_hex if use_hex else to_dec

    header_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=10)
    header_fill = PatternFill(start_color="7B61FF", end_color="7B61FF", fill_type="solid")
    name_fill = PatternFill(start_color="EDE9FF", end_color="EDE9FF", fill_type="solid")
    desc_fill = PatternFill(start_color="FFF8E7", end_color="FFF8E7", fill_type="solid")
    ff_fill = PatternFill(start_color="FFF0F0", end_color="FFF0F0", fill_type="solid")
    zero_fill = PatternFill(start_color="F7F7F7", end_color="F7F7F7", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin', color='D9D6E4'),
        right=Side(style='thin', color='D9D6E4'),
        top=Side(style='thin', color='D9D6E4'),
        bottom=Side(style='thin', color='D9D6E4')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
    text_fmt = '@'

    def set_header(ws, headers):
        for col_idx, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = thin_border
            cell.number_format = text_fmt

    def write_cell(ws, row, col, value, is_name=False, is_desc=False, is_center=False, is_numeric=False, raw_val=None):
        cell = ws.cell(row=row, column=col, value=value)
        cell.number_format = text_fmt
        cell.border = thin_border
        if is_name:
            cell.font = Font(name="微软雅黑", size=10)
            cell.fill = name_fill
            cell.alignment = left_align
        elif is_desc:
            cell.font = Font(name="微软雅黑", size=10)
            cell.fill = desc_fill
            cell.alignment = left_align
        elif is_numeric and raw_val is not None:
            cell.font = Font(name="Consolas", size=10)
            cell.alignment = center_align
            if raw_val == 0xFFFF:
                cell.fill = ff_fill
                cell.font = Font(name="Consolas", size=10, color="CC0000")
            elif raw_val == 0:
                cell.fill = zero_fill
                cell.font = Font(name="Consolas", size=10, color="999999")
        else:
            cell.font = Font(name="Consolas", size=10)
            cell.alignment = center_align if is_center else left_align
        return cell

    field_headers = [f"OFFSET_{i:02X}" for i in range(ITEM_FIELD_COUNT)]
    desc_headers = ["描述1", "描述2"]
    all_headers = ["序号", "道具名"] + desc_headers + field_headers

    def write_double_header(ws, headers):
        """双行表头：第1行字段名，第2行作用说明"""
        for col_idx, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = thin_border
            cell.number_format = text_fmt
        # 第2行作用说明，浅黄色背景
        note_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        note_font = Font(name="微软雅黑", size=10, color="666666")
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=2, column=col_idx, value='')
            cell.fill = note_fill
            cell.border = thin_border
            cell.alignment = center_align
            cell.number_format = text_fmt
        # 描述2列第2行说明
        cell = ws.cell(row=2, column=4, value=ITEM_DESC2_NOTE)
        cell.fill = note_fill
        cell.font = note_font
        cell.border = thin_border
        cell.alignment = center_align
        # 填充已知的作用说明（OFFSET字段）
        for fi, note in ITEM_FIELD_NOTES.items():
            # 序号(1) + 道具名(1) + 描述2列 = 4列基础，OFFSET从第5列开始
            col = 5 + fi
            if col <= len(headers):
                cell = ws.cell(row=2, column=col, value=note)
                cell.fill = note_fill
                cell.font = note_font
                cell.border = thin_border
                cell.alignment = center_align
        # 合并单元格组
        wrap_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        max_lines = 1
        for start_off, end_off, text in ITEM_FIELD_MERGES:
            start_col = 5 + start_off
            end_col = 5 + end_off
            if end_col > len(headers):
                continue
            ws.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=end_col)
            cell = ws.cell(row=2, column=start_col, value=text)
            cell.fill = note_fill
            cell.font = note_font
            cell.alignment = wrap_align
            cell.border = thin_border
            cell.number_format = text_fmt
            lines = text.count('\n') + 1
            if lines > max_lines:
                max_lines = lines
        if ITEM_FIELD_MERGES:
            current_h = ws.row_dimensions[2].height or 15
            new_h = max(current_h, 15 * max_lines)
            ws.row_dimensions[2].height = new_h

    # Sheet 1: 道具数据
    ws = wb.active
    ws.title = "道具数据"
    write_double_header(ws, all_headers)

    for block in blocks:
        row = block.index + 3
        write_cell(ws, row, 1, fmt_fn(block.index + 1), is_center=True)
        write_cell(ws, row, 2, block.name, is_name=True)
        write_cell(ws, row, 3, block.desc1, is_desc=True)
        write_cell(ws, row, 4, block.desc2, is_desc=True)
        for i, val in enumerate(block.fields):
            write_cell(ws, row, i + 5, fmt_fn(val), is_numeric=True, raw_val=val)

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 15
    for i in range(ITEM_FIELD_COUNT):
        ws.column_dimensions[get_column_letter(i + 5)].width = 9
    ws.freeze_panes = "E3"

    # Sheet 2: 道具数据（10进制）
    ws2 = wb.create_sheet("道具数据（10进制）")
    write_double_header(ws2, all_headers)

    for block in blocks:
        row = block.index + 3
        write_cell(ws2, row, 1, to_dec(block.index + 1), is_center=True)
        write_cell(ws2, row, 2, block.name, is_name=True)
        write_cell(ws2, row, 3, block.desc1, is_desc=True)
        write_cell(ws2, row, 4, block.desc2, is_desc=True)
        for i, val in enumerate(block.fields):
            write_cell(ws2, row, i + 5, to_dec(val), is_numeric=True, raw_val=val)

    ws2.column_dimensions['A'].width = 6
    ws2.column_dimensions['B'].width = 15
    ws2.column_dimensions['C'].width = 15
    ws2.column_dimensions['D'].width = 15
    for i in range(ITEM_FIELD_COUNT):
        ws2.column_dimensions[get_column_letter(i + 5)].width = 9
    ws2.freeze_panes = "E3"

    wb.save(outpath)


# ============================================================
# magic.dat 解析
# ============================================================
class MagicBlock:
    def __init__(self, index, raw_block):
        self.index = index
        self.raw = raw_block
        self.name = decode_name(raw_block[0:MAGIC_NAME_SIZE])
        # 描述文字 (0x2C~0x5F)
        desc_raw_all = raw_block[MAGIC_DESC_OFFSET:MAGIC_DESC_OFFSET + MAGIC_DESC_SIZE].rstrip(b'\x00')
        # 过滤开头的非 Big5 常用汉字字节
        # 部分魔法在描述前有额外的标记字节(如援护术0x94CD、大地精灵0x91E5、废止0x8140)
        # 判断规则：如果首字节 < 0xA4（非Big5常用汉字开头），则跳过2字节（一个WORD标记）
        if len(desc_raw_all) >= 2 and desc_raw_all[0] < 0xA4:
            desc_raw = desc_raw_all[2:]
        else:
            desc_raw = desc_raw_all
        try:
            self.desc = decode_text_auto(desc_raw)
        except:
            self.desc = ''
        # 数值区 (0x10~0x25, 11个WORD)
        self.fields = []
        for i in range(MAGIC_FIELD_COUNT):
            val = struct.unpack_from('<H', raw_block, MAGIC_FIELD_START + i * 2)[0]
            self.fields.append(val)


def parse_magic_file(filepath):
    global _DAT_ENCODING
    with open(filepath, 'rb') as f:
        data = f.read()
    total = len(data)
    n_blocks = total // MAGIC_BLOCK_SIZE
    remainder = total % MAGIC_BLOCK_SIZE
    blocks = []
    samples = []
    for i in range(n_blocks):
        base = i * MAGIC_BLOCK_SIZE
        samples.append(data[base:base + MAGIC_NAME_SIZE])
        samples.append(data[base + MAGIC_DESC_OFFSET:base + MAGIC_DESC_OFFSET + MAGIC_DESC_SIZE])
    prev_enc = _DAT_ENCODING
    _DAT_ENCODING = detect_file_encoding(samples)
    try:
        for i in range(n_blocks):
            base = i * MAGIC_BLOCK_SIZE
            block_data = data[base:base + MAGIC_BLOCK_SIZE]
            blocks.append(MagicBlock(i, block_data))
    finally:
        _DAT_ENCODING = prev_enc
    return blocks


class TechBlock:
    def __init__(self, index, raw_block):
        self.index = index
        self.raw = raw_block
        # 描述文字（从块开头开始，遇0结束）
        desc_end = raw_block.find(b'\x00')
        if desc_end < 0:
            desc_end = TECH_DESC_SIZE
        desc_raw = raw_block[:desc_end]
        try:
            self.desc = decode_text_auto(desc_raw)
        except:
            self.desc = ''


def parse_tech_file(filepath):
    global _DAT_ENCODING
    with open(filepath, 'rb') as f:
        data = f.read()
    total = len(data)
    n_blocks = total // TECH_BLOCK_SIZE
    remainder = total % TECH_BLOCK_SIZE
    blocks = []
    samples = [data[i * TECH_BLOCK_SIZE:i * TECH_BLOCK_SIZE + TECH_DESC_SIZE] for i in range(n_blocks)]
    prev_enc = _DAT_ENCODING
    _DAT_ENCODING = detect_file_encoding(samples)
    try:
        for i in range(n_blocks):
            base = i * TECH_BLOCK_SIZE
            block_data = data[base:base + TECH_BLOCK_SIZE]
            blocks.append(TechBlock(i, block_data))
    finally:
        _DAT_ENCODING = prev_enc
    return blocks


class AcqMgcRecord:
    def __init__(self, index, char_id, magic_id, level, raw_bytes):
        self.index = index
        self.char_id = char_id
        self.magic_id = magic_id
        self.level = level
        self.raw = raw_bytes
        self.char_name = ''
        self.magic_name = ''


def parse_acq_mgc_file(filepath):
    with open(filepath, 'rb') as f:
        data = f.read()
    records = []
    pos = 0
    idx = 0
    while pos < len(data):
        # 找下一个 FFFF
        ffff_pos = data.find(b'\xff\xff', pos)
        if ffff_pos < 0 or ffff_pos >= len(data):
            break
        seg_len = ffff_pos - pos
        # 只处理长度为10字节的标准记录（5个WORD）
        if seg_len == 10:
            char_id = struct.unpack_from('<H', data, pos)[0]
            magic_id = struct.unpack_from('<H', data, pos + 2)[0]
            level = struct.unpack_from('<H', data, pos + 6)[0]
            raw = data[pos:ffff_pos]
            records.append(AcqMgcRecord(idx, char_id, magic_id, level, raw))
            idx += 1
        pos = ffff_pos + 2
    return records


def export_acq_mgc_excel(records, outpath, char_names=None, magic_names=None):
    # 填充名称
    # 角色ID是 0-based（对应object.dat数组索引）
    # 魔法ID是 1-based（对应magic.xlsx序号）
    for rec in records:
        if char_names and 0 <= rec.char_id < len(char_names):
            rec.char_name = char_names[rec.char_id]
        if magic_names and 1 <= rec.magic_id <= len(magic_names):
            rec.magic_name = magic_names[rec.magic_id - 1]

    wb = openpyxl.Workbook()

    header_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=10)
    header_fill = PatternFill(start_color="7B61FF", end_color="7B61FF", fill_type="solid")
    name_fill = PatternFill(start_color="EDE9FF", end_color="EDE9FF", fill_type="solid")
    note_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    note_font = Font(name="微软雅黑", size=10, color="666666")
    thin_border = Border(
        left=Side(style='thin', color='D9D6E4'),
        right=Side(style='thin', color='D9D6E4'),
        top=Side(style='thin', color='D9D6E4'),
        bottom=Side(style='thin', color='D9D6E4')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
    text_fmt = '@'

    all_headers = ["序号", "角色ID", "角色名", "魔法ID", "魔法名", "习得等级"]

    def write_single_header(ws):
        for col_idx, h in enumerate(all_headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = thin_border
            cell.number_format = text_fmt

    def write_cell(ws, row, col, value, is_name=False, is_center=False):
        cell = ws.cell(row=row, column=col, value=value)
        cell.border = thin_border
        cell.number_format = text_fmt
        if is_name:
            cell.fill = name_fill
            cell.alignment = left_align
        elif is_center:
            cell.alignment = center_align
        else:
            cell.alignment = center_align

    def write_sheet(ws, is_hex):
        write_single_header(ws)
        for rec in records:
            row = rec.index + 2
            if is_hex:
                write_cell(ws, row, 1, to_hex(rec.index + 1), is_center=True)
                write_cell(ws, row, 2, to_hex(rec.char_id), is_center=True)
                write_cell(ws, row, 3, rec.char_name, is_name=True)
                write_cell(ws, row, 4, to_hex(rec.magic_id), is_center=True)
                write_cell(ws, row, 5, rec.magic_name, is_name=True)
                write_cell(ws, row, 6, to_hex(rec.level), is_center=True)
            else:
                write_cell(ws, row, 1, str(rec.index + 1), is_center=True)
                write_cell(ws, row, 2, str(rec.char_id), is_center=True)
                write_cell(ws, row, 3, rec.char_name, is_name=True)
                write_cell(ws, row, 4, str(rec.magic_id), is_center=True)
                write_cell(ws, row, 5, rec.magic_name, is_name=True)
                write_cell(ws, row, 6, str(rec.level), is_center=True)
        # 列宽
        ws.column_dimensions['A'].width = 6
        ws.column_dimensions['B'].width = 8
        ws.column_dimensions['C'].width = 14
        ws.column_dimensions['D'].width = 8
        ws.column_dimensions['E'].width = 18
        ws.column_dimensions['F'].width = 10
        ws.row_dimensions[1].height = 22
        ws.freeze_panes = 'B2'

    # Sheet1: 十六进制
    ws = wb.active
    ws.title = "魔法习得表"
    write_sheet(ws, is_hex=True)

    # Sheet2: 十进制
    ws2 = wb.create_sheet("魔法习得表（10进制）")
    write_sheet(ws2, is_hex=False)

    wb.save(outpath)


class AcqTechRecord:
    def __init__(self, index, char_id, tech_id, level, raw_bytes):
        self.index = index
        self.char_id = char_id
        self.tech_id = tech_id
        self.level = level
        self.raw = raw_bytes
        self.char_name = ''
        self.tech_desc = ''


def parse_acq_tech_file(filepath):
    with open(filepath, 'rb') as f:
        data = f.read()
    records = []
    pos = 0
    idx = 0
    while pos < len(data):
        # acq_tech 以 FFFF FFFF 作为结束符（两个连续WORD）
        # 找 FFFF
        ffff_pos = data.find(b'\xff\xff', pos)
        if ffff_pos < 0 or ffff_pos + 2 >= len(data):
            break
        # 检查后面是不是也是 FFFF
        if data[ffff_pos + 2] == 0xFF and data[ffff_pos + 3] == 0xFF:
            seg_len = ffff_pos - pos
            if seg_len == 8:
                char_id = struct.unpack_from('<H', data, pos)[0]
                tech_id = struct.unpack_from('<H', data, pos + 2)[0]
                level = struct.unpack_from('<H', data, pos + 6)[0]
                raw = data[pos:ffff_pos]
                records.append(AcqTechRecord(idx, char_id, tech_id, level, raw))
                idx += 1
            pos = ffff_pos + 4  # 跳过 FFFF FFFF
        else:
            pos = ffff_pos + 2
    return records


def export_acq_tech_excel(records, outpath, char_names=None, tech_descs=None):
    # 填充名称
    # 角色ID是 0-based（对应object.dat数组索引）
    # 特技ID是 1-based（对应tech.xlsx序号）
    for rec in records:
        if char_names and 0 <= rec.char_id < len(char_names):
            rec.char_name = char_names[rec.char_id]
        if tech_descs and 1 <= rec.tech_id <= len(tech_descs):
            rec.tech_desc = tech_descs[rec.tech_id - 1]

    wb = openpyxl.Workbook()

    header_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=10)
    header_fill = PatternFill(start_color="7B61FF", end_color="7B61FF", fill_type="solid")
    name_fill = PatternFill(start_color="EDE9FF", end_color="EDE9FF", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin', color='D9D6E4'),
        right=Side(style='thin', color='D9D6E4'),
        top=Side(style='thin', color='D9D6E4'),
        bottom=Side(style='thin', color='D9D6E4')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
    text_fmt = '@'

    all_headers = ["序号", "角色ID", "角色名", "特技ID", "特技描述", "习得等级"]

    def write_single_header(ws):
        for col_idx, h in enumerate(all_headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = thin_border
            cell.number_format = text_fmt

    def write_cell(ws, row, col, value, is_desc=False, is_center=False):
        cell = ws.cell(row=row, column=col, value=value)
        cell.border = thin_border
        cell.number_format = text_fmt
        if is_desc:
            cell.fill = name_fill
            cell.alignment = left_align
        elif is_center:
            cell.alignment = center_align
        else:
            cell.alignment = center_align

    def write_sheet(ws, is_hex):
        write_single_header(ws)
        for rec in records:
            row = rec.index + 2
            if is_hex:
                write_cell(ws, row, 1, to_hex(rec.index + 1), is_center=True)
                write_cell(ws, row, 2, to_hex(rec.char_id), is_center=True)
                write_cell(ws, row, 3, rec.char_name, is_desc=True)
                write_cell(ws, row, 4, to_hex(rec.tech_id), is_center=True)
                write_cell(ws, row, 5, rec.tech_desc, is_desc=True)
                write_cell(ws, row, 6, to_hex(rec.level), is_center=True)
            else:
                write_cell(ws, row, 1, str(rec.index + 1), is_center=True)
                write_cell(ws, row, 2, str(rec.char_id), is_center=True)
                write_cell(ws, row, 3, rec.char_name, is_desc=True)
                write_cell(ws, row, 4, str(rec.tech_id), is_center=True)
                write_cell(ws, row, 5, rec.tech_desc, is_desc=True)
                write_cell(ws, row, 6, str(rec.level), is_center=True)
        ws.column_dimensions['A'].width = 6
        ws.column_dimensions['B'].width = 8
        ws.column_dimensions['C'].width = 14
        ws.column_dimensions['D'].width = 8
        ws.column_dimensions['E'].width = 40
        ws.column_dimensions['F'].width = 10
        ws.row_dimensions[1].height = 22
        ws.freeze_panes = 'B2'

    ws = wb.active
    ws.title = "特技习得表"
    write_sheet(ws, is_hex=True)

    ws2 = wb.create_sheet("特技习得表（10进制）")
    write_sheet(ws2, is_hex=False)

    wb.save(outpath)


def export_tech_excel(blocks, outpath):
    wb = openpyxl.Workbook()

    header_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=10)
    header_fill = PatternFill(start_color="7B61FF", end_color="7B61FF", fill_type="solid")
    desc_fill = PatternFill(start_color="FFF8E7", end_color="FFF8E7", fill_type="solid")
    note_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    note_font = Font(name="微软雅黑", size=10, color="666666")
    thin_border = Border(
        left=Side(style='thin', color='D9D6E4'),
        right=Side(style='thin', color='D9D6E4'),
        top=Side(style='thin', color='D9D6E4'),
        bottom=Side(style='thin', color='D9D6E4')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
    text_fmt = '@'

    all_headers = ["序号", "描述"]
    DESC_COL = 2

    def write_single_header(ws):
        for col_idx, h in enumerate(all_headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = thin_border
            cell.number_format = text_fmt

    def write_cell(ws, row, col, value, is_desc=False, is_center=False):
        cell = ws.cell(row=row, column=col, value=value)
        cell.border = thin_border
        cell.number_format = text_fmt
        if is_desc:
            cell.fill = desc_fill
            cell.alignment = left_align
        elif is_center:
            cell.alignment = center_align
        else:
            cell.alignment = center_align

    # Sheet1: 特技数据
    ws = wb.active
    ws.title = "特技数据"
    write_single_header(ws)
    for block in blocks:
        row = block.index + 2
        write_cell(ws, row, 1, block.index + 1, is_center=True)
        write_cell(ws, row, 2, block.desc, is_desc=True)

    # 列宽
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 40
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = 'B2'

    wb.save(outpath)


def export_magic_excel(blocks, outpath):
    wb = openpyxl.Workbook()

    header_font = Font(name="微软雅黑", bold=True, color="FFFFFF", size=10)
    header_fill = PatternFill(start_color="7B61FF", end_color="7B61FF", fill_type="solid")
    name_fill = PatternFill(start_color="EDE9FF", end_color="EDE9FF", fill_type="solid")
    type_fill = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
    desc_fill = PatternFill(start_color="FFF8E7", end_color="FFF8E7", fill_type="solid")
    ff_fill = PatternFill(start_color="FFF0F0", end_color="FFF0F0", fill_type="solid")
    zero_fill = PatternFill(start_color="F7F7F7", end_color="F7F7F7", fill_type="solid")
    note_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    note_font = Font(name="微软雅黑", size=10, color="666666")
    thin_border = Border(
        left=Side(style='thin', color='D9D6E4'),
        right=Side(style='thin', color='D9D6E4'),
        top=Side(style='thin', color='D9D6E4'),
        bottom=Side(style='thin', color='D9D6E4')
    )
    center_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
    wrap_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    text_fmt = '@'

    # 列布局：序号 | 魔法名 | 描述 | OFFSET_00..OFFSET_0A
    field_headers = [f"OFFSET_{i:02X}" for i in range(MAGIC_FIELD_COUNT)]
    all_headers = ["序号", "魔法名", "描述"] + field_headers
    FIELD_START_COL = 4  # 数值区起始列 (第4列)

    def write_double_header(ws):
        for col_idx, h in enumerate(all_headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = thin_border
            cell.number_format = text_fmt
        for col_idx in range(1, len(all_headers) + 1):
            cell = ws.cell(row=2, column=col_idx, value='')
            cell.fill = note_fill
            cell.border = thin_border
            cell.alignment = center_align
            cell.number_format = text_fmt
        # 数值区字段说明
        for fi, note in MAGIC_FIELD_NOTES.items():
            col = FIELD_START_COL + fi
            if col <= len(all_headers):
                cell = ws.cell(row=2, column=col, value=note)
                cell.fill = note_fill
                cell.font = note_font
                cell.border = thin_border
                cell.alignment = center_align
        max_lines = 1
        for start_off, end_off, text in MAGIC_FIELD_MERGES:
            start_col = FIELD_START_COL + start_off
            end_col = FIELD_START_COL + end_off
            if end_col > len(all_headers):
                continue
            ws.merge_cells(start_row=2, start_column=start_col, end_row=2, end_column=end_col)
            cell = ws.cell(row=2, column=start_col, value=text)
            cell.fill = note_fill
            cell.font = note_font
            cell.alignment = wrap_align
            cell.border = thin_border
            cell.number_format = text_fmt
            lines = text.count('\n') + 1
            if lines > max_lines:
                max_lines = lines
        if MAGIC_FIELD_MERGES:
            current_h = ws.row_dimensions[2].height or 15
            new_h = max(current_h, 15 * max_lines)
            ws.row_dimensions[2].height = new_h

    def write_cell(ws, row, col, value, is_name=False, is_desc=False, is_center=False, is_numeric=False, raw_val=None):
        cell = ws.cell(row=row, column=col, value=value)
        cell.number_format = text_fmt
        cell.border = thin_border
        if is_name:
            cell.font = Font(name="微软雅黑", size=10)
            cell.fill = name_fill
            cell.alignment = left_align
        elif is_desc:
            cell.font = Font(name="微软雅黑", size=10)
            cell.fill = desc_fill
            cell.alignment = left_align
        elif is_numeric and raw_val is not None:
            cell.font = Font(name="Consolas", size=10)
            cell.alignment = center_align
            if raw_val == 0xFFFF:
                cell.fill = ff_fill
                cell.font = Font(name="Consolas", size=10, color="CC0000")
            elif raw_val == 0:
                cell.fill = zero_fill
                cell.font = Font(name="Consolas", size=10, color="999999")
        else:
            cell.font = Font(name="Consolas", size=10)
            cell.alignment = center_align if is_center else left_align
        return cell

    # Sheet 1: 魔法数据（十六进制）
    ws = wb.active
    ws.title = "魔法数据"
    write_double_header(ws)

    for block in blocks:
        row = block.index + 3
        write_cell(ws, row, 1, to_hex(block.index + 1), is_center=True)
        write_cell(ws, row, 2, block.name, is_name=True)
        write_cell(ws, row, 3, block.desc, is_desc=True)
        for i, val in enumerate(block.fields):
            write_cell(ws, row, FIELD_START_COL + i, to_hex(val), is_numeric=True, raw_val=val)

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 18
    ws.column_dimensions['C'].width = 30
    for i in range(MAGIC_FIELD_COUNT):
        ws.column_dimensions[get_column_letter(FIELD_START_COL + i)].width = 9
    ws.freeze_panes = "D3"

    # Sheet 2: 魔法数据（10进制）
    ws2 = wb.create_sheet("魔法数据（10进制）")
    write_double_header(ws2)

    for block in blocks:
        row = block.index + 3
        write_cell(ws2, row, 1, str(block.index + 1), is_center=True)
        write_cell(ws2, row, 2, block.name, is_name=True)
        write_cell(ws2, row, 3, block.desc, is_desc=True)
        for i, val in enumerate(block.fields):
            write_cell(ws2, row, FIELD_START_COL + i, str(val), is_numeric=True, raw_val=val)

    ws2.column_dimensions['A'].width = 6
    ws2.column_dimensions['B'].width = 18
    ws2.column_dimensions['C'].width = 30
    for i in range(MAGIC_FIELD_COUNT):
        ws2.column_dimensions[get_column_letter(FIELD_START_COL + i)].width = 9
    ws2.freeze_panes = "D3"

    wb.save(outpath)


# ============================================================
# 指令对照表
# ============================================================
def load_instr_map():
    map_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'evt_instr_map.json')
    if not os.path.exists(map_path):
        return {}
    with open(map_path, 'r', encoding='utf-8') as f:
        raw = json.load(f)
    result = {}
    for key, val in raw.items():
        # key 格式: "020F" / "0784" / "07 0000" 等，统一去掉空格并转大写
        func_val = ''
        if isinstance(val, str):
            func_val = val
        elif isinstance(val, dict) and 'func' in val:
            func_val = val['func']
        result[key.replace(' ', '').upper()] = func_val
    return result


def get_instr_func(opcode_str):
    """从指令对照表获取指令名称，opcode_str 如 '020F'/'0784'"""
    return INSTR_MAP.get(opcode_str.upper(), '')


INSTR_MAP = load_instr_map()

# 角色名表 (从 object.dat 加载，用于 0718 等指令的角色名解析)
CHAR_NAMES = []

# 道具名表 (从 item.dat 加载，用于 074F 等指令的道具名解析)
ITEM_NAMES = []

# 魔法名表 (从 magic.dat 加载，用于 acq_mgc 等解析)
MAGIC_NAMES = []


def load_magic_names(magic_path):
    """从 magic.dat 加载魔法名列表"""
    global MAGIC_NAMES
    MAGIC_NAMES = []
    if not os.path.isfile(magic_path):
        return
    blocks = parse_magic_file(magic_path)
    for b in blocks:
        MAGIC_NAMES.append(b.name)


def load_char_names(dat_path):
    """从 object.dat 加载角色名列表"""
    global CHAR_NAMES, _DAT_ENCODING
    CHAR_NAMES = []
    if not os.path.isfile(dat_path):
        return
    with open(dat_path, 'rb') as f:
        data = f.read()
    n_blocks = len(data) // OBJ_BLOCK_SIZE
    samples = [data[i * OBJ_BLOCK_SIZE:i * OBJ_BLOCK_SIZE + OBJ_NAME_A_SIZE] for i in range(n_blocks)]
    prev_enc = _DAT_ENCODING
    _DAT_ENCODING = detect_file_encoding(samples)
    try:
        for i in range(n_blocks):
            base = i * OBJ_BLOCK_SIZE
            name_raw = data[base:base+OBJ_NAME_A_SIZE]
            # 以第一个 0x00 作为名字结束标记
            null_pos = name_raw.find(b'\x00')
            if null_pos >= 0:
                name_raw = name_raw[:null_pos]
            try:
                name = decode_text_auto(name_raw)
            except:
                name = ''
            CHAR_NAMES.append(name)
    finally:
        _DAT_ENCODING = prev_enc


def get_char_name(idx):
    """获取角色名，超出范围返回 '角色XX'"""
    if 0 <= idx < len(CHAR_NAMES) and CHAR_NAMES[idx]:
        return sanitize_text(CHAR_NAMES[idx])
    return '角色%d' % idx


def get_magic_name(idx):
    """获取魔法名（MAGIC_NAMES 为 0-based 索引），超出范围返回 '魔法XX'"""
    if 0 <= idx < len(MAGIC_NAMES) and MAGIC_NAMES[idx]:
        return sanitize_text(MAGIC_NAMES[idx])
    return '魔法%d' % idx


def load_item_names(item_path):
    """从 item.dat 加载道具名列表"""
    global ITEM_NAMES
    ITEM_NAMES = []
    if not os.path.isfile(item_path):
        return
    blocks = parse_item_file(item_path)
    for b in blocks:
        ITEM_NAMES.append(b.name)


def get_item_name(idx_1based):
    """获取道具名，idx 是1-based序号"""
    idx0 = idx_1based - 1
    if 0 <= idx0 < len(ITEM_NAMES) and ITEM_NAMES[idx0]:
        return sanitize_text(ITEM_NAMES[idx0])
    return '道具%d' % idx_1based


# ============================================================
# SCR 脚本解析
# ============================================================


# ============================================================
# SCR 脚本 v3：按 ScRipt.exe 逆向出的真实文法做元素级分割
# （逆向依据：ConvParam 0x403505 / CompileFunc 0x40154E）
#   00 + int32                 立即数（不是"元数据"！）
#   01 + int32 len + len bytes 字符串（繁体版 Big5 与残留日文 SJIS 混编）
#   03 + int32                 变量引用（按声明顺序编号）
#   06 + int32                 @f 常量
#   08 + uint8 op              运算符；op>=0x0F 的比较/逻辑符前后各包一个 FF
#   07 + uint16 funcNo + 参数   函数调用：每个参数表达式自带结尾 FF；无参时编译器补一个 FF
#   02 + uint16 sub ...        流程控制：0009=变量声明, 000F=if, 0012=while, 0013=jmp
#   FF                         参数结束 / 语句结束
# 说明：一条语句 = 元素序列 + 语句级 FF；元素之间的 FF 表示参数边界。
# ============================================================
SCR_OPS = ["*", "/", "+", "-", "%", "&", "|", "!", "=", "+=", "-=", "*=", "/=",
           "&=", "|=", "==", "!=", "<", "<=", ">", ">=", "&&", "||"]
SCR_EVAL_FUNCNO = 0x384     # 900 号内建：运行时表达式求值 eval("#999999　天之聲…")
SCR_SIMPLE_ELEMS = (0x00, 0x03, 0x06)   # 5 字节定长元素
SCR_ASSIGN_OPS = (8, 9, 10, 11, 12, 13, 14)   # = += -= *= /= &= |=
# FLAG 编号语义：func_9（写）/func_10（读）/func_14（写布尔）共享同一编号空间。
# 脚本全集内 0 号=章节、1 号=章节分段、7 号=地图配置、9 号=地图EVENT标记地点（均零反例，已全量验证）；
# 其余编号暂只显示「N号FLAG」。
SCR_FLAG_READ_SEM = {'0': '章节', '1': '章节分段', '7': '地图配置', '9': '地图EVENT标记地点'}
# 已知语义的零参函数：函数号 → 返回值的中文描述。用于 var_X = func_98() 等赋值渲染，
# 并登记 var_sem 使后续 if/while 条件里的该变量也渲染为语义名（与 func_10 处理一致）。
SCR_ZEROARG_FUNC_SEM = {
    98: '地图上前往地点的编号',         # func_98：返回地图上前往地点的编号（world 世界地图）
    100: '区域地图上前往地点的编号',    # func_100：返回区域地图上前往地点的编号（area00~07）
}

def _flag_label(idx):
    """FLAG 编号 → 可读标签：0→章节、1→章节分段、其余→N号FLAG。"""
    idx = str(idx).strip()
    return SCR_FLAG_READ_SEM.get(idx, idx + '号FLAG')

def _inline_func10(s):
    """把参数字符串里的 func_10(N) 内联替换为 N号FLAG。

    用于坐标/方向等参数在运行时通过读 FLAG 动态取值的场景（如 func_26 初始化角色）。
    顶层裸调用 func_10 和 if/while 条件里的 func_10 另有渲染路径，不依赖此处。
    """
    if not isinstance(s, str):
        return s
    return re.sub(r'func_10\((\d+)\)', lambda m: _flag_label(m.group(1)), s)

def _flag_anno(idx):
    """FLAG 编号 → 追加注释：返回「（当前章节）」等，已知语义编号统一加「当前」前缀；否则 None。"""
    idx = str(idx).strip()
    if idx in SCR_FLAG_READ_SEM:
        return '（当前%s）' % SCR_FLAG_READ_SEM[idx]
    return None
# 人工核实的参数个数：全脚本仅单次出现、投票门槛(>=2票)不足，
# 但字节边界干净可确认。覆盖在自动推断结果之上，避免「参数未知→只解析首参」把多参调用拆碎。
SCR_MANUAL_ARGCOUNTS = {
    0x001D: 2,   # func_29：scene01 唯一调用 func_29(2, 56)，第2参 FF 后紧跟 07 2C(func_44 顶层语句)
    0x0014: 0,   # func_20：全脚本 3 次调用均为零参 func_20()（屏幕闪烁），自动推断误把语句结束 FF 计为 1 参
    0x0053: 0,   # func_83：全脚本 7 次调用均为零参 func_83()（停止画面震动），自动推断误把语句结束 FF 计为 1 参
    0x006B: 0,   # func_107：全脚本 1 次调用 area00 @0x0C2C，原始字节 07 6B 00 FF 为零参（末尾 FF 是语句结束符）
}


def _scr_u16(d, i):
    return d[i] | (d[i + 1] << 8)


def _scr_i32(d, i):
    return struct.unpack_from('<i', d, i)[0]


def _scr_accumulate_argstats(d, exact, votes, rowset=None, calls=None):
    """按编译器写出的 FF 结构统计某文件里各函数调用站点的参数个数，累加到 exact/votes。
    精确层：赋值/比较后紧跟调用时出现的双 FF（参数FF + 语句FF），逐字节可靠。
    投票层：所有调用站点以简单元素扫描，仅在无歧义边界处记票。
    没有 funclist 时，这是区分 f(a); g(b) 与 f(a, g(b)) 的唯一依据。
    rowset/calls 给定时只统计已确认的元素起点/调用起点（剔除立即数、字符串里的伪命中）。"""
    n = len(d)

    def scan_args(j):
        cnt = 0
        while j < n:
            b = d[j]
            if b in SCR_SIMPLE_ELEMS:
                j += 5
            elif b == 0x01:
                if j + 5 > n:
                    return None
                ln = _scr_i32(d, j + 1)
                if ln < 0 or j + 5 + ln > n:
                    return None
                j += 5 + ln
            elif b == 0x07:
                return None                     # 嵌套调用，本站点不可靠
            elif b == 0x08:
                return cnt                      # 运算符接上 → 调用已结束
            elif b == 0xFF:
                cnt += 1                        # 当前 FF 对应一个参数的结束
                if j + 1 >= n:
                    return cnt
                nb = d[j + 1]
                if nb == 0xFF:                  # 双 FF：参数FF + 外层FF
                    return cnt
                if nb == 0x02:                  # 后跟流程控制
                    return cnt
                if nb == 0x03 and j + 7 <= n and d[j + 6] == 0x08 and d[j + 7] in SCR_ASSIGN_OPS:
                    return cnt                  # 后跟赋值语句
                if nb == 0x07 and j + 5 <= n and d[j + 3] == 0x84 and d[j + 4] == 0x03 and d[j + 5] == 0x01:
                    return cnt                  # 后跟 eval 语句
                if nb == 0x07:                  # 后跟另一函数调用
                    return cnt
                if nb in SCR_SIMPLE_ELEMS or nb == 0x01:
                    j += 1                      # FF + 简单元素/字符串 = 下一参数开始
                    continue
                return None
            else:
                return None
        return cnt

    i = 0
    while i + 10 <= n:
        # 模式1: [03 变量][08 赋值op][07 funcNo]...
        if d[i] == 0x03 and d[i + 5] == 0x08 and d[i + 6] in SCR_ASSIGN_OPS and d[i + 7] == 0x07:
            no = d[i + 8] | (d[i + 9] << 8)
            j = i + 10
        # 模式2: [03 变量][FF][08 比较op][FF][07 funcNo]...  (if/while 条件)
        elif (d[i] == 0x03 and d[i + 5] == 0xFF and d[i + 6] == 0x08
              and d[i + 7] >= 0x0F and d[i + 8] == 0xFF and d[i + 9] == 0x07):
            no = d[i + 10] | (d[i + 11] << 8)
            j = i + 12
        else:
            i += 1
            continue
        if rowset is not None and i not in rowset:
            i += 1
            continue
        cnt = 0
        ok = True
        while j < n:
            b = d[j]
            if b in SCR_SIMPLE_ELEMS:
                j += 5
            elif b == 0x07:
                ok = False
                break
            elif b == 0xFF:
                if j + 1 < n and d[j + 1] == 0xFF:
                    break
                j += 1
                cnt += 1
            else:
                ok = False
                break
        if ok and j + 1 < n and d[j] == 0xFF and d[j + 1] == 0xFF:
            exact.setdefault(no, {})
            exact[no][cnt + 1] = exact[no].get(cnt + 1, 0) + 1
        i += 1

    for i in (calls if calls is not None else range(n - 3)):
        if d[i] != 0x07:
            continue
        no = _scr_u16(d, i + 1)
        if no == SCR_EVAL_FUNCNO:
            continue
        c = scan_args(i + 3)
        if c is not None:
            votes.setdefault(no, {})
            votes[no][c] = votes[no].get(c, 0) + 1


def _scr_pick_argcounts(exact, votes):
    """由 exact/votes 统计得出各函数的参数个数（exact 唯一值优先，否则投票严格多数）"""
    out = {}
    for no, dd in exact.items():
        if len(dd) == 1:
            out[no] = next(iter(dd))
    for no, vv in votes.items():
        if no in out:
            continue
        best = max(vv, key=lambda k: vv[k])
        others = sum(v for k, v in vv.items() if k != best)
        if vv[best] > others and vv[best] >= 2:
            out[no] = best
    return out


def scr_infer_argcounts(d):
    exact, votes = {}, {}
    _scr_accumulate_argstats(d, exact, votes)
    return _scr_pick_argcounts(exact, votes)


def scr_infer_argcounts_global(paths):
    """跨文件汇总参数个数：funcNo 由 ScRipt.exe 的函数表统一编号，同一函数
    在所有脚本里的参数个数必然相同；单文件证据不足时由全量投票补足。
    先做一轮原始扫描得到初表，再用初表解析出真实元素/调用起点，重新统计并迭代，
    避免把立即数、字符串内部的字节误当成调用站点。"""
    datas = []
    for p in paths:
        try:
            datas.append(open(p, 'rb').read())
        except OSError:
            pass
    exact, votes = {}, {}
    for d in datas:
        _scr_accumulate_argstats(d, exact, votes)
    inferred = _scr_pick_argcounts(exact, votes)
    inferred.update(SCR_MANUAL_ARGCOUNTS)
    for _ in range(2):
        exact, votes = {}, {}
        for d in datas:
            prog = ScrParser(d, inferred).parse()
            _scr_accumulate_argstats(d, exact, votes, prog.starts, prog.calls)
        inferred = _scr_pick_argcounts(exact, votes)
        inferred.update(SCR_MANUAL_ARGCOUNTS)
    return inferred


def _scr_try(pair, enc):
    try:
        return pair.decode(enc)
    except Exception:
        return None


def _scr_pair_quality(s):
    """单对字节解码的可信度：负数=误读特征，正数=越像正常译文"""
    if not s:
        return -99
    if any(0x3040 <= ord(c) <= 0x30FF for c in s):      # 假名/日文标点
        return 5
    if any(0xFF61 <= ord(c) <= 0xFF9F for c in s):      # 半角片假名=Big5 被读成 SJIS
        return -5
    if all(c.isascii() for c in s):                      # 双字节解成 ASCII=误读
        return -3
    if 0x4E00 <= ord(s[0]) <= 0x9FFF:                    # 汉字
        return 3
    if 0xFF01 <= ord(s[0]) <= 0xFF5E:                    # 全角符号
        return 1
    return 0


def _scr_text(raw):
    """SCR 字符串解码：逐字节对判 Big5(cp950) / SJIS(cp932)，与 scr_disasm 一致"""
    raw = raw.replace(b'\x00', b'')
    if not raw:
        return ''
    only_b5 = only_sj = 0
    i = 0
    while i < len(raw):
        if raw[i] < 0x80:
            i += 1
            continue
        pair = raw[i:i + 2]
        b5, sj = _scr_try(pair, 'cp950'), _scr_try(pair, 'cp932')
        if b5 and not sj:
            only_b5 += 1
        elif sj and not b5:
            only_sj += 1
        i += 2 if (b5 or sj) else 1
    prefer_b5 = only_b5 >= only_sj
    out = []
    i = 0
    while i < len(raw):
        c = raw[i]
        if c < 0x80:
            out.append(chr(c))
            i += 1
            continue
        pair = raw[i:i + 2]
        b5, sj = _scr_try(pair, 'cp950'), _scr_try(pair, 'cp932')
        q5, qj = _scr_pair_quality(b5), _scr_pair_quality(sj)
        if q5 < 0 and qj < 0:
            out.append(pair.decode('latin-1', 'replace'))
            i += 2
            continue
        if q5 > qj or (q5 == qj and prefer_b5):
            out.append(b5)
        else:
            out.append(sj)
        i += 2
    return ''.join(out)


class ScrParser:
    """按真实文法做线性解析；每个元素一行，字节切片连续且完整覆盖原文件"""

    def __init__(self, data, inferred=None):
        self.d = data
        self.n = len(data)
        self.rows = []
        self.i = 0
        self.var_count = 0
        self.var_sem = {}        # var_XXXX → FLAG 语义标签（由 var_X = func_10(N) 登记，供 if 条件替换）
        self.suppress = 0        # >0 时：正在解析 07 调用内部，元素不再单独出行
        self.starts = set()      # 所有真实元素起点（含被合并掉的调用参数）
        self.calls = []          # 所有 07 调用起点（含嵌套调用）
        # funcNo -> 参数个数；调用方可传入跨文件汇总表
        self.inferred = inferred if inferred is not None else scr_infer_argcounts(data)

    # ---- 行构造 ----
    def emit(self, pos, opcode, raw, func, text, depth):
        self.starts.add(pos)
        if self.suppress:
            return
        self.rows.append({
            'offset': pos,
            'opcode_str': opcode,
            'hex': raw.hex().upper(),
            'func': func,
            'text': text,
            'raw': raw,
            'depth': depth,
            'stmt': '',
        })

    def set_stmt(self, row_idx, text):
        if 0 <= row_idx < len(self.rows) and not self.rows[row_idx]['stmt']:
            self.rows[row_idx]['stmt'] = text

    # ---- 主循环 ----
    def parse(self):
        while self.i < self.n:
            start = self.i
            b = self.d[self.i]
            if b == 0x02:
                self.parse_ctrl()
            elif b in (0x00, 0x01, 0x03, 0x06, 0x07, 0x08):
                self.parse_expr_stmt()
            elif b == 0xFF:
                self.emit(self.i, 'FF', self.d[self.i:self.i + 1], '语句分隔（空语句）', '', 0)
                self.i += 1
            else:
                self.emit(self.i, '%02X' % b, self.d[self.i:self.i + 1],
                          '未知字节（不在文法内）', '', 0)
                self.i += 1
            if self.i == start:      # 防御：任何分支都不允许不前进
                self.i += 1
        return self

    # ---- 流程控制 / 变量声明 ----
    def parse_ctrl(self):
        d, i = self.d, self.i
        sub = d[i + 1] | (d[i + 2] << 8) if i + 2 < self.n else 0

        if sub == 0x0009:
            # 变量声明: [02][0009] + ([uint16 size][size bytes])×N + FF
            head = len(self.rows)
            self.emit(i, '02 09', d[i:i + 3], '变量声明', '声明槽×N', 0)
            i += 3
            slots = []
            while i + 2 <= self.n and d[i] != 0xFF:
                size = d[i] | (d[i + 1] << 8)
                if size > 0x400 or i + 2 + size > self.n:
                    break
                raw = d[i:i + 2 + size]
                txt = self.decl_text(raw[2:], self.var_count)
                self.var_count += 1
                slots.append(txt)
                self.emit(i, 'DECL', raw, '声明槽', txt, 1)
                i += 2 + size
            if i < self.n and d[i] == 0xFF:
                self.emit(i, 'FF', d[i:i + 1], '语句结束', '', 0)
                i += 1
            self.set_stmt(head, '  //  '.join(slots))
            self.i = i

        elif sub == 0x000F:
            # if: [02][000F][int32 假跳目标] 条件 FF
            # 整条 if 头部+条件压成一行（条件元素不再单独出行）
            target = struct.unpack_from('<i', d, i + 3)[0]
            start = i
            head = len(self.rows)
            self.emit(i, '02 0F', d[i:i + 7], '流程控制 if',
                      '假跳→0x%04X' % target, 0)
            i += 7
            self.suppress += 1
            try:
                cond, i = self.parse_expr(i, 1)
            finally:
                self.suppress -= 1
            if i < self.n and d[i] == 0xFF:
                i += 1          # 条件表达式终结 FF
            if i < self.n and d[i] == 0xFF:
                i += 1          # 编译器在头部后固定补的空语句分隔 FF
            self.i = i
            row = self.rows[head]
            row['raw'] = d[start:i]
            row['hex'] = row['raw'].hex().upper()
            row['stmt'] = 'if (%s) {' % cond
            # G 列展开为中文条件：所有可解析条件均渲染（运算符→中文；
            # 已绑定 FLAG 语义的变量 / func_10(N) 替换为语义标签，其余变量保持原名）。
            # H 列始终保留原始 if(...) 形式。
            if cond:
                row['text'] = '如果 %s 则继续执行，否则 跳转→0x%04X' % (
                    self._render_cond_cn(cond), target)

        elif sub == 0x0012:
            # while: [02][0012][int32 出口] 条件 FF [FF]
            # 与 if 一致：整条 while 头部+条件压成一行
            target = struct.unpack_from('<i', d, i + 3)[0]
            start = i
            head = len(self.rows)
            self.emit(i, '02 12', d[i:i + 7], '流程控制 while',
                      '出口→0x%04X' % target, 0)
            i += 7
            self.suppress += 1
            try:
                cond, i = self.parse_expr(i, 1)
            finally:
                self.suppress -= 1
            if i < self.n and d[i] == 0xFF:
                i += 1          # 条件表达式终结 FF
            if i < self.n and d[i] == 0xFF:
                i += 1          # 头部后的空语句分隔 FF
            self.i = i
            row = self.rows[head]
            row['raw'] = d[start:i]
            row['hex'] = row['raw'].hex().upper()
            row['stmt'] = 'while (%s) {' % cond
            # 与 if 一致：G 列展开为中文条件（变量/func_10 语义替换 + 运算符中文化）。
            if cond:
                row['text'] = '当 %s 成立时循环，否则 出口→0x%04X' % (
                    self._render_cond_cn(cond), target)

        elif sub == 0x0013:
            # jmp: [02][0013][int32 目标]（编译器不补 FF）
            target = struct.unpack_from('<i', d, i + 3)[0]
            head = len(self.rows)
            self.emit(i, '02 13', d[i:i + 7], '流程控制 jmp', '跳转→0x%04X' % target, 0)
            self.set_stmt(head, 'jmp 0x%04X' % target)
            self.i = i + 7

        else:
            self.emit(i, '02 %02X' % sub, d[i:i + 3], '未知流程控制', 'sub=0x%04X' % sub, 0)
            self.i = i + 3

    # ---- 条件中文渲染（if/while）----
    def _render_cond_cn(self, cond):
        """把条件表达式渲染为中文：func_10(N)→标签、绑定变量→语义、运算符→中文。"""
        s = cond
        # func_10(N) → FLAG 标签（先替换，避免后续变量替换误伤）
        s = re.sub(r'func_10\((\d+)\)', lambda m: _flag_label(m.group(1)), s)
        # func_33(char, x, y) → 判断角色当前坐标（仅嵌在 if/while 条件中，无顶层 07 0021 行；返回值 1/0 语义不在 G 列渲染，见 README）
        s = re.sub(r'func_33\((\d+),\s*(\d+),\s*(\d+)\)',
                   lambda m: '判断%s号角色当前坐标是否（%s，%s）' % (
                       m.group(1), m.group(2), m.group(3)), s)
        # 绑定变量 → 其语义标签
        for v, sem in self.var_sem.items():
            s = re.sub(r'\b' + re.escape(v) + r'\b', sem, s)
        # 运算符：多字符优先，避免 <= 被 < 拆散
        for op, cn in (('==', '等于'), ('!=', '不等于'),
                       ('>=', '大于等于'), ('<=', '小于等于'),
                       ('>', '大于'), ('<', '小于'),
                       ('&&', '且'), ('||', '或')):
            s = s.replace(op, cn)
        # 比较运算符后紧贴值（与「等于1」风格一致）
        s = re.sub(r'(等于|不等于|大于等于|小于等于|大于|小于)\s+', r'\1', s)
        # 清理解析异常产生的重复「且」（如 && &&）
        s = re.sub(r'\s*且\s+且\s*', ' 且 ', s)
        # 归一化空白
        s = re.sub(r'\s+', ' ', s).strip()
        return s

    def decl_text(self, raw, idx):
        if len(raw) == 1:
            val = str(raw[0])
        elif len(raw) == 2:
            val = str(struct.unpack('<h', raw)[0])
        elif len(raw) == 4:
            printable = all(c == 0 or 0x20 <= c < 0x7F or c >= 0x81 for c in raw)
            if raw[3] == 0 and printable:
                val = '"%s"' % _scr_text(raw[:3])
            else:
                val = str(struct.unpack('<i', raw)[0])
        else:
            val = '"%s"' % _scr_text(raw.rstrip(b'\x00'))
        return 'var_%04d = %s   # 声明' % (idx, val)

    # ---- 表达式语句 ----
    def parse_expr_stmt(self):
        d = self.d
        start = self.i
        flat = d[start] == 0x03        # 03 开头的语句（赋值/比较/裸变量）整条压成一行
        head = len(self.rows)
        if flat:
            self.suppress += 1
        parts = []
        pending_cmp = 0
        try:
            while self.i < self.n:
                i = self.i
                b = d[i]

                if b == 0xFF:
                    # 比较运算符的"前括号"：FF 08 op(op>=0x0F)
                    if i + 2 < self.n and d[i + 1] == 0x08 and d[i + 2] >= 0x0F:
                        self.emit(i, 'FF', d[i:i + 1], '比较符前括号', '', 1)
                        self.i += 1
                        continue
                    if pending_cmp > 0:
                        self.emit(i, 'FF', d[i:i + 1], '比较符后括号', '', 1)
                        pending_cmp -= 1
                        self.i += 1
                        continue
                    self.emit(i, 'FF', d[i:i + 1], '语句结束', '', 0)
                    self.i += 1
                    break

                if b == 0x08:
                    op = d[i + 1] if i + 1 < self.n else 0
                    sym = SCR_OPS[op] if op < len(SCR_OPS) else 'op%02X' % op
                    self.emit(i, '08 %02X' % op, d[i:i + 2],
                              '运算符(比较)' if op >= 0x0F else '运算符', sym, 1)
                    if op >= 0x0F:
                        pending_cmp += 1
                    parts.append(sym)
                    self.i += 2
                    continue

                if b == 0x07:
                    parts.append(self.parse_call(1))
                    # 函数调用结束即语句结束（除非紧跟运算符，属同一表达式）
                    if self.i < self.n and d[self.i] == 0x08:
                        continue
                    # 赋值/表达式语句：调用后还有语句级 FF（裸调用语句的最后参数 FF 已被调用本身消费）
                    if (len(parts) > 1 and self.i < self.n and d[self.i] == 0xFF):
                        self.emit(self.i, 'FF', d[self.i:self.i + 1], '语句结束', '', 0)
                        self.i += 1
                    break

                if b in SCR_SIMPLE_ELEMS or b == 0x01:
                    parts.append(self.parse_simple(1))
                    continue

                break       # 遇到 0x02 或非法字节 → 本条语句结束
        finally:
            if flat:
                self.suppress -= 1

        stmt = (' '.join(parts).strip() or '(空)') + ';'
        display = stmt
        # 变量语义追踪：var_X = func_10(N) 或已知语义的零参函数（如 func_98）登记 var_X 语义，
        # 供后续 if/while 条件替换变量名；若变量被重新赋为其他值，清除旧语义（避免语义漂移）。
        m_asg = re.match(r'^(var_\d+) = (.+);$', stmt)
        if m_asg:
            vname, rhs = m_asg.group(1), m_asg.group(2)
            mf = re.match(r'^func_10\((\d+)\)$', rhs)
            sem = None
            if mf:
                sem = _flag_label(mf.group(1))
            else:
                mzf = re.match(r'^func_(\d+)\(\)$', rhs)
                if mzf and int(mzf.group(1)) in SCR_ZEROARG_FUNC_SEM:
                    sem = SCR_ZEROARG_FUNC_SEM[int(mzf.group(1))]
            if sem is not None:
                self.var_sem[vname] = sem
            else:
                self.var_sem.pop(vname, None)
        # 赋值读 FLAG：var_XXXX = func_10(N) → 让 var_XXXX 等于 N号FLAG 的值
        # 仅识别右侧为单一 func_10 调用的纯赋值；H 列仍保留原始语句。
        m = re.match(r'^(var_\d+) = func_10\((\d+)\);$', stmt)
        if m:
            var_name, idx = m.group(1), m.group(2)
            base = '让 %s 等于 %s号FLAG 的值' % (var_name, idx)
            anno = _flag_anno(idx)
            if anno is not None:
                base += anno
            display = base
        # 已知语义的零参函数赋值：var_X = func_98() → 让 var_X 等于 地图上前往地点的编号
        mzf = re.match(r'^(var_\d+) = func_(\d+)\(\);$', stmt)
        if mzf:
            fno = int(mzf.group(2))
            if fno in SCR_ZEROARG_FUNC_SEM:
                display = '让 %s 等于 %s' % (mzf.group(1), SCR_ZEROARG_FUNC_SEM[fno])
        if flat:
            # 整条语句一行：完整HEX 覆盖 03 + 运算符 + 操作数 + 结尾 FF
            self.emit(start, '03', d[start:self.i], '变量语句', display, 0)
            self.rows[-1]['stmt'] = stmt
        else:
            self.set_stmt(head, stmt)

    # ---- 表达式（用于 if/while 条件）：停在终结 FF 上 ----
    def parse_expr(self, i, depth):
        parts = []
        pending_cmp = 0
        while i < self.n:
            b = self.d[i]
            if b == 0xFF:
                if i + 2 < self.n and self.d[i + 1] == 0x08 and self.d[i + 2] >= 0x0F:
                    self.emit(i, 'FF', self.d[i:i + 1], '比较符前括号', '', depth)
                    i += 1
                    continue
                if pending_cmp > 0:
                    self.emit(i, 'FF', self.d[i:i + 1], '比较符后括号', '', depth)
                    pending_cmp -= 1
                    i += 1
                    continue
                return ' '.join(parts), i
            if b == 0x08:
                op = self.d[i + 1] if i + 1 < self.n else 0
                sym = SCR_OPS[op] if op < len(SCR_OPS) else 'op%02X' % op
                self.emit(i, '08 %02X' % op, self.d[i:i + 2],
                          '运算符(比较)' if op >= 0x0F else '运算符', sym, depth)
                if op >= 0x0F:
                    pending_cmp += 1
                parts.append(sym)
                i += 2
                continue
            if b == 0x07:
                self.i = i
                parts.append(self.parse_call(depth))
                i = self.i
                continue
            if b in SCR_SIMPLE_ELEMS or b == 0x01:
                self.i = i
                parts.append(self.parse_simple(depth))
                i = self.i
                continue
            return ' '.join(parts), i
        return ' '.join(parts), i

    # ---- 定长元素 / 字符串 ----
    def parse_simple(self, depth):
        d, i = self.d, self.i
        b = d[i]
        if b == 0x00:
            val = struct.unpack_from('<i', d, i + 1)[0]
            self.emit(i, '00', d[i:i + 5], '立即数', str(val), depth)
            self.i = i + 5
            return str(val)
        if b == 0x03:
            no = struct.unpack_from('<i', d, i + 1)[0]
            self.emit(i, '03', d[i:i + 5], '变量引用', 'var_%04d' % no, depth)
            self.i = i + 5
            return 'var_%04d' % no
        if b == 0x06:
            no = struct.unpack_from('<i', d, i + 1)[0]
            self.emit(i, '06', d[i:i + 5], '@f 常量', '@f%d' % no, depth)
            self.i = i + 5
            return '@f%d' % no
        if b == 0x01:
            ln = struct.unpack_from('<i', d, i + 1)[0]
            if ln < 0 or i + 5 + ln > self.n:
                self.emit(i, '01', d[i:i + 1], '字符串(长度非法)', 'len=%d' % ln, depth)
                self.i = i + 1
                return '???'
            raw = d[i:i + 5 + ln]
            txt = _scr_text(d[i + 5:i + 5 + ln])
            self.emit(i, '01', raw, '字符串', txt, depth)
            self.i = i + 5 + ln
            return '"%s"' % txt
        self.emit(i, '%02X' % b, d[i:i + 1], '未知元素', '', depth)
        self.i = i + 1
        return '???'

    # ---- 函数调用 ----
    def parse_call(self, depth):
        """07 调用整条压成一行：函数名 + 全部参数写在同一行，
        参数元素不再单独出行；完整HEX 覆盖整条调用。"""
        d = self.d
        start = self.i
        no = (d[start + 1] | (d[start + 2] << 8)) if start + 2 < self.n else 0
        name = 'func_%d' % no
        self.calls.append(start)
        self.suppress += 1
        try:
            display_text, stmt_text = self._parse_call_body(depth, start + 3, no, name)
        finally:
            self.suppress -= 1
        # 未知指令特例：G 列指令内容标记为「未知指令」，H 列仍保留原始 func_xx(args) 供字节级参考
        if no == 0x0016:
            display_text = '未知指令'
        self.emit(start, '07 %04X' % no, d[start:self.i],
                  get_instr_func('07%04X' % no) or ('函数调用 %s' % name), display_text, depth)
        return stmt_text

    def _parse_call_body(self, depth, i, no, name):
        """返回 (显示文本, 原始调用文本)：
        显示文本用于 F 列「指令内容」（含特殊语义还原），
        原始调用文本用于 G 列「语句还原」（始终是 func_xx(args) 形式）。"""
        d = self.d

        # eval 特例: [07][84 03] + 字符串 + FF
        if no == SCR_EVAL_FUNCNO and i < self.n and d[i] == 0x01:
            self.i = i
            txt = self.parse_simple(depth + 1)
            j = self.i
            if j < self.n and d[j] == 0xFF:
                j += 1
            self.i = j
            raw = 'eval(%s)' % txt
            # 指令内容(G列)把开头的语音标记 #XXXXXX 渲染为 XXXXXX.wav；
            # 语句还原(H列)仍保留原始 #XXXXXX，保证 eval("...") 可编译回 SSC
            display = re.sub(r'^("?)#([0-9A-Fa-f]{6})', r'\1\2.wav', txt)
            return display, raw

        na = self.inferred.get(no)

        if na == 0 or (na is None and i < self.n and d[i] == 0xFF):
            # 零参数：编译器补的 FF
            self.i = i + 1
            raw = '%s()' % name
            # 零参数函数的中文渲染特例（G 列指令内容；H 列仍保留 func_xx() 形式）
            if no == 0x0014:
                return '屏幕闪烁', raw
            if no == 0x0061:
                return '切换至世界地图模式', raw
            if no == 0x005F:
                return '播放OP动画', raw
            if no == 0x0066:
                return '播放ED动画', raw
            if no == 0x0053:
                return '停止画面震动', raw
            if no == 0x006B:
                return '暂停指令执行，等待鼠标点击再继续', raw
            return raw, raw

        if na is None:
            # 参数个数无法推断：只解析第一个参数，其余字节留给外层（与反汇编一致）
            self.i = i
            arg, i = self.parse_arg(i, depth + 1)
            if i < self.n and d[i] == 0xFF:
                i += 1
            self.i = i
            raw = '%s(%s)' % (name, arg)
            # 播放对话语音 特例：func_93("XXXXXX") → 播放 XXXXXX.wav 对话语音
            # 注：func_93 全脚本仅单次调用，参数个数无法推断(na is None)，
            # 走不到下方参数解析区，故特例必须放本分支内（与 0x005F 零参数分支同理）
            if no == 0x005D:
                wav = str(arg).strip('"').strip("'")
                return '播放 %s.wav 对话语音' % wav, raw
            return raw, raw

        # 参数个数已知：按推断出的个数精确切分
        args = []
        for k in range(na):
            loop_start = i
            self.i = i
            arg, i = self.parse_arg(i, depth + 1)
            args.append(arg)
            if i < self.n and d[i] == 0xFF:
                i += 1
            elif i == loop_start:
                break       # 无进展（非法字节），避免死循环
        self.i = i
        raw = '%s(%s)' % (name, ', '.join(args))
        # 播放BGM 特例：F 列显示「播放BGM{bgm_no}.WAV」，G 列仍保留 func_11(...)
        if no == 0x000B and len(args) >= 3:
            bgm_no = args[0]
            try:
                bgm_no = '%02d' % int(bgm_no)
            except (ValueError, TypeError):
                pass
            mode = '同步' if str(args[2]) == '1' else '异步'
            try:
                dur = int(args[1])
                if dur % 1000 == 0:
                    dur_str = '%d秒' % (dur // 1000)
                else:
                    dur_str = ('%f' % (dur / 1000.0)).rstrip('0').rstrip('.') + '秒'
            except (ValueError, TypeError):
                dur_str = str(args[1])
            return '%s执行%s内播放BGM%s.WAV' % (mode, dur_str, bgm_no), raw
        # 播放音效 特例：func_14(音效编号, 循环标志)
        # 第二参数为1 → 循环播放；为0（或其它）→ 正常播放。G 列仍保留 func_14(...)
        if no == 0x000E and args:
            se_no = args[0]
            try:
                se_no = '%03d' % int(se_no)
            except (ValueError, TypeError):
                pass
            loop = len(args) >= 2 and str(args[1]).strip() == '1'
            prefix = '循环播放' if loop else '正常播放'
            return '%s %s.wav 音效' % (prefix, se_no), raw
        # 停止播放音效 特例：func_15(音效编号) → 停止播放 {no}.wav 音效
        if no == 0x000F and args:
            se_no = args[0]
            try:
                se_no = '%03d' % int(se_no)
            except (ValueError, TypeError):
                pass
            return '停止播放 %s.wav 音效' % se_no, raw
        # 修改等级 特例：func_24(object序号, 等级)
        # → 修改 {角色名} 等级为{等级}（角色名从 object.dat 按序号查）
        if no == 0x0018 and len(args) >= 2:
            try:
                obj_idx = int(args[0])
            except (ValueError, TypeError):
                obj_idx = None
            char_name = get_char_name(obj_idx) if obj_idx is not None else str(args[0])
            return '修改 %s 等级为%s' % (char_name, args[1]), raw
        # 清出队伍 特例：func_25(object序号)
        # → 把 {角色名} 清理出队伍（角色名从 object.dat 按序号查）
        if no == 0x0019 and len(args) >= 1:
            try:
                obj_idx = int(args[0])
            except (ValueError, TypeError):
                obj_idx = None
            char_name = get_char_name(obj_idx) if obj_idx is not None else str(args[0])
            return '把 %s 清理出队伍' % char_name, raw
        # 初始化角色 特例：
        # func_26(角色编号, object序号, x, y, z, 方向)
        # → 初始化{角色编号}号角色 {object表名}，坐标（x，y，z），面向{方向}
        # 注意：x/y/z/方向在部分脚本（omake/randam/mapcheck）里是 func_10(N) 动态读 FLAG 取值，
        # 需经 _inline_func10 内联翻译为 N号FLAG；方向为字面数字时映射为朝向名，否则显示 N号FLAG。
        if no == 0x001A and len(args) >= 6:
            slot_no = args[0]
            try:
                obj_idx = int(args[1])
            except (ValueError, TypeError):
                obj_idx = None
            char_name = CHAR_NAMES[obj_idx] if obj_idx is not None and 0 <= obj_idx < len(CHAR_NAMES) else str(args[1])
            x, y, z = _inline_func10(args[2]), _inline_func10(args[3]), _inline_func10(args[4])
            dir_map = {0: '左下', 1: '左上', 2: '右上', 3: '右下'}
            try:
                direction = dir_map.get(int(args[5]), '?')
            except (ValueError, TypeError):
                direction = _inline_func10(args[5])
            text = '初始化%s号角色 %s，坐标（%s，%s，%s），面向%s' % (
                slot_no, char_name, x, y, z, direction)
            return text, raw
        # 角色移动 特例：func_40(char_idx, x, y, mode)
        # → {char_idx}号角色移动至坐标（{x}，{y}）
        if no == 0x0028 and len(args) >= 3:
            return '%s号角色移动至坐标（%s，%s）' % (args[0], args[1], args[2]), raw
        # 角色特殊移动 特例：func_41(char_idx, mode, x, y, ?, image_idx)
        # mode: 0=战场模式, 2=剧情模式（全脚本仅此两种取值）
        # 第5参数(索引4)作用不明确，不渲染；第6参数为图像编号
        # → {char}号角色以{剧情/战场}模式的{image}号图像，移动至坐标（{x}，{y}）
        if no == 0x0029 and len(args) >= 6:
            mode_map = {'0': '战场', '2': '剧情'}
            mode = mode_map.get(str(args[1]).strip(), '%s' % args[1])
            return '%s号角色以%s模式的%s号图像，移动至坐标（%s，%s）' % (
                args[0], mode, args[5], args[2], args[3]), raw
        # 角色移动 特例：func_42(char_idx, dx, dy)
        # → {char}号角色移动，X轴偏移{dx}，Y轴偏移{dy}
        # p2/p3 为相对当前位置的 X/Y 轴像素偏移，可正可负；全脚本 154 次、82 种组合
        if no == 0x002A and len(args) >= 3:
            return '%s号角色移动，X轴偏移%s，Y轴偏移%s' % (args[0], args[1], args[2]), raw
        # 角色特殊偏移移动 特例：func_43(char_idx, mode, dx, dy, image_idx)
        # → {char}号角色以{剧情/战场}模式的{image}号图像移动，X轴偏移{dx}，Y轴偏移{dy}
        # p2 模式同 func_41：0=战场、2=剧情（全脚本仅此两种）；全脚本 107 次、97 种组合
        if no == 0x002B and len(args) >= 5:
            mode_map = {'0': '战场', '2': '剧情'}
            mode = mode_map.get(str(args[1]).strip(), '%s' % args[1])
            return '%s号角色以%s模式的%s号图像移动，X轴偏移%s，Y轴偏移%s' % (
                args[0], mode, args[4], args[2], args[3]), raw
        # 表情气泡位置偏移 特例：func_57(char_idx, dx, dy)
        # → {char}号角色表情气泡位置偏移，X轴偏移{dx}，Y轴偏移{dy}
        # p2/p3 为表情气泡相对角色的 X/Y 轴像素偏移，可正可负（原样渲染，含负值如 -16/-32）；
        # 与表情气泡显示（func_46/0x002E、func_56/0x0038）配合，调整气泡相对角色头顶的位置。
        # 全脚本 22 次调用、9 种参数组合，参数恒为 3 个数字立即数
        if no == 0x0039 and len(args) >= 3:
            return '%s号角色表情气泡位置偏移，X轴偏移%s，Y轴偏移%s' % (args[0], args[1], args[2]), raw
        # 设置角色移动速度 特例：func_36(char_idx, speed)
        # → {char}号角色设置移动速度为{speed}倍
        if no == 0x0024 and len(args) >= 2:
            return '%s号角色设置移动速度为%s倍' % (args[0], args[1]), raw
        # 切换图像 特例：func_30/func_38/func_44(char_idx, image_idx)
        # 三个 opcode 功能相同：切换角色图像
        # image_idx 0~3 对应 4 个朝向，附加方向说明
        if no in (0x001E, 0x0026, 0x002C) and len(args) >= 2:
            dir_map = {0: '左下', 1: '左上', 2: '右上', 3: '右下'}
            try:
                img = int(args[1])
                if 0 <= img <= 3:
                    direction = dir_map.get(img, '?')
                    text = '%s号角色切换 %s号图像，面向%s' % (args[0], args[1], direction)
                else:
                    text = '%s号角色切换 %s号图像' % (args[0], args[1])
            except (ValueError, TypeError):
                text = '%s号角色切换 %s号图像' % (args[0], args[1])
            return text, raw
        # 角色特殊切换图像 特例：func_39(char_idx, mode, image_idx, direction)
        # → {char}号角色切换{剧情/战场}模式的{image}号图像，面向{方向}
        # p2=2 剧情模式、p2=0 战场模式（全脚本仅此两种）；p4 方向同 func_44：0左下/1左上/2右上/3右下
        # 全脚本 502 次调用、103 种参数组合，p1 角色号 0~24
        if no == 0x0027 and len(args) >= 4:
            dir_map = {0: '左下', 1: '左上', 2: '右上', 3: '右下'}
            mode_map = {0: '战场', 2: '剧情'}
            try:
                mode = mode_map.get(int(args[1]), '?')
            except (ValueError, TypeError):
                mode = '?'
            try:
                direction = dir_map.get(int(args[3]), '?')
            except (ValueError, TypeError):
                direction = '?'
            return '%s号角色切换%s模式的%s号图像，面向%s' % (args[0], mode, args[2], direction), raw
        # 角色特殊切换图像 特例：func_45(char_idx, mode, image_idx)
        # → {char}号角色切换{战场/战斗/剧情}模式的{image}号图像
        # p2 模式：0=战场、1=战斗、2=剧情（全脚本三种取值均出现）；与 func_39 同语义，
        #   区别在于 func_39 带方向参数会强制修正对应方向的动画，func_45 无方向参数、直接播放对应动画
        # 全脚本 61 次调用、36 种参数组合，参数全为数字立即数
        if no == 0x002D and len(args) >= 3:
            mode_map = {0: '战场', 1: '战斗', 2: '剧情'}
            try:
                mode = mode_map.get(int(args[1]), '?')
            except (ValueError, TypeError):
                mode = '?'
            return '%s号角色切换%s模式的%s号图像' % (args[0], mode, args[2]), raw
        # 角色进入战场 特例：func_31(char_idx, side)
        # 第二参数 side：0=我方、1=敌人、3=中立方（全脚本仅此三种取值）
        # → {char}号角色作为{我方/敌人/中立方}进入战场
        if no == 0x001F and len(args) >= 2:
            side_map = {'0': '我方', '1': '敌人', '3': '中立方'}
            side = side_map.get(str(args[1]).strip(), str(args[1]))
            return '%s号角色作为%s进入战场' % (args[0], side), raw
        # 角色不参与战斗 特例：func_32(char_idx, flag)
        # 第二参数恒为1（全脚本11次调用均为1），不渲染
        # → {char}号角色不参与战斗
        if no == 0x0020 and len(args) >= 1:
            return '%s号角色不参与战斗' % args[0], raw
        # 同步刷新图像 特例：func_49() → 同步执行使切换图像和转方向生效
        if no == 0x0031:
            return '同步执行使切换图像和转方向生效', raw
        # 异步刷新图像 特例：func_50() → 异步执行使切换图像和转方向生效
        if no == 0x0032:
            return '异步执行使切换图像和转方向生效', raw
        # 不显示影子 特例：func_34(char_idx, flag) → {char_idx}号角色 不显示影子
        if no == 0x0022 and len(args) >= 1:
            return '%s号角色 不显示影子' % args[0], raw
        # 切换显隐状态 特例：func_35(char_idx, visible)
        # 第二参数 visible：0=隐藏不见、1=正常显示（全脚本仅此两种取值）
        # → {char}号角色隐藏不见 / {char}号角色正常显示
        if no == 0x0023 and len(args) >= 2:
            vis_map = {'0': '隐藏不见', '1': '正常显示'}
            vis = vis_map.get(str(args[1]).strip(), str(args[1]))
            return '%s号角色%s' % (args[0], vis), raw
        # 渐变切换显隐状态 特例：func_48(char_idx, visible, duration)
        # 逻辑同 0x0023 func_35（切换显隐状态），区别在于多了时间过渡（p3 毫秒）与渐变效果
        # 第二参数 visible：0=隐藏不见、1=正常显示（与 func_35 一致）
        # → {char}号角色在{时长}内逐渐{隐藏不见/正常显示}
        # 示例 func_48(2, 0, 800) → 2号角色在0.8秒内逐渐隐藏不见；func_48(2, 1, 800) → 2号角色在0.8秒内逐渐正常显示
        # 全脚本 8 次调用 / 8 种组合，p2 目前恒为 0；p3 取值 500/800/10000（毫秒）
        if no == 0x0030 and len(args) >= 3:
            vis_map = {'0': '隐藏不见', '1': '正常显示'}
            vis = vis_map.get(str(args[1]).strip(), str(args[1]))
            try:
                dur = int(args[2])
                if dur % 1000 == 0:
                    dur_str = '%d秒' % (dur // 1000)
                else:
                    dur_str = ('%f' % (dur / 1000.0)).rstrip('0').rstrip('.') + '秒'
            except (ValueError, TypeError):
                dur_str = str(args[2])
            return '%s号角色在%s内逐渐%s' % (args[0], dur_str, vis), raw
        # 让画面变亮 特例：func_16(duration, sync) → {同步/异步}执行{时长}内让画面变亮
        if no == 0x0010 and len(args) >= 2:
            mode = '同步' if str(args[1]) == '1' else '异步'
            try:
                dur = int(args[0])
                dur_str = '%d秒' % (dur // 1000) if dur % 1000 == 0 else '%d毫秒' % dur
            except (ValueError, TypeError):
                dur_str = str(args[0])
            return '%s执行%s内让画面变亮' % (mode, dur_str), raw
        # 暂停 特例：func_7(duration) → 暂停{时长}
        if no == 0x0007 and len(args) >= 1:
            try:
                dur = int(args[0])
                dur_str = '%d秒' % (dur // 1000) if dur % 1000 == 0 else '%d毫秒' % dur
            except (ValueError, TypeError):
                dur_str = str(args[0])
            return '暂停%s' % dur_str, raw
        # 暂停(帧) 特例：func_8(frames) → 暂停{frames}帧（逻辑帧率约30fps：60帧=2秒、200帧≈6.7秒）；参数原样渲染
        if no == 0x0008 and len(args) >= 1:
            return '暂停%s帧' % args[0], raw
        # 让画面变黑 特例：func_17(duration, sync) → {同步/异步}执行{时长}内让画面变黑
        # 第二参数 1=同步，0=异步（与 func_16 一致）
        if no == 0x0011 and len(args) >= 2:
            mode = '同步' if str(args[1]) == '1' else '异步'
            try:
                dur = int(args[0])
                dur_str = '%d秒' % (dur // 1000) if dur % 1000 == 0 else '%d毫秒' % dur
            except (ValueError, TypeError):
                dur_str = str(args[0])
            return '%s执行%s内让画面变黑' % (mode, dur_str), raw
        # 让变白画面逐渐恢复 特例：func_18(duration, sync) → {同步/异步}执行{时长}内让变白画面逐渐恢复
        # 与 func_19（0x0013 让画面逐渐变白）配对使用；属 func_16/func_17（画面变亮/变黑）同一家族，
        # p1=时长（毫秒）、p2=1同步/0异步。全脚本 12 次调用 / 5 种组合，p1 取值 0/1000/3000/5000（均整数秒）
        if no == 0x0012 and len(args) >= 2:
            mode = '同步' if str(args[1]) == '1' else '异步'
            try:
                dur = int(args[0])
                dur_str = '%d秒' % (dur // 1000) if dur % 1000 == 0 else '%d毫秒' % dur
            except (ValueError, TypeError):
                dur_str = str(args[0])
            return '%s执行%s内让变白画面逐渐恢复' % (mode, dur_str), raw
        # 让画面逐渐变白 特例：func_19(duration, sync) → {同步/异步}执行{时长}内让画面逐渐变白
        # 与 func_18（0x0012 让变白画面逐渐恢复）配对使用；p1=时长（毫秒）、p2=1同步/0异步
        # 全脚本 12 次调用 / 6 种组合，p1 取值 0/1000/2000/3000/5000（均整数秒），p2 同步/异步各半
        if no == 0x0013 and len(args) >= 2:
            mode = '同步' if str(args[1]) == '1' else '异步'
            try:
                dur = int(args[0])
                dur_str = '%d秒' % (dur // 1000) if dur % 1000 == 0 else '%d毫秒' % dur
            except (ValueError, TypeError):
                dur_str = str(args[0])
            return '%s执行%s内让画面逐渐变白' % (mode, dur_str), raw
        # 显示CG 特例：func_84(cg_id, x, y, layer, duration, sync)
        # → {同步/异步}执行{时长}内显示{cg_id}号CG，位置（x，y，layer）
        if no == 0x0054 and len(args) >= 6:
            mode = '同步' if str(args[5]) == '1' else '异步'
            try:
                dur = int(args[4])
                dur_str = '%d秒' % (dur // 1000) if dur % 1000 == 0 else '%d毫秒' % dur
            except (ValueError, TypeError):
                dur_str = str(args[4])
            return '%s执行%s内显示%s号CG，位置（%s，%s，%s）' % (mode, dur_str, args[0], args[1], args[2], args[3]), raw
        # 显示CG 特例：func_85(cg_id, x, y, layer, duration, sync)
        # 参数与渲染格式同 func_84（显示CG）完全一致；区别在同步行为（见 README 说明区）。
        # 同步行为特殊：同步执行时会同时执行下一条指令，再等待时长结束后才继续执行下下条指令。
        if no == 0x0055 and len(args) >= 6:
            mode = '同步' if str(args[5]) == '1' else '异步'
            try:
                dur = int(args[4])
                dur_str = '%d秒' % (dur // 1000) if dur % 1000 == 0 else '%d毫秒' % dur
            except (ValueError, TypeError):
                dur_str = str(args[4])
            return '%s执行%s内显示%s号CG，位置（%s，%s，%s）' % (mode, dur_str, args[0], args[1], args[2], args[3]), raw
        # 显示长幅CG 特例：func_86(cg_id, x, y, scroll_x, remain_h, vp_w, vp_h, layer, duration)
        # → {时长}内显示{cg_id}号长幅CG，位置（x，y，layer），分辨率{vp_w}*{vp_h}，剩余高度{remain_h}，横向滚动偏移{scroll_x}
        # 无 sync 参数，故不加「同步/异步执行」前缀；remain_h = CG真实高度 − 480（纵向滚动行程），scroll_x 为源X偏移（wrap 环绕）
        if no == 0x0056 and len(args) >= 9:
            try:
                dur = int(args[8])
                dur_str = '%d秒' % (dur // 1000) if dur % 1000 == 0 else '%d毫秒' % dur
            except (ValueError, TypeError):
                dur_str = str(args[8])
            return '%s内显示%s号长幅CG，位置（%s，%s，%s），分辨率%s*%s，剩余高度%s，横向滚动偏移%s' % (
                dur_str, args[0], args[1], args[2], args[7], args[5], args[6], args[4], args[3]), raw
        # 移动CG 特例：func_89(cg_id, x, y, duration, sync)
        # → {同步/异步}执行{时长}内移动{cg_id}号CG，位置（x，y）
        if no == 0x0059 and len(args) >= 5:
            mode = '同步' if str(args[4]) == '1' else '异步'
            try:
                dur = int(args[3])
                if dur % 1000 == 0:
                    dur_str = '%d秒' % (dur // 1000)
                else:
                    dur_str = ('%f' % (dur / 1000.0)).rstrip('0').rstrip('.') + '秒'
            except (ValueError, TypeError):
                dur_str = str(args[3])
            return '%s执行%s内移动%s号CG，位置（%s，%s）' % (mode, dur_str, args[0], args[1], args[2]), raw
        # 调整CG亮度 特例：func_90(cg_id, brightness) → 调整{cg_id}号CG亮度为{brightness}
        # 两参数原样渲染（第二参数可为运行时变量，如 var_0005，配合逐帧 func_8(1) 实现亮度渐变）
        if no == 0x005A and len(args) >= 2:
            return '调整%s号CG亮度为%s' % (args[0], args[1]), raw
        # 长幅CG镜头移动 特例：func_91(cg_id, scroll_x, offset_y, duration)
        # → {时长}内镜头移动至{cg_id}号长幅CG顶部，横向滚动偏移{scroll_x}，高度偏移{offset_y}
        # 与 func_86（0x0056 显示长幅CG）严格 1:1 配对：同文件、同 CG 号、紧跟其后。
        # 全脚本 3 次调用 / 3 种组合（scene12/13/15 各 1 次，CG 号 22/23/31），
        # p2/p3 全脚本恒为 0，p4 取值 2000/3000（2/3 秒）
        if no == 0x005B and len(args) >= 4:
            try:
                dur = int(args[3])
                if dur % 1000 == 0:
                    dur_str = '%d秒' % (dur // 1000)
                else:
                    dur_str = ('%f' % (dur / 1000.0)).rstrip('0').rstrip('.') + '秒'
            except (ValueError, TypeError):
                dur_str = str(args[3])
            return '%s内镜头移动至%s号长幅CG顶部，横向滚动偏移%s，高度偏移%s' % (dur_str, args[0], args[1], args[2]), raw
        # 调整CG透明度 特例：func_92(cg_id, alpha) → 调整{cg_id}号CG透明度为{alpha}
        # 两参数原样渲染（alpha 全脚本恒为 128，约半透明；与 func_85 显示CG 配对使用）
        if no == 0x005C and len(args) >= 2:
            return '调整%s号CG透明度为%s' % (args[0], args[1]), raw
        # 关闭CG 特例：func_87(cg_id, duration, sync)
        # → {同步/异步}执行{时长}内关闭{cg_id}号CG
        if no == 0x0057 and len(args) >= 3:
            mode = '同步' if str(args[2]) == '1' else '异步'
            try:
                dur = int(args[1])
                if dur % 1000 == 0:
                    dur_str = '%d秒' % (dur // 1000)
                else:
                    dur_str = ('%f' % (dur / 1000.0)).rstrip('0').rstrip('.') + '秒'
            except (ValueError, TypeError):
                dur_str = str(args[1])
            return '%s执行%s内关闭%s号CG' % (mode, dur_str, args[0]), raw
        # 切换表情气泡 特例：func_56(char_idx, bubble_id, on)
        # → {char}号角色{显示/关闭}{bubble_id}号表情气泡
        if no == 0x0038 and len(args) >= 3:
            action = '显示' if str(args[2]) == '1' else '关闭'
            return '%s号角色%s%s号表情气泡' % (args[0], action, args[1]), raw
        # 显示表情气泡 特例：func_46(char_idx, bubble_id, on, auto_close)
        # → {char}号角色{显示/关闭}{bubble_id}号表情气泡[后自动关闭]
        # 渲染同 0x0038；唯一差异：当第3参数为1（显示）且第4参数为0时，末尾追加「后自动关闭」
        if no == 0x002E and len(args) >= 4:
            action = '显示' if str(args[2]) == '1' else '关闭'
            res = '%s号角色%s%s号表情气泡' % (args[0], action, args[1])
            if str(args[2]) == '1' and str(args[3]) == '0':
                res += '后自动关闭'
            return res, raw
        # 加载脚本 特例：func_0("name.scr") → 脚本名称
        if no == 0x0000 and len(args) >= 1:
            name = str(args[0]).strip('"').strip("'")
            return name, raw
        # 切换脚本 特例：func_2("name.scr") → 脚本名称（与 func_0 对齐渲染参数值；
        # func_2 切换执行流到目标场景脚本，调用后当前脚本立即 jmp 收尾，详见 README 区别说明）
        if no == 0x0002 and len(args) >= 1:
            name = str(args[0]).strip('"').strip("'")
            return name, raw
        # 设置商店物品 特例：func_101(menu_id, category) → 设置商店物品菜单为{menu_id}号第{category}类
        if no == 0x0065 and len(args) >= 2:
            return '设置商店物品菜单为%s号第%s类' % (args[0], args[1]), raw
        # 加载场景 特例：func_58(scene_id) → 加载{scene_id}号场景
        if no == 0x003A and len(args) >= 1:
            return '加载%s号场景' % args[0], raw
        # 播放释放魔法的语音 特例：func_94(object序号, magic索引) → 播放 {角色名} 释放 {魔法名} 的语音
        # p1 查 object.dat 角色名（0-based，get_char_name）；p2 查 magic.dat 魔法名（0-based 索引，
        # 注意 magic.xlsx 序号列为 1-based，func_94 的 p2 比其小 1，故直接用 MAGIC_NAMES[p2]，不做 ±1）
        if no == 0x005E and len(args) >= 2:
            try:
                obj_idx = int(args[0])
            except (ValueError, TypeError):
                obj_idx = None
            char_name = get_char_name(obj_idx) if obj_idx is not None else str(args[0])
            try:
                mg_idx = int(args[1])
            except (ValueError, TypeError):
                mg_idx = None
            magic_name = get_magic_name(mg_idx) if mg_idx is not None else str(args[1])
            return '播放 %s 释放 %s 的语音' % (char_name, magic_name), raw
        # 发射飞行道具 特例：func_103(道具号, 发射者, 目标, ?, ?, 图像号, ?) → {p2}号角色 向 {p3}号角色 发射 {p1}号飞行道具，飞行道具图像为{p6}号
        # 全脚本 11 次调用 11 种组合，p4/p5/p7 恒为 0；p2、p3 是角色出场编号，
        # p1（飞行道具编号）与 p6（图像编号）无名称数据表，均原样渲染。示例 func_103(3,9,8,0,0,39,0) → 9号角色 向 8号角色 发射 3号飞行道具，飞行道具图像为39号
        if no == 0x0067 and len(args) >= 6:
            return '%s号角色 向 %s号角色 发射 %s号飞行道具，飞行道具图像为%s号' % (args[1], args[2], args[0], args[5]), raw
        # 停止执行动作脚本 特例：func_53(角色出场编号) → {p1}号角色停止执行已编排的动作脚本序列
        # 全脚本 5 次调用 / 4 种组合，参数均为数字立即数
        if no == 0x0035 and len(args) >= 1:
            return '%s号角色停止执行已编排的动作脚本序列' % args[0], raw
        # 开始画面震动 特例：func_82(总次数, 震动幅度, 震动速度) → 开始画面震动，总次数{p1}，震动幅度{p2}，震动速度{p3}
        # 全脚本 7 次调用 / 3 种组合：(256,6,3)×5、(512,6,3)×1、(1024,6,3)×1；p2/p3 恒为 6/3，仅 p1 变化
        if no == 0x0052 and len(args) >= 3:
            return '开始画面震动，总次数%s，震动幅度%s，震动速度%s' % (args[0], args[1], args[2]), raw
        # 调整画面亮度 特例：func_21(brightness) → 调整画面亮度为{brightness}（参数原样渲染，含运行时变量如 var_0000）
        if no == 0x0015 and len(args) >= 1:
            return '调整画面亮度为%s' % args[0], raw
        # 关闭角色 特例：func_27(char_id) → 关闭{char_id}号角色，释放内存；char_id=-1 时关闭所有角色
        if no == 0x001B and len(args) >= 1:
            if str(args[0]) == '-1':
                return '关闭所有角色，释放内存', raw
            return '关闭%s号角色，释放内存' % args[0], raw
        # 关闭场景 特例：func_59() → 关闭场景，释放内存（完整HEX 073B00FF，无有效参数）
        if no == 0x003B:
            return '关闭场景，释放内存', raw
        # 切换战棋模式 特例：func_96(mode, ?) → 切换至战棋战斗模式
        # 全脚本 50 次调用参数恒为 (1, 0)，上下文均为加载 btl_XX 战斗脚本后进入战棋战斗，参数不渲染
        if no == 0x0060:
            return '切换至战棋战斗模式', raw
        # 设置角色 特例：func_28(char_idx, x, y, z, image_id) → 瞬移设置{char}号角色，坐标（x，y，z），{image}号图像
        # 全脚本 83 次调用、82 种参数组合，参数恒为 5 个：角色号、x、y、z、图像号；用于剧情过场中瞬移并设置角色立绘
        if no == 0x001C and len(args) >= 5:
            return '瞬移设置%s号角色，坐标（%s，%s，%s），%s号图像' % (args[0], args[1], args[2], args[3], args[4]), raw
        # 角色偏移（疑似）特例：func_29(char_idx, offset) → （疑似）{char}号角色作出未知标准的{offset}数值偏移
        # 全脚本仅 scene01 @0x0D56 调用 1 次 func_29(2, 56)；实测改小角色消失、改大角色下移，疑为角色立绘层级偏移，标准未定
        if no == 0x001D and len(args) >= 2:
            return '（疑似）%s号角色作出未知标准的%s数值偏移' % (args[0], args[1]), raw
        # func_1 特例：结束当前脚本，返回上一级脚本
        # 全脚本 20 次调用，原始字节恒为 070100FF（渲染为 func_1()），无变化参数，固定串渲染
        if no == 0x0001:
            return '结束当前脚本，返回上一级脚本', raw
        # 调整镜头中心 特例：func_61(x, y) / func_62(x, y) → 调整镜头中心坐标（x，y）
        # 07 003D 与 07 003E 逻辑相同，疑似同一作用的指令，合并渲染
        if no in (0x003D, 0x003E) and len(args) >= 2:
            return '调整镜头中心坐标（%s，%s）' % (args[0], args[1]), raw
        # 镜头移动 特例：func_63(x, y, duration) → {时长}内移动镜头中心至坐标（x，y）
        # 与 func_61/func_62（0x003D/0x003E 调整镜头中心，无时长、瞬时）同属镜头家族，
        # 区别在于 func_63 多一个时长参数（p3，毫秒），在指定时长内平滑移动镜头中心到目标坐标。
        # 全脚本 17 次调用 / 15 种组合，p3 恒为 1000（1 秒）；p1/p2 为目标坐标（p1 取值 19~40、p2 取值 52~80）
        if no == 0x003F and len(args) >= 3:
            try:
                dur = int(args[2])
                if dur % 1000 == 0:
                    dur_str = '%d秒' % (dur // 1000)
                else:
                    dur_str = ('%f' % (dur / 1000.0)).rstrip('0').rstrip('.') + '秒'
            except (ValueError, TypeError):
                dur_str = str(args[2])
            return '%s内移动镜头中心至坐标（%s，%s）' % (dur_str, args[0], args[1]), raw
        # 等待角色行动结束 特例：func_52(char_idx) → 等待{char}号角色行动结束
        # 全脚本 106 次调用、10 种参数组合，参数恒为 1 个（角色号 0~15）
        # 通常紧跟异步刷新（07 0032）之后，等待刚切图/移动的角色行动播放完毕再放行后续语句
        if no == 0x0034 and len(args) >= 1:
            return '等待%s号角色行动结束' % args[0], raw
        # 未知指令 特例：func_66() → 未知指令（语义未确证，推测详见 README「战斗初始化（疑似空操作）」）
        if no == 0x0042:
            return '未知指令', raw
        # 加载区域地图 特例：func_99(area_idx) → 加载{area_idx}号区域地图
        # 全脚本 11 次 / 8 文件（area00~area07），参数恒 1 个（区域号 0~10）
        if no == 0x0063 and len(args) >= 1:
            return '加载%s号区域地图' % args[0], raw
        # 显示胜利条件 特例：func_64(cond_id) → 显示{cond_id}号胜利条件的图示
        # 第一参数为胜利条件编号（取值 0~41、75，及运行时变量 var_0002），原样渲染
        if no == 0x0040 and len(args) >= 1:
            return '显示%s号胜利条件的图示' % args[0], raw
        # 设置战场胜利/失败条件 特例：func_65(cond_type, sub_type, arg3, arg4)
        # p1=1 胜利条件 / p1=2 失败条件；p2 为子类型
        # G 列统一加前缀：p1=1 →「设置战场胜利条件 」，p1=2 →「设置战场失败条件 」
        # p3 编号空间严格区分：(1,1)(1,7)(2,1) 查 object.dat 角色名；(1,3)(1,6) 为战场角色号直接显示；
        # (1,2)(1,5)(1,8)(2,2)(2,5) 不查；p4 仅 (1,3) 为命中次数，其余子类型不渲染（含暂不明确的 (1,2)(2,1)）
        if no == 0x0041 and len(args) >= 4:
            p1, p2, p3, p4 = args[0], args[1], args[2], args[3]
            def _obj_name(val):
                try:
                    return get_char_name(int(val))
                except (ValueError, TypeError):
                    return str(val)
            prefix = '设置战场胜利条件 ' if p1 == '1' else ('设置战场失败条件 ' if p1 == '2' else '')
            res = None
            if p1 == '1':
                if p2 == '1':
                    res = '击倒 %s' % _obj_name(p3)
                elif p2 == '2':
                    res = '击倒所有敌人'
                elif p2 == '3':
                    res = '对 %s号角色 攻击命中 %s次' % (p3, p4)
                elif p2 == '5':
                    res = '到达目的地'
                elif p2 == '6':
                    res = '使用 海伊特之剑 命中 %s号角色' % p3
                elif p2 == '7':
                    res = '击倒除 %s 外的其他敌人' % _obj_name(p3)
                elif p2 == '8':
                    res = '无效胜利条件，角色 %s？？？' % p3
            elif p1 == '2':
                if p2 == '2':
                    res = '全员无法战斗'
                elif p2 == '1':
                    res = '%s 无法战斗' % _obj_name(p3)
                elif p2 == '5':
                    res = '%s秒后 时间结束失败' % p3
            if res is not None:
                return prefix + res, raw
        # 布置战场敌人 特例：func_67(param) → 根据参数布置战场敌人
        # 主要用于随机战场（randam）开场一闪而过的战场敌人配置；参数为 0 时清空不显示任何战场敌人，
        # 后续进入战斗时仍会根据 BTL 脚本指令正常加载敌人。全脚本 2 次调用均在 randam（参数 var_0005 或 0）
        if no == 0x0043:
            return '根据参数布置战场敌人', raw
        # 配置战场敌人 特例：func_68(char, obj_idx, x, y, ?, dir)
        # → {char}号敌人 {名字} 配置坐标（x，y），面向{方向}
        # 方向映射同 func_26：0=左下、1=左上、2=右上、3=右下；第5参数恒为0不渲染
        if no == 0x0044 and len(args) >= 6:
            try:
                obj_idx = int(args[1])
            except (ValueError, TypeError):
                obj_idx = None
            char_name = get_char_name(obj_idx) if obj_idx is not None else str(args[1])
            try:
                direction = {0: '左下', 1: '左上', 2: '右上', 3: '右下'}.get(int(args[5]), '?')
            except (ValueError, TypeError):
                direction = '?'
            return '%s号敌人 %s 配置坐标（%s，%s），面向%s' % (
                args[0], char_name, args[2], args[3], direction), raw
        # 修改敌人等级 特例：func_69(enemy_idx, level)
        # → {enemy}号敌人修改等级为{level}级（全脚本均2参数，第1参敌人号0~22，第2参等级2~50）
        if no == 0x0045 and len(args) >= 2:
            return '%s号敌人修改等级为%s级' % (args[0], args[1]), raw
        # 修改敌人血量 特例：func_70(enemy_idx, hp_cur, hp_max)
        # → {enemy}号敌人修改血量{hp_cur}/{hp_max}（全脚本均3参数，第2参当前血量<=第3参最大血量）
        if no == 0x0046 and len(args) >= 3:
            return '%s号敌人修改血量%s/%s' % (args[0], args[1], args[2]), raw
        # 修改敌人元素值 特例：func_71(enemy_idx, green, blue, red, yellow)
        # → {enemy}号敌人修改元素值（绿{green}、蓝{blue}、红{red}、黄{yellow}）
        # 全脚本均5参数，后4个值为敌人持有的元素可用数量（范围0~99，非元素抗性）；注意参数顺序为 绿蓝红黄
        if no == 0x0047 and len(args) >= 5:
            return '%s号敌人修改元素值（绿%s、蓝%s、红%s、黄%s）' % (
                args[0], args[1], args[2], args[3], args[4]), raw
        # 修改敌人攻击力（疑似）特例：func_72(enemy_idx, atk) → （疑似）{enemy}号敌人修改攻击力{atk}
        if no == 0x0048 and len(args) >= 2:
            return '（疑似）%s号敌人修改攻击力%s' % (args[0], args[1]), raw
        # 修改敌人防御力（疑似）特例：func_73(enemy_idx, def_) → （疑似）{enemy}号敌人修改防御力{def}
        if no == 0x0049 and len(args) >= 2:
            return '（疑似）%s号敌人修改防御力%s' % (args[0], args[1]), raw
        # 修改敌人基础能力值（疑似）特例：func_74(enemy_idx, STR, CON, DEX, INT, LUK, MOV)
        # → （疑似）{enemy}号敌人修改基础能力值（STR为..、CON为..、DEX为..、INT为..、LUK为..、MOV为..）
        if no == 0x004A and len(args) >= 7:
            return '（疑似）%s号敌人修改基础能力值（STR为%s、CON为%s、DEX为%s、INT为%s、LUK为%s、MOV为%s）' % (
                args[0], args[1], args[2], args[3], args[4], args[5], args[6]), raw
        # 修改敌人元素能力值（疑似）特例：func_75(enemy_idx, green, blue, red, yellow)
        # → （疑似）{enemy}号敌人修改元素能力值（绿..、蓝..、红..、黄..）；元素顺序同 func_71（绿蓝红黄）
        # 注意：非百分比抗性，而是与 func_74(物理六维) 平行的元素四维基础能力值（0~308，308为封顶）
        if no == 0x004B and len(args) >= 5:
            return '（疑似）%s号敌人修改元素能力值（绿%s、蓝%s、红%s、黄%s）' % (
                args[0], args[1], args[2], args[3], args[4]), raw
        # 配置敌人可盗取道具 特例：func_76(enemy_idx, item_idx)
        # → {enemy}号敌人配置可盗取道具 {道具名}
        # 道具名从 item.dat 按第2参数查，0-based（参数值直接当索引）；
        # 注意：这与 func_79（设置宝箱）的 1-based 基准不同（已实测 func_76(0,264)=火龍頭飾=ITEM_NAMES[264]）
        if no == 0x004C and len(args) >= 2:
            try:
                item_idx = int(args[1])
            except (ValueError, TypeError):
                item_idx = None
            if item_idx is not None and 0 <= item_idx < len(ITEM_NAMES) and ITEM_NAMES[item_idx]:
                item_name = sanitize_text(ITEM_NAMES[item_idx])
            elif item_idx is not None:
                item_name = '道具%d' % item_idx
            else:
                item_name = str(args[1])
            return '%s号敌人配置可盗取道具 %s' % (args[0], item_name), raw
        # 设置敌人为增援类型 特例：func_77(enemy_idx, wave_idx, threshold)
        # → 设置{enemy_idx}号敌人为第{wave_idx}批增援，在战场敌人数少于等于{threshold}时出现
        # p1=敌人编号（0-based，与 func_76/func_78 一致）；p2=增援批次（第N批）；
        # p3=出现阈值（战场存活敌人数 ≤ 该值时，本批增援出场）；同一 btl 战场内 p3 恒定（每场一个固定阈值）
        # 全脚本 48 次调用 / 37 种组合：btl_15(9)、btl_21(9)、btl_38(15)、btl_39(9)、btl_57/62/66(各2)
        if no == 0x004D and len(args) >= 3:
            return '设置%s号敌人为第%s批增援，在战场敌人数少于等于%s时出现' % (
                args[0], args[1], args[2]), raw
        # 设置敌人超回复状态 特例：func_78(enemy_idx, flag)
        # → 设置{enemy_idx}号敌人为超回复状态
        # p1=敌人编号（0-based，与 func_76 一致），p2 固定为 1（改为 0 指令失效，用户实测确认），故 p2 不渲染
        # 全脚本 5 次调用 / 1 种组合（scene14×2、scene17×1、scene18×2），参数恒为 func_78(0, 1)
        if no == 0x004E and len(args) >= 2:
            return '设置%s号敌人为超回复状态' % args[0], raw
        # 设置宝箱 特例：func_79(arg0, x, y, img_no, flag, item_idx)
        # → 设置{img_no}号图像宝箱 {道具名}，坐标（x，y），对应{flag}号FLAG
        # 参数：arg0恒0(暂不渲染)、x/y=坐标、img_no=宝箱图片标号、flag=对应N号FLAG(存档防重复领取)、item_idx=道具序号1-based
        # 已实测：func_79(0,24,54,0,84,242)=设置0号图像宝箱 米諾斯甲冑，坐标（24，54），对应84号FLAG
        if no == 0x004F and len(args) >= 6:
            try:
                item_idx = int(args[-1])
            except (ValueError, TypeError):
                item_idx = None
            item_name = get_item_name(item_idx) if item_idx is not None else str(args[-1])
            return '设置%s号图像宝箱 %s，坐标（%s，%s），对应%s号FLAG' % (
                args[3], item_name, args[1], args[2], args[4]), raw
        # 未知指令 特例：func_80(p1) → 未知指令（全脚本仅 area00 出现2次，参数恒为0；
        # 实测参数改大数值游戏报错退出、改小数值画面无可见变化，语义暂未明）
        if no == 0x0050:
            return '未知指令', raw
        # 打开宝箱 特例：func_81(0) → 打开宝箱并获取道具（与 func_79 设置宝箱 1:1 配对，全脚本68次参数恒0）
        if no == 0x0051:
            return '打开宝箱并获取道具', raw
        # 弹出存档菜单 特例：func_104() → 弹出存档菜单以供存档
        if no == 0x0068:
            return '弹出存档菜单以供存档', raw
        # OMAKE赋值 特例：func_105(flag_id, value)
        # → 赋予 OMAKE专用{flag_id}号FLAG 的值为 {value}（仅 area00 出现，全脚本8次 p2 恒为1）
        if no == 0x0069 and len(args) >= 2:
            return '赋予 OMAKE专用%s号FLAG 的值为 %s' % (args[0], args[1]), raw
        # 停止播放BGM 特例：func_12(duration, sync)
        # → {同步/异步}执行停止播放BGM并暂停{时长}
        if no == 0x000C and len(args) >= 2:
            mode = '同步' if str(args[1]) == '1' else '异步'
            try:
                dur = int(args[0])
                if dur % 1000 == 0:
                    dur_str = '%d秒' % (dur // 1000)
                else:
                    dur_str = ('%f' % (dur / 1000.0)).rstrip('0').rstrip('.') + '秒'
            except (ValueError, TypeError):
                dur_str = str(args[0])
            return '%s执行%s内停止播放BGM' % (mode, dur_str), raw
        # 角色停留原地 特例：func_37(char_idx, duration)
        # → {char}号角色停留原地{时长}
        if no == 0x0025 and len(args) >= 2:
            try:
                dur = int(args[1])
                if dur % 1000 == 0:
                    dur_str = '%d秒' % (dur // 1000)
                else:
                    dur_str = ('%f' % (dur / 1000.0)).rstrip('0').rstrip('.') + '秒'
            except (ValueError, TypeError):
                dur_str = str(args[1])
            return '%s号角色停留原地%s' % (args[0], dur_str), raw
        # 写 FLAG 特例：func_9(flag_idx, value) = 赋予 flag_idx 号 FLAG 的值为 value
        # func_9 是通用 FLAG 写函数，第一参即 FLAG 编号（与 func_10 读同一编号空间）；
        # 编号语义来自游戏协议。脚本全集内 0 号=章节、1 号=章节分段、7 号=地图配置、
        # 9 号=地图EVENT标记地点（零反例），故对这些编号追加语义注释（统一加「当前」前缀）。
        if no == 0x0009 and len(args) >= 2:
            idx = str(args[0]).strip()
            base = '赋予 %s号FLAG 的值为 %s' % (args[0], args[1])
            if idx in SCR_FLAG_READ_SEM:
                base += '（当前%s为%s）' % (SCR_FLAG_READ_SEM[idx], args[1])
            return base, raw
        # 读 FLAG 特例：func_10(flag_idx) = 获取 flag_idx 号 FLAG 的值（裸调用）
        # 与 func_9 写同一编号空间；0 号=章节、1 号=分段、7 号=地图配置、9 号=地图EVENT标记地点（零反例），
        # 追加语义注释（统一加「当前」前缀），其余编号保持纯编号渲染。赋值形式 var_X = func_10(N) 见 parse_expr_stmt。
        if no == 0x000A and len(args) >= 1:
            base = '获取 %s号FLAG 的值' % args[0]
            anno = _flag_anno(args[0])
            if anno is not None:
                base += anno
            return base, raw
        return raw, raw

    # ---- 单个参数表达式：停在参数终结 FF 上 ----
    def parse_arg(self, i, depth):
        parts = []
        while i < self.n:
            b = self.d[i]
            if b == 0xFF:
                return ' '.join(parts), i
            if b == 0x08:
                op = self.d[i + 1] if i + 1 < self.n else 0
                sym = SCR_OPS[op] if op < len(SCR_OPS) else 'op%02X' % op
                self.emit(i, '08 %02X' % op, self.d[i:i + 2], '运算符', sym, depth)
                parts.append(sym)
                i += 2
                continue
            if b == 0x07:
                self.i = i
                parts.append(self.parse_call(depth))
                i = self.i
                # 嵌套调用已消费自己的参数终结 FF，该 FF 同时是外层参数的终结符；
                # 除非紧跟运算符（属同一表达式），否则本参数到此结束
                if i < self.n and self.d[i] == 0x08:
                    continue
                break
            if b in SCR_SIMPLE_ELEMS or b == 0x01:
                self.i = i
                parts.append(self.parse_simple(depth))
                i = self.i
                continue
            break
        return ' '.join(parts), i


def extract_instructions_v3(filepath, inferred=None):
    """元素级解析（v3）：完整HEX 列 = 原文件逐字节镜像，同时给出真实语义"""
    data = open(filepath, 'rb').read()
    p = ScrParser(data, inferred).parse()
    rows = p.rows

    # 为 if(02 0F) / while(02 12) 插入虚拟的 } 闭合行
    # target 字段就是块结束的偏移量，在 offset==target 的行前插入 }
    insertions = []   # (block_head_idx, insert_before_index, target_offset)
    for idx, r in enumerate(rows):
        if r['opcode_str'] in ('02 0F', '02 12'):
            m = re.search(r'0x([0-9A-Fa-f]+)', r.get('text', ''))
            if m:
                target = int(m.group(1), 16)
                for j in range(idx + 1, len(rows)):
                    if rows[j]['offset'] >= target:
                        insertions.append((idx, j, target))
                        break

    # 按插入位置 j 降序插入（位置靠后的先插），避免先插的行把后续 j 顶偏；
    # 同一 j 按块头 idx 升序（外层块先插），使内层 } 显示在前。
    # 注意：不能用 reversed(insertions)（逆扫描序）——当块头在前、target 很远
    # （如 while 的出口在文件末尾）时，逆扫描序会让该块最后才插入，此时其 j 已
    # 被中间插入的其它 } 顶偏，导致 } 被放到错误位置（缩进与块结构错乱）。
    insertions.sort(key=lambda x: (-x[1], x[0]))
    for idx, j, target in insertions:
        rows.insert(j, {
            'offset': target,
            'opcode_str': '}',
            'hex': '',
            'func': '块结束',
            'text': '',
            'raw': b'',
            'depth': 0,
            'stmt': '}',
            'virtual': True,
        })

    # 硬校验：行字节切片必须连续、无空洞、完整覆盖原文件（虚拟行无字节，跳过）
    expect = 0
    for r in rows:
        if r.get('virtual'):
            continue
        assert r['offset'] == expect, \
            '覆盖断裂: 行 offset=0x%04X 期望 0x%04X' % (r['offset'], expect)
        expect += len(r['raw'])
    assert expect == len(data), '覆盖不全: %d/%d' % (expect, len(data))

    # 根据 if(02 0F)/while(02 12) 块结构计算每行缩进层级
    level = 0
    for r in rows:
        op = r['opcode_str']
        if r.get('virtual'):          # } 闭合行：先退一级，自身在块外层
            level = max(0, level - 1)
            r['indent'] = level
        elif op in ('02 0F', '02 12'):  # if/while 头：当前级，后续行缩进
            r['indent'] = level
            level += 1
        else:
            r['indent'] = level

    for k, r in enumerate(rows):
        r['index'] = k + 1
    return None, rows


def export_scr_excel(header_data, instructions, outpath, sheet_name):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name[:31]

    col_titles = ['序号', 'Offset', 'Offset(10进制)', '指令码', '完整HEX', '指令作用', '指令内容(Big5)', '语句还原(SSC)']
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_font = Font(name='Microsoft YaHei', size=10, bold=True, color='FFFFFF')
    cell_font = Font(name='Consolas', size=9)
    text_font = Font(name='Microsoft YaHei', size=9)
    func_font = Font(name='Microsoft YaHei', size=9)
    header_row_fill = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
    # 每个层级块的头部行 / 结束 FF 行用不同颜色（按 depth 循环取色）
    block_head_colors = ['BDD7EE', 'C6E0B4', 'FFE699', 'F8CBAD', 'D9C3E8', 'B7DEE8', 'F4B6C2']
    block_tail_colors = ['DEEBF7', 'E2EFDA', 'FFF2CC', 'FCE4D6', 'EDE7F6', 'DAEEF3', 'FBDDE2']
    block_head_fills = [PatternFill(start_color=c, end_color=c, fill_type='solid') for c in block_head_colors]
    block_tail_fills = [PatternFill(start_color=c, end_color=c, fill_type='solid') for c in block_tail_colors]
    # 02 13 跳转目标行的橙色背景
    jmp_target_fill = PatternFill(start_color='FFC000', end_color='FFC000', fill_type='solid')
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9'),
    )

    for col, h in enumerate(col_titles, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border

    row_idx = 2
    if header_data:
        ws.cell(row=row_idx, column=1, value='HDR').font = cell_font
        ws.cell(row=row_idx, column=2, value='0x0000').font = cell_font
        ws.cell(row=row_idx, column=3, value=0).font = cell_font
        ws.cell(row=row_idx, column=4, value='(头部)').font = cell_font
        ws.cell(row=row_idx, column=5, value=header_data.hex().upper()).font = cell_font
        ws.cell(row=row_idx, column=6, value='文件头(待分析)').font = func_font
        ws.cell(row=row_idx, column=7, value='').font = text_font
        ws.cell(row=row_idx, column=8, value='').font = text_font
        for col in range(1, 9):
            ws.cell(row=row_idx, column=col).border = thin_border
            ws.cell(row=row_idx, column=col).fill = header_row_fill
            ws.cell(row=row_idx, column=col).alignment = Alignment(
                horizontal='left' if col >= 4 else 'center',
                vertical='center',
                wrap_text=(col == 5 or col == 7 or col == 8),
            )
        row_idx += 1

    # 标记块头部行：紧随其后的指令缩进更深，说明本条是某层级的块开始
    for i, ins in enumerate(instructions):
        ins['is_block_head'] = (
            i + 1 < len(instructions)
            and instructions[i + 1].get('depth', 0) == ins.get('depth', 0) + 1
        )

    # 收集所有 02 13 跳转指令的目标 offset，用于橙色高亮目标行
    jmp_targets = set()
    for ins in instructions:
        if ins.get('opcode_str') == '02 13':
            m = re.search(r'0x([0-9A-Fa-f]+)', ins.get('text', ''))
            if m:
                jmp_targets.add(int(m.group(1), 16))

    for ins in instructions:
        depth = ins.get('depth', 0)
        ws.cell(row=row_idx, column=1, value=ins['index']).font = cell_font
        # 虚拟 } 行不标记 offset
        if ins.get('virtual'):
            ws.cell(row=row_idx, column=2, value='').font = cell_font
            ws.cell(row=row_idx, column=3, value='').font = cell_font
        else:
            ws.cell(row=row_idx, column=2, value=f'0x{ins["offset"]:04X}').font = cell_font
            ws.cell(row=row_idx, column=3, value=ins['offset']).font = cell_font
        # 指令码列：按块层级缩进；DECL 行额外多缩进一格
        indent = ins.get('indent', 0)
        op_val = ins['opcode_str']
        if op_val == 'DECL':
            op_val = '　' + op_val
        op_val = '　' * indent + op_val
        op_cell = ws.cell(row=row_idx, column=4, value=op_val)
        op_cell.font = cell_font
        ws.cell(row=row_idx, column=5, value=ins['hex']).font = cell_font
        ws.cell(row=row_idx, column=6, value=ins['func']).font = func_font
        ws.cell(row=row_idx, column=7, value=ins['text']).font = text_font
        stmt = ins.get('stmt', '')
        if stmt:
            stmt = '　' * indent + stmt
        ws.cell(row=row_idx, column=8, value=stmt).font = text_font
        is_jmp_target = ins['offset'] in jmp_targets and not ins.get('virtual')
        for col in range(1, 9):
            cell = ws.cell(row=row_idx, column=col)
            cell.border = thin_border
            cell.alignment = Alignment(
                horizontal='left' if col >= 4 else 'center',
                vertical='center',
                wrap_text=(col == 5 or col == 7 or col == 8),
            )
            # 若是 02 13 跳转的目标行，整行背景标橙色（覆盖块头/尾着色）
            if is_jmp_target:
                cell.fill = jmp_target_fill
        row_idx += 1

    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 14
    ws.column_dimensions['D'].width = 12
    ws.column_dimensions['E'].width = 40
    ws.column_dimensions['F'].width = 24
    ws.column_dimensions['G'].width = 46
    ws.column_dimensions['H'].width = 80
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:H{row_idx - 1}'

    wb.save(outpath)


# ============================================================
# 主入口
# ============================================================
def main():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    out_root = os.path.join(base_dir, 'OUTPUT')

    print('=' * 60)
    print('     Farland Symphony 游戏资源导出工具')
    print('=' * 60)
    print()

    # 非交互模式：命令行传入游戏目录（如 python game_parser.py D:\FSYM），供自动重跑使用；
    # 未传参时保持原有交互提示，不影响手动用法。
    interactive = len(sys.argv) <= 1
    if interactive:
        game_dir = input('请输入游戏目录路径: ').strip().strip('"').strip("'")
    else:
        game_dir = sys.argv[1].strip().strip('"').strip("'")

    if not os.path.isdir(game_dir):
        print(f'\n错误: 目录不存在 - {game_dir}')
        if interactive:
            input('按回车键退出...')
        return

    # ---- Data\object.dat ----
    dat_path = os.path.join(game_dir, 'Data', 'object.dat')
    dat_out_dir = os.path.join(out_root, 'Data')

    print()
    print('-' * 60)
    print(' [1/7] 解析 Data\\object.dat')
    print('-' * 60)

    if os.path.isfile(dat_path):
        if not os.path.exists(dat_out_dir):
            os.makedirs(dat_out_dir)
        blocks = parse_dat_file(dat_path)
        # 填充角色名列表（供 SCR 中 func_26 初始化角色等指令查表）
        global CHAR_NAMES
        CHAR_NAMES = [b.name_b for b in blocks]
        dat_out = os.path.join(dat_out_dir, 'object.xlsx')
        try:
            export_dat_excel(blocks, dat_out, use_hex=True)
            print(f'  输入: {dat_path}')
            print(f'  输出: {dat_out}')
            print(f'  角色块: {len(blocks)} 个')
        except PermissionError:
            print(f'  [跳过] 文件被占用: {dat_out}')
    else:
        print(f'  未找到: {dat_path} (跳过)')

    # ---- Data\item.dat ----
    item_path = os.path.join(game_dir, 'Data', 'item.dat')

    print()
    print('-' * 60)
    print(' [2/7] 解析 Data\\item.dat')
    print('-' * 60)

    if os.path.isfile(item_path):
        if not os.path.exists(dat_out_dir):
            os.makedirs(dat_out_dir)
        item_blocks = parse_item_file(item_path)
        item_out = os.path.join(dat_out_dir, 'item.xlsx')
        try:
            export_item_excel(item_blocks, item_out, use_hex=True)
            print(f'  输入: {item_path}')
            print(f'  输出: {item_out}')
            print(f'  道具数: {len(item_blocks)} 个')
        except PermissionError:
            print(f'  [跳过] 文件被占用: {item_out}')
    else:
        print(f'  未找到: {item_path} (跳过)')

    # ---- Data\magic.dat ----
    magic_path = os.path.join(game_dir, 'Data', 'magic.dat')

    print()
    print('-' * 60)
    print(' [3/7] 解析 Data\\magic.dat')
    print('-' * 60)

    if os.path.isfile(magic_path):
        if not os.path.exists(dat_out_dir):
            os.makedirs(dat_out_dir)
        magic_blocks = parse_magic_file(magic_path)
        magic_out = os.path.join(dat_out_dir, 'magic.xlsx')
        try:
            export_magic_excel(magic_blocks, magic_out)
            print(f'  输入: {magic_path}')
            print(f'  输出: {magic_out}')
            print(f'  魔法数: {len(magic_blocks)} 个')
        except PermissionError:
            print(f'  [跳过] 文件被占用: {magic_out}')
    else:
        print(f'  未找到: {magic_path} (跳过)')

    # ---- Data\tech.dat ----
    tech_path = os.path.join(game_dir, 'Data', 'tech.dat')

    print()
    print('-' * 60)
    print(' [4/7] 解析 Data\\tech.dat')
    print('-' * 60)

    if os.path.isfile(tech_path):
        if not os.path.exists(dat_out_dir):
            os.makedirs(dat_out_dir)
        tech_blocks = parse_tech_file(tech_path)
        tech_out = os.path.join(dat_out_dir, 'tech.xlsx')
        try:
            export_tech_excel(tech_blocks, tech_out)
            print(f'  输入: {tech_path}')
            print(f'  输出: {tech_out}')
            print(f'  特技数: {len(tech_blocks)} 个')
        except PermissionError:
            print(f'  [跳过] 文件被占用: {tech_out}')
    else:
        print(f'  未找到: {tech_path} (跳过)')

    # ---- Data\acq_mgc.dat ----
    acq_mgc_path = os.path.join(game_dir, 'Data', 'acq_mgc.dat')

    print()
    print('-' * 60)
    print(' [5/7] 解析 Data\\acq_mgc.dat')
    print('-' * 60)

    if os.path.isfile(acq_mgc_path):
        if not os.path.exists(dat_out_dir):
            os.makedirs(dat_out_dir)
        acq_mgc_records = parse_acq_mgc_file(acq_mgc_path)
        # 加载角色名和魔法名
        load_char_names(dat_path)
        load_magic_names(magic_path)
        acq_mgc_out = os.path.join(dat_out_dir, 'acq_mgc.xlsx')
        try:
            export_acq_mgc_excel(acq_mgc_records, acq_mgc_out, CHAR_NAMES, MAGIC_NAMES)
            print(f'  输入: {acq_mgc_path}')
            print(f'  输出: {acq_mgc_out}')
            print(f'  记录数: {len(acq_mgc_records)} 条')
        except PermissionError:
            print(f'  [跳过] 文件被占用: {acq_mgc_out}')
    else:
        print(f'  未找到: {acq_mgc_path} (跳过)')

    # ---- Data\acq_tech.dat ----
    acq_tech_path = os.path.join(game_dir, 'Data', 'acq_tech.dat')

    print()
    print('-' * 60)
    print(' [6/7] 解析 Data\\acq_tech.dat')
    print('-' * 60)

    if os.path.isfile(acq_tech_path):
        if not os.path.exists(dat_out_dir):
            os.makedirs(dat_out_dir)
        acq_tech_records = parse_acq_tech_file(acq_tech_path)
        # 加载角色名和特技描述
        load_char_names(dat_path)
        tech_blocks = parse_tech_file(tech_path) if os.path.isfile(tech_path) else []
        tech_descs = [b.desc for b in tech_blocks]
        acq_tech_out = os.path.join(dat_out_dir, 'acq_tech.xlsx')
        try:
            export_acq_tech_excel(acq_tech_records, acq_tech_out, CHAR_NAMES, tech_descs)
            print(f'  输入: {acq_tech_path}')
            print(f'  输出: {acq_tech_out}')
            print(f'  记录数: {len(acq_tech_records)} 条')
        except PermissionError:
            print(f'  [跳过] 文件被占用: {acq_tech_out}')
    else:
        print(f'  未找到: {acq_tech_path} (跳过)')

    # ---- Script\*.scr ----
    scr_dir = os.path.join(game_dir, 'Script')
    scr_out_dir = os.path.join(out_root, 'Script')

    print()
    print('-' * 60)
    print(' [7/7] 解析 Script\\*.scr')
    print('-' * 60)

    if os.path.isdir(scr_dir):
        scr_files = sorted([f for f in os.listdir(scr_dir) if f.lower().endswith('.scr')])
        if scr_files:
            if not os.path.exists(scr_out_dir):
                os.makedirs(scr_out_dir)
            # 加载角色名表 (用于 0718 等指令解析)
            load_char_names(dat_path)
            # 加载道具名表 (用于 074F 等指令解析)
            item_path = os.path.join(game_dir, 'Data', 'item.dat')
            load_item_names(item_path)
            total_count = 0
            print(f'  找到 {len(scr_files)} 个脚本文件')
            print(f'  指令对照表: {len(INSTR_MAP)} 条已加载')
            print(f'  角色名表: {len(CHAR_NAMES)} 个' if CHAR_NAMES else '  角色名表: 未加载')
            print(f'  道具名表: {len(ITEM_NAMES)} 个' if ITEM_NAMES else '  道具名表: 未加载')
            print()
            # 先从全部脚本汇总各函数的参数个数（同一 funcNo 在所有文件里参数个数一致）
            global_argcounts = scr_infer_argcounts_global(
                [os.path.join(scr_dir, f) for f in scr_files])
            print(f'  函数参数个数: 汇总推断出 {len(global_argcounts)} 个函数')
            print()
            for fname in scr_files:
                fpath = os.path.join(scr_dir, fname)
                header_data, instructions = extract_instructions_v3(fpath, global_argcounts)
                outname = os.path.splitext(fname)[0] + '.xlsx'
                outpath = os.path.join(scr_out_dir, outname)
                try:
                    export_scr_excel(header_data, instructions, outpath, os.path.splitext(fname)[0])
                    total_count += len(instructions)
                    print(f'    {fname:<20} -> {outname:<20}  {len(instructions):>5} 条指令')
                except PermissionError:
                    print(f'    {fname:<20} -> [跳过] 文件被占用')
            print()
            print(f'  脚本导出完成! 共 {len(scr_files)} 个文件, {total_count} 条指令')
            print(f'  输出目录: {scr_out_dir}')
        else:
            print(f'  目录中没有找到 .scr 文件 (跳过)')
    else:
        print(f'  未找到目录: {scr_dir} (跳过)')

    print()
    print('=' * 60)
    print('全部完成!')
    if interactive:
        input('\n按回车键退出...')


if __name__ == '__main__':
    main()
