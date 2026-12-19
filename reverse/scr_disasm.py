#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SCR 反汇编器 —— 新神奇传说3 (ScRipt Compiler Ver 98e.0, Coded By Satoshi)
把编译后的 .scr 二进制脚本还原成可读的伪 SSC 代码。

字节格式（逆向自 ScRipt.exe 的 ConvParam/CompileFunc, 0x403505/0x40154e）:
  0x00 + int32                     立即数 (数字字面量 / #define 常量)
  0x01 + int32 len + len bytes     字符串 (Shift-JIS)
  0x03 + int32                     变量引用 (按声明顺序编号)
  0x06 + int32                     @f 常量 (ConvParam type6: [06][atoi(@f后面)])
  0x08 + byte op                   运算符 (op>=0x0F 比较/逻辑: 前后各包一个 0xFF)
  0x07 + uint16 funcNo + ...       函数调用:
        N>=1 个参数: [07][no] 参数1表达式...FF 参数2表达式...FF ...  (每个参数
                     表达式自带结尾 FF, 由 ConvParam 遇 , ) ; 时写出)
        0 个参数:    [07][no] FF  (这个 FF 由 CompileFunc 0x4016ca 补写)
        特例 funcNo=0x384(900): [01][len][表达式原文][FF] —— eval, 运行时求值
  每条顶层语句 = 元素序列, 以语句级 FF 结束 (常见形态: 赋值 var = func(a); 为
  [03][var][08][=][07][no][a][FF][FF] —— 参数FF + 语句FF)
  0x02 + uint16 sub + ...          流程控制:
        0x000F if    : [int32 假跳目标][条件][0xFF]
        0x0012 while : [int32 出口目标][条件][0xFF]，循环体末尾 [02][13][回边]
        0x0013 jmp   : [int32 目标] (goto / else 越过 / while 回边)
  变量声明: [02][0009] + ([uint16 size][size 字节初始值])×N + 0xFF

多参数调用的参数边界只有 funclist 里的参数个数能确定 (字节流本身不可区分
"f(a); g(b)" 与 "f(a, g(b))")。本工具先用赋值/比较结构的双 FF 精确推断, 再用
语句边界投票; 提供 --funclist 可获得权威参数个数与真实函数名。

用法:
  python scr_disasm.py <file.scr> [--funclist funclist.txt] [-o out.txt]
  python scr_disasm.py --selftest
"""
import sys, re, struct

OP = ["*", "/", "+", "-", "%", "&", "|", "!", "=", "+=", "-=", "*=", "/=",
      "&=", "|=", "==", "!=", "<", "<=", ">", ">=", "&&", "||"]
EVAL_FUNCNO = 0x384  # 900 号内建: 表达式求值

def u16(d, i): return d[i] | (d[i + 1] << 8)
def i32(d, i): return struct.unpack_from("<i", d, i)[0]

ASSIGN_OPS = (8, 9, 10, 11, 12, 13, 14)   # = += -= *= /= &= |=
SIMPLE_ELEM = (0x00, 0x03, 0x06)          # 立即数 / 变量 / @f (5 字节定长)

def infer_argcounts(d):
    """推断各函数参数个数。
    精确层: 赋值/比较后跟调用的双 FF 结构 (参数FF + 语句/条件FF) —— 逐字节可靠。
    投票层: 所有 [07] 调用站点以简单元素扫描, 在无歧义的语句边界处记票; 严格多数才采用。"""
    exact = {}
    votes = {}
    n = len(d)

    def scan_args(j):
        """从参数区扫描到无歧义边界。
        关键改进: FF+[07] 视为当前函数参数结束 (FF是最后一个参数的同时也是语句结束),
        因为嵌套调用会在更早处让本函数返回 None。
        返回 cnt 时当前 FF 对应的参数也计入 (先 cnt+=1 再 return)。"""
        cnt = 0
        while j < n:
            b = d[j]
            if b in SIMPLE_ELEM:
                j += 5
            elif b == 0x01:
                if j + 5 > n: return None
                ln = i32(d, j + 1)
                if ln < 0 or j + 5 + ln > n: return None
                j += 5 + ln
            elif b == 0x07:
                return None                      # 嵌套调用, 本站点不可靠
            elif b == 0x08:
                return cnt                       # 运算符接上 → 调用已结束
            elif b == 0xFF:
                cnt += 1                          # 当前 FF 对应一个参数的结束 (先计上!)
                if j + 1 >= n: return cnt
                nb = d[j + 1]
                if nb == 0xFF: return cnt        # 双FF: 参数FF + 外层FF → 调用结束
                if nb == 0x02: return cnt        # 后跟流程控制 → 调用结束
                if nb == 0x03 and j + 7 <= n and d[j + 6] == 0x08 and d[j + 7] in ASSIGN_OPS:
                    return cnt                   # 后跟赋值语句 → 调用结束
                if nb == 0x07 and j + 5 <= n and d[j + 3] == 0x84 and d[j + 4] == 0x03 and d[j + 5] == 0x01:
                    return cnt                   # 后跟 eval 语句 → 调用结束
                if nb == 0x07:
                    return cnt                   # 后跟另一函数调用 → 本函数参数到此结束
                if nb in SIMPLE_ELEM or nb == 0x01:
                    j += 1; continue             # FF+简单元素/字符串 = 下一参数开始 (cnt已加过了)
                return None                      # 歧义 (FF后跟奇怪字节)
            else:
                return None
        return cnt

    i = 0
    while i + 10 <= n:
        # 精确模式1: [03 变量][08 赋值op][07 funcno]... args ... [FF][FF]
        if d[i] == 0x03 and d[i + 5] == 0x08 and d[i + 6] in ASSIGN_OPS and d[i + 7] == 0x07:
            no = d[i + 8] | (d[i + 9] << 8); j = i + 10
        # 精确模式2: [03 变量][FF][08 比较op][FF][07 funcno]... (if/while 条件)
        elif (d[i] == 0x03 and d[i + 5] == 0xFF and d[i + 6] == 0x08
              and d[i + 7] >= 0x0F and d[i + 8] == 0xFF and d[i + 9] == 0x07):
            no = d[i + 10] | (d[i + 11] << 8); j = i + 12
        else:
            i += 1; continue
        # 扫描参数区, 要求以双 FF 结束 (参数FF + 语句/条件FF) 才作准
        cnt = 0; ok = True
        while j < n:
            b = d[j]
            if b in SIMPLE_ELEM: j += 5
            elif b == 0x07: ok = False; break       # 嵌套调用, 本站点不可靠
            elif b == 0xFF:
                if j + 1 < n and d[j + 1] == 0xFF: break
                j += 1; cnt += 1                    # 参数边界
            else: ok = False; break
        if ok and j + 1 < n and d[j] == 0xFF and d[j + 1] == 0xFF:
            exact.setdefault(no, set()).add(cnt + 1)  # 末参数在双 FF 处补计
        i += 1
    # 投票层
    for i in range(n - 3):
        if d[i] != 0x07: continue
        no = d[i + 1] | (d[i + 2] << 8)
        if no == EVAL_FUNCNO: continue
        c = scan_args(i + 3)
        if c is not None:
            votes.setdefault(no, {}).setdefault(c, 0)
            votes[no][c] += 1
    out = {}
    for no, s in exact.items():
        if len(s) == 1: out[no] = s.pop()
    for no, vv in votes.items():
        if no in out: continue
        best = max(vv, key=lambda k: vv[k])
        others = sum(v for k, v in vv.items() if k != best)
        if vv[best] > others and vv[best] >= 2:
            out[no] = best
    return out

class Funclist:
    """解析 FUNCLIST 文本, 提供 函数号->名称/参数个数"""
    TYPES = {"void", "char", "short", "int", "uchar", "ushort", "uint", "string", "label"}
    def __init__(self, path):
        self.base = 0
        self.names = {}
        self.nargs = {}
        txt = open(path, "r", encoding="cp932", errors="replace").read()
        toks = re.findall(r"[A-Za-z_@][A-Za-z0-9_@]*|[(),]", txt)
        i = 0
        while i < len(toks):
            t = toks[i]
            if t == "FUNCLIST_NO" and i + 1 < len(toks):
                self.base = int(toks[i + 1]); i += 2; continue
            if t in self.TYPES and i + 2 < len(toks) and toks[i + 1] not in self.TYPES and toks[i + 2] == "(":
                no = self.base + len(self.names)
                self.names[no] = toks[i + 1]
                k = i + 3; n = 0
                while k < len(toks) and toks[k] != ")":
                    if toks[k] in self.TYPES: n += 1
                    k += 1
                self.nargs[no] = n
                i = k + 1; continue
            i += 1
    def name(self, no): return self.names.get(no)

class Disasm:
    def __init__(self, data, fl=None, enc=None):
        self.d = data; self.fl = fl
        self.enc = enc        # None=自动检测, 或 "cp950"/"cp932" 强制指定
        self.stmts = []       # (offset, kind, payload)
        self.ifs = {}         # if 语句off -> 假跳目标X
        self.whiles = {}      # while 语句off -> 出口目标X
        self.jmps = {}        # jmp 语句off -> 目标T
        self.labels = {}      # 偏移 -> 标签名 (仅 goto 目标)
        self.varcount = 0
        self.inferred = {}    # funcNo -> 推断的参数个数

    # 编码自动检测: 繁体版(Cht)脚本用 Big5(cp950), 日文原版用 SJIS(cp932)
    # 实测繁体版脚本字符串是**混编**的: 译文为 Big5, 未翻译的日文片段仍是 SJIS,
    # 因此逐字节对判断,而非整串选一种编码。
    @staticmethod
    def _pair_quality(s):
        """单对字节解码结果的可信度: 负数=误读特征, 正数=越像正常文本"""
        if s is None or s == "": return -99
        kana = any(0x3040 <= ord(c) <= 0x30FF for c in s)      # 平/片假名,中文标点
        if kana: return 5
        if any(0xFF61 <= ord(c) <= 0xFF9F for c in s): return -5   # 半角片假名=Big5被误解
        if all(c.isascii() for c in s): return -3                  # 双字节解成ASCII=误读
        if 0x4E00 <= ord(s[0]) <= 0x9FFF: return 3                 # 汉字
        if 0xFF01 <= ord(s[0]) <= 0xFF5E: return 1                 # 全角符号
        return 0

    @staticmethod
    def _try(pair, enc):
        try: return pair.decode(enc)
        except Exception: return None

    def _decode_mixed(self, b):
        # 第一遍: 统计整串里只可能属于 Big5 / SJIS 的字节对数量, 作为歧义时的倾向
        only5 = onlyj = 0
        i = 0
        while i < len(b):
            if b[i] < 0x80: i += 1; continue
            pair = b[i:i + 2]
            b5 = self._try(pair, "cp950"); sj = self._try(pair, "cp932")
            if b5 and not sj: only5 += 1
            elif sj and not b5: onlyj += 1
            i += 2 if (b5 or sj) else 1
        prefer_big5 = only5 >= onlyj
        # 第二遍: 逐对解码
        out = []; i = 0
        while i < len(b):
            c = b[i]
            if c < 0x80:
                out.append(chr(c)); i += 1; continue
            pair = b[i:i + 2]
            b5 = self._try(pair, "cp950"); sj = self._try(pair, "cp932")
            q5 = self._pair_quality(b5); qj = self._pair_quality(sj)
            if q5 < 0 and qj < 0:
                out.append(b[i:i + 2].decode("latin-1")); i += 2; continue
            if q5 > qj or (q5 == qj and prefer_big5):
                out.append(b5); i += 2
            elif qj > q5:
                out.append(sj); i += 2
            else:
                out.append(b5); i += 2
        return "".join(out)

    def sj(self, b):
        b = b.replace(b"\x00", b"")
        if self.enc:
            try: s = b.decode(self.enc)
            except Exception: s = None
            if s is not None: return s.replace("\n", "\\n")
        return self._decode_mixed(b).replace("\n", "\\n")

    # ---- 参数/表达式流解析: 元素... 以终结 0xFF 结束 ----
    # 语义: parse_expr 返回时**停在终结 FF 上** (不跳过), 让外层决定是否消费
    #       parse_elem 对多参数调用: 内部跳过参数间的 FF, 但最后停在最后一个参数的 FF 上
    # 关键: 比较运算符编码 [FF][08][op][FF] 与参数结束 FF 相连时出现 [FF][FF][08][op]
    #       in_arg=True 时遇到第一个 FF 立即停止 (解析单个参数); False 时继续处理比较符
    def parse_expr(self, i, in_arg=False):
        d = self.d; parts = []; pending = 0
        while i < len(d):
            b = d[i]
            if b == 0xFF:
                if pending > 0:                 pending -= 1; i += 1; continue  # 比较符闭括号
                if in_arg:
                    return " ".join(parts), i                                   # 参数解析: 遇到FF即停
                if i + 1 < len(d) and d[i + 1] == 0x08: i += 1; continue        # FF后直接跟08=比较符开括号
                # FF 后跟 FF → 参数结束FF + 比较符前包FF, 跳过当前, 下一轮处理第二个FF
                if i + 1 < len(d) and d[i + 1] == 0xFF:
                    i += 1; continue
                return " ".join(parts), i                                       # 终结 - 停在 FF 上
            if b == 0x08:
                op = d[i + 1]; i += 2
                parts.append(OP[op] if op < len(OP) else "op%02X" % op)
                if op >= 0x0F: pending += 1
                continue
            el, i2 = self.parse_elem(i)
            if el is None:
                # 表达式提前结束: 最后一个 FF 是语句终结符, 回退不消费
                return " ".join(parts), i
            parts.append(el); i = i2
        return " ".join(parts), i

    def parse_elem(self, i):
        d = self.d; b = d[i]
        if b == 0x00 and i + 5 <= len(d): return str(i32(d, i + 1)), i + 5
        if b == 0x01:
            n = i32(d, i + 1); s = d[i + 5:i + 5 + n]
            return '"%s"' % self.sj(s), i + 5 + n
        if b == 0x03 and i + 5 <= len(d): return "var_%04d" % i32(d, i + 1), i + 5
        if b == 0x06 and i + 5 <= len(d): return "@f%d" % i32(d, i + 1), i + 5
        if b == 0x07:
            no = u16(d, i + 1); i2 = i + 3
            if no == EVAL_FUNCNO and i2 < len(d) and d[i2] == 0x01:
                n = i32(d, i2 + 1)
                if i2 + 5 + n < len(d) and d[i2 + 5 + n] == 0xFF:
                    # 返回位置停在结尾 FF 上: 该 FF 属于外层表达式 (兼语句终结符)
                    return 'eval("%s")' % self.sj(d[i2 + 5:i2 + 5 + n]), i2 + 5 + n
                return "eval(???)", i2
            nm = self.fl.name(no) if self.fl else None
            nm = nm if nm else "func_%d" % no
            na = self.fl.nargs.get(no) if self.fl else None
            if na is None: na = self.inferred.get(no)
            if na is None:
                # 参数个数未知
                if i2 < len(d) and d[i2] == 0xFF:
                    return "%s()" % nm, i2       # 零参数调用, FF 留给外层
                # 只解析第一个参数 (in_arg=True 遇FF即停), 其余元素留到外层
                body, i3 = self.parse_expr(i2, in_arg=True)
                return "%s(%s)" % (nm, body), i3
            if na == 0:
                # 零参数: [07][no][FF], FF 由外层表达式消费 (兼语句终结符)
                return "%s()" % nm, i2
            # na >= 1: 多参数调用
            # parse_expr(in_arg=True) 每个返回停在参数 FF 上, 参数间跳过 FF, 最后停在最后一个参数 FF 上
            args = []; j = i2
            for idx in range(na):
                a, j = self.parse_expr(j, in_arg=True)  # j 停在当前参数的 FF 上
                args.append(a)
                if idx < na - 1 and j < len(d) and d[j] == 0xFF:
                    j += 1                      # 跳过参数间的 FF
            return "%s(%s)" % (nm, ", ".join(args)), j
        return None, i + 1

    # ---- 线性解码 ----
    def decode(self):
        d = self.d; i = 0; n = len(d)
        self.inferred = infer_argcounts(d)
        while i < n:
            off = i; b = d[i]
            if b == 0x02:
                sub = u16(d, i + 1); i += 3
                if sub == 0x0009:
                    # 变量声明语句: [uint16 size][size bytes] × N + 0xFF
                    recs = []
                    while i + 2 <= n and d[i] != 0xFF:
                        size = u16(d, i); i += 2
                        if size > 0x400 or i + size > n: break
                        recs.append(d[i:i + size]); i += size
                    if i < n and d[i] == 0xFF: i += 1
                    for raw in recs:
                        self.stmts.append((off, "decl", raw))
                elif sub in (0x0F, 0x12):
                    X = i32(d, i); i += 4
                    cond, i = self.parse_expr(i)
                    kind = "if" if sub == 0x0F else "while"
                    self.stmts.append((off, kind, (cond, X)))
                    (self.ifs if sub == 0x0F else self.whiles)[off] = X
                elif sub == 0x13:
                    T = i32(d, i); i += 4
                    self.stmts.append((off, "jmp", T)); self.jmps[off] = T
                    if (T - 1) in self.whiles:
                        pass                                    # while 回边
                    elif any(X == off + 7 and T > X for X in self.ifs.values()):
                        pass                                    # else 越过跳转
                    else:
                        self.labels.setdefault(T, "L%04X" % T)
                else:
                    self.stmts.append((off, "raw", "ctrl_%04X ??? (跳过3字节)" % sub))
            elif b in (0x00, 0x01, 0x03, 0x06, 0x07):
                # 顶层表达式语句 (赋值 / 函数调用等), 以 FF 结束
                expr, i2 = self.parse_expr(i)
                self.stmts.append((off, "expr", expr))
                i = max(i2, off + 1)
            elif b == 0xFF:
                i += 1
            else:
                self.stmts.append((off, "raw", "???%02X (跳过1字节)" % b)); i += 1
        return self

    # ---- 重建 if/else/while 括号并输出 ----
    def render(self):
        # else 边界: if 的假跳目标 X = else 代码起点 = else-jmp 语句(J) + 7
        # 且该 jmp 必须向前跳过 else 部分 (目标 Q > X)
        else_at = {}
        for io, X in self.ifs.items():
            J = X - 7
            if J in self.jmps and self.jmps[J] > X:
                else_at[J] = self.jmps[J]
        # while 回边: jmp 目标 == while 的 [12] 字段位置 (woff+1)
        while_back = {jo: woff for woff in self.whiles for jo, T in self.jmps.items() if T == woff + 1}
        out = []; stack = []
        def close_to(off):
            while stack and stack[-1][1] == off:
                kind = stack.pop()[0]
                out.append((off, "  " * (len(stack)) + "}"))
        for off, kind, payload in self.stmts:
            close_to(off)
            if off in self.labels:
                out.append((off, "%s:" % self.labels[off]))
            ind = "  " * len(stack)
            if kind == "if":
                cond, X = payload
                out.append((off, ind + "if (%s) {" % cond)); stack.append(("if", X))
            elif kind == "while":
                cond, X = payload
                out.append((off, ind + "while (%s) {" % cond)); stack.append(("while", X))
            elif kind == "jmp":
                if off in while_back:
                    while stack and stack.pop()[0] != "while": pass
                    out.append((off, "  " * len(stack) + "}"))
                elif off in else_at:
                    if stack and stack[-1][0] == "if": stack.pop()
                    out.append((off, "  " * len(stack) + "} else {"))
                    stack.append(("else", payload))
                else:
                    out.append((off, ind + "goto %s" % self.labels.get(payload, "L%04X" % payload)))
            elif kind in ("call", "expr"):
                out.append((off, ind + payload + (";" if kind == "expr" else "")))
            elif kind == "decl":
                out.append((off, ind + self.decl_text(payload)))
            else:
                out.append((off, ind + payload))
        while stack: stack.pop(); out.append((len(self.d), "  " * len(stack) + "}"))
        return ["%06X  %s" % (o, t) for o, t in out]

    def decl_text(self, raw):
        idx = self.varcount; self.varcount += 1
        def printable(bb):
            return all(c == 0 or 0x20 <= c < 0x7f or c >= 0x81 for c in bb)
        if len(raw) == 1: val = str(raw[0])
        elif len(raw) == 2: val = str(struct.unpack("<h", raw)[0])
        elif len(raw) == 4:
            if raw[3] == 0 and printable(raw[:3]):       # 可能是 3 字符字符串声明
                val = '"%s"' % raw[:3].decode("cp932", "replace")
            else:
                val = str(struct.unpack("<i", raw)[0])
        else:
            try: val = '"%s"' % raw.rstrip(b"\0").decode("cp932")
            except Exception: val = raw.hex()
        return "var_%04d = %s   # 声明" % (idx, val)

# ---- 自检: 手工拼一段 SCR 并反汇编 ----
def selftest():
    code = bytearray(); fix = []; refs = []
    def lab(name): fix.append((name, len(code)))
    def ref(name): refs.append((name, len(code))); code.extend(b"\0\0\0\0")
    def jmp(sub, target=None, patch=None):
        code.extend(b"\x02"); code.extend(struct.pack("<H", sub))
        ref(patch if patch else target)
    # var_0 = 5 ; var_1 = "abc"  —— 声明语句: [02][0009][u16 size][bytes]×N + FF
    code.extend(b"\x02\x09\x00"
                + b"\x04\x00" + struct.pack("<i", 5)
                + b"\x04\x00" + b"abc\x00" + b"\xff")
    # func_0("hi")
    code.extend(b"\x07\x00\x00" + b"\x01" + struct.pack("<i", 2) + b"hi\xff")
    # eval("count + 1")
    t = b"count + 1"
    code.extend(b"\x07\x84\x03" + b"\x01" + struct.pack("<i", len(t)) + t + b"\xff")
    # if (var_0 == 1) { func_3(30) } else { func_0("no") }
    jmp(0x0F, patch="IF_X")
    code.extend(b"\x03" + struct.pack("<i", 0) + b"\xff\x08\x0f\xff" + b"\x00" + struct.pack("<i", 1) + b"\xff")
    code.extend(b"\x07\x03\x00" + b"\x00" + struct.pack("<i", 30) + b"\xff")
    jmp(0x13, patch="ELSE_J"); lab("ELSE_END")
    code.extend(b"\x07\x00\x00" + b"\x01" + struct.pack("<i", 2) + b"no\xff")
    # while (var_0 < 3) { eval("x = x + 1") }
    lab("WHILE"); jmp(0x12, patch="WHILE_X")
    code.extend(b"\x03" + struct.pack("<i", 0) + b"\xff\x08\x11\xff" + b"\x00" + struct.pack("<i", 3) + b"\xff")
    t = b"x = x + 1"
    code.extend(b"\x07\x84\x03" + b"\x01" + struct.pack("<i", len(t)) + t + b"\xff")
    jmp(0x13, patch="BACK")
    lab("WHILE_END")
    # goto WHILE
    jmp(0x13, "WHILE")
    # 回填
    labels = {}
    for name, pos in fix:
        labels.setdefault(name, pos)
    b = bytearray(code)
    TGT = {"IF_X":    ("ELSE_END", 0),   # if 假跳 -> else 代码起点
           "ELSE_J":  ("WHILE",    0),   # else 越过 -> else 部分之后
           "WHILE_X": ("WHILE_END", 0),  # while 出口
           "BACK":    ("WHILE",    1)}   # 回边 -> [12] 字段
    for name, pos in refs:
        if name in TGT: base, add = TGT[name]
        elif name in labels: base, add = name, 0   # goto 目标
        else: continue
        b[pos:pos + 4] = struct.pack("<i", labels[base] + add)
    d = Disasm(bytes(b)).decode()
    print("\n".join(d.render()))

def main():
    try: sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception: pass
    args = sys.argv[1:]
    if not args or args[0] == "--selftest":
        selftest(); return
    path = args[0]; fl = None; outp = None; enc = None
    i = 1
    while i < len(args):
        if args[i] == "--funclist": fl = Funclist(args[i + 1]); i += 2
        elif args[i] == "-o": outp = args[i + 1]; i += 2
        elif args[i] == "--enc": enc = args[i + 1]; i += 2
        else: i += 1
    data = open(path, "rb").read()
    d = Disasm(data, fl, enc).decode()
    text = "\n".join(d.render())
    if outp: open(outp, "w", encoding="utf-8").write(text + "\n")
    print(text)
    if not d.fl:
        print("\n# 提示: 用 --funclist funclist.txt 可显示真实函数名", file=sys.stderr)

if __name__ == "__main__":
    main()
