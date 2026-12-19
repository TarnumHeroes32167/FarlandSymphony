# ScRipt.exe 逆向分析产物

本目录存放对游戏脚本编译器 `Script\ScRipt.exe`（Ver 98e.0, Coded By Satoshi）逆向分析的核心产物。`game_parser.py` 的 SCR 脚本解析逻辑即基于这些结论编写。

## 目录结构

```
reverse/
├── ScRipt.exe                 ← 被逆向的目标文件（从游戏 Script\ 目录取出）
├── scr_disasm.py              ← 反汇编器参考实现（含完整字节格式注释）
├── app_asm.txt                ← ScRipt.exe 反汇编文本（含 ConvParam 0x403505 / CompileFunc 0x40154E）
├── symbols.txt                ← 识别出的函数名/地址对照
└── README.md                  ← 本文件
```

## 关键函数地址与作用

| 函数 | 地址 | 作用 |
|------|------|------|
| ConvParam | 0x403505 | 把 SSC 源码中的一个参数编译成 SCR 字节流（递归处理嵌套调用、运算符、常量等） |
| CompileFunc | 0x40154E | 处理一条函数调用语句，依次调用 ConvParam 编译每个参数，补全参数 FF 和无参调用的尾巴 |

SCR 字节格式逐条对应这两个函数的汇编逻辑（详见 `scr_disasm.py` 头部注释）。

## 与 game_parser.py 的对应

| 逆向结论 | game_parser.py 位置 |
|----------|---------------------|
| `07` + uint16 funcNo + 参数表达式 + FF | `parse_call()` |
| 无参调用由 CompileFunc 0x4016CA 补一个 FF | `parse_call` 的 `na == 0` 分支 |
| 比较运算符前后各包一个 FF | `parse_oper` / `parse_arg` 中 `op >= 0x0F` 处理 |
| funcNo 由编译器函数表统一编号 | `scr_infer_argcounts_global()` 跨文件汇总 |
| 23 个运算符的编号与符号 | `SCR_OPS` 数组 |

## scr_disasm.py 使用方法

`scr_disasm.py` 是独立的 SCR 反汇编器，把编译后的 `.scr` 还原成伪 SSC 文本。只依赖标准库（sys / re / struct），无需安装第三方包。

### 基本用法

```
python scr_disasm.py <file.scr>
```

把一个 `.scr` 反汇编成伪 SSC 代码，打印到屏幕。例如：

```
python scr_disasm.py D:\3DMGAME-Farland_Symphony.CHT.Green\Script\scene18.scr
```

输出会包含每条语句的偏移、字节和伪代码，如：

```
0x0044: if (var_0004 == 3) {                // 假跳→0x0079
0x005B: if (var_0003 == 1) {                // 假跳→0x0079
0x0072: jmp 0x00DA                          // else 越过
0x0079: func_16(0, 0);
```

### 指定输出文件

```
python scr_disasm.py <file.scr> -o out.txt
```

### 带函数名对照表

```
python scr_disasm.py <file.scr> --funclist funclist.txt -o out.txt
```

提供 `--funclist` 后，`func_56(...)` 会显示成真实函数名（如 `修改等级(...)`），参数个数也能精确还原。funclist 文件格式（Shift-JIS 编码）：

```
FUNCLIST_NO 0

void    LoadScript(string);
void    InitRole(string, short, short, short, short);
void    Talk(string);
void    Turn(short);
int     GetTime();
```

- 第一行 `FUNCLIST_NO N` 是函数号起始偏移（一般填 0）
- 后面每行一个函数声明：返回类型 + 函数名 + 参数类型表
- 解析器按出现顺序给函数编号，第一个 = FUNCLIST_NO + 0，第二个 +1……

**说明**：我们逆向时没有拿到 ScRipt.exe 内部的完整 funclist，所以 `game_parser.py` 里 88 个函数的中文名称是从旧版反汇编输出和脚本语义推断出来的，不是从编译器直接提取的。

### 自测试

```
python scr_disasm.py --selftest
```

内置一段手工构造的测试字节流（变量声明、函数调用、eval、if/while/jmp），打印反汇编结果用于验证解析逻辑没坏。

### 可选参数汇总

| 参数 | 作用 |
|------|------|
| `-o <path>` | 把结果写入文件而不是打印到屏幕 |
| `--enc <name>` | 指定字符串解码编码（默认自动，Shift-JIS / Big5） |
| `--funclist <path>` | 提供函数名和参数个数对照表 |

### 与 game_parser.py 的区别

| | scr_disasm.py | game_parser.py |
|---|---|---|
| 输出 | 纯文本（伪 SSC 代码） | Excel 表格（指令级 + 完整 HEX + 语句还原） |
| 参数个数推断 | 单文件推断，小文件可能失败 | 跨 107 文件汇总，88 个函数全覆盖 |
| 单行化 | 不合并，逐元素输出 | 07 / 03 / 02 0F / 02 12 合并为一行 |
| 反向还原 | 不支持 | 完整 HEX 可 100% 还原原始字节 |

简单说：`scr_disasm.py` 是逆向时用来**验证字节格式的原型工具**，`game_parser.py` 是在此基础上重构的**生产级导出程序**。
