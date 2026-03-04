
# ╔══════════════════════════════════════════════════════════════════════════╗
# ║              analyze_mbist.py  — 详细注释学习版                          ║
# ║  功能: 读取 DDR MBIST 原始 Excel → 计算电压/Margin → 输出分析 Excel       ║
# ╚══════════════════════════════════════════════════════════════════════════╝

# ─────────────────────────────────────────────────────────────────────────
# 【Python 基础】import：导入外部模块（库）
#   sys     - 系统相关，比如读取命令行参数、退出程序
#   os      - 操作系统接口，比如判断文件是否存在、拼接路径
#   pandas  - 数据分析神器，专门处理表格数据（DataFrame）
#   openpyxl- 读写 .xlsx Excel 文件的库
# ─────────────────────────────────────────────────────────────────────────
import sys
import os
import pandas as pd                                   # 约定俗成缩写为 pd
from openpyxl import Workbook                         # Workbook = 一个 Excel 工作簿对象
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    # Font       = 字体样式（粗体/颜色/大小）
    # PatternFill= 单元格背景色填充
    # Alignment  = 单元格对齐方式（左/右/居中）
    # Border/Side= 单元格边框
from openpyxl.utils import get_column_letter          # 把列号数字转为字母：1→'A', 2→'B'...


# ═══════════════════════════════════════════════════════════════════════════
# 【Python 基础】常量定义
#   常量：程序运行中不会改变的值，命名惯例全部大写
#   这里集中定义所有"魔法数字/颜色"，方便统一修改
# ═══════════════════════════════════════════════════════════════════════════

VDDQ_MV = 500.0   # DDR 参考电压基准值，单位 mV（毫伏）
                   # 这是硬件规格，Read/Write 电压计算都依赖这个值

# Excel 颜色值（十六进制 RGB 字符串，不带 #）
CLR_HEADER_BG = "2E5EA0"   # 表头背景色：深蓝
CLR_HEADER_FT = "FFFFFF"   # 表头字体色：白色
CLR_GROUP_BG  = "D6E4F0"   # 分组行背景色：浅蓝（本脚本暂未用到）
CLR_MIN_BG    = "FFF2CC"   # 最小 Area 行背景色：淡黄

# ─────────────────────────────────────────────────────────────────────────
# 【Python 基础】Font() 是 openpyxl 提供的对象构造函数，括号里是"关键字参数"
#   key=value 形式，顺序不重要
# ─────────────────────────────────────────────────────────────────────────
FONT_HEADER = Font(name="Arial", size=10, bold=True, color=CLR_HEADER_FT)  # 表头字体
FONT_BODY   = Font(name="Arial", size=10)                                   # 正文字体
FONT_BOLD   = Font(name="Arial", size=10, bold=True)                        # 粗体正文
FONT_TITLE  = Font(name="Arial", size=13, bold=True, color="2E5EA0")        # 标题字体（大蓝色）

# PatternFill("solid", fgColor=颜色) → 纯色填充
FILL_HEADER = PatternFill("solid", fgColor=CLR_HEADER_BG)   # 深蓝填充
FILL_GROUP  = PatternFill("solid", fgColor=CLR_GROUP_BG)    # 浅蓝填充
FILL_MIN    = PatternFill("solid", fgColor=CLR_MIN_BG)      # 淡黄填充（标记最小 Area 行）
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")        # 白色填充（普通数据行）

# Alignment：水平(horizontal) + 垂直(vertical) 对齐
ALIGN_C = Alignment(horizontal="center", vertical="center")  # 水平+垂直居中
ALIGN_L = Alignment(horizontal="left",   vertical="center")  # 左对齐+垂直居中
ALIGN_R = Alignment(horizontal="right",  vertical="center")  # 右对齐+垂直居中

# Border：定义四条边框，Side(style="thin") 表示细线边框
THIN_BORDER = Border(
    left=Side(style="thin",   color="B0B0B0"),   # 左边框：灰色细线
    right=Side(style="thin",  color="B0B0B0"),   # 右边框
    top=Side(style="thin",    color="B0B0B0"),   # 上边框
    bottom=Side(style="thin", color="B0B0B0"),   # 下边框
)


# ═══════════════════════════════════════════════════════════════════════════
# 【Python 基础】函数定义：def 函数名(参数: 类型) -> 返回类型:
#   类型标注（: int, -> float）是"注解"，不强制，但提高可读性
# ═══════════════════════════════════════════════════════════════════════════

# ───── 电压转换函数 ──────────────────────────────────────────────────────

def wr_code_to_mv(code: int) -> float:
    """
    Write Vref 编码 → 毫伏电压
    硬件公式: 百分比(%) = 10.0 + 0.5 × OP[6:0]
              电压(mV)  = 百分比 / 100 × VDDQ

    参数:
        code  - Write Vref 的 7-bit 数字编码（JEDEC 标准）

    返回:
        对应的电压值，单位 mV
    """
    # code & 0x7F：位与运算，保留低 7 位（防止高位干扰）
    # 0x7F = 0111 1111（二进制），与任何数 & 后只剩低7位
    pct = 10.0 + 0.5 * (code & 0x7F)   # 计算百分比，例如 code=0 → pct=10%
    return pct / 100.0 * VDDQ_MV        # 转换为 mV，例如 pct=45% → 45/100×500=225mV


def rd_code_to_mv(code: int) -> float:
    """
    Read Vref 编码 → 毫伏电压
    硬件公式: V(mV) = VDDQ × Code[8:0] / 512

    参数:
        code  - Read Vref 的 9-bit 数字编码（RxVrefDac）

    返回:
        对应的电压值，单位 mV
    """
    # code & 0x1FF：保留低 9 位（0x1FF = 0001 1111 1111 二进制）
    # 512 = 2^9，是 9-bit 的满量程
    return VDDQ_MV * (code & 0x1FF) / 512.0


# ───── 数据解析函数 ──────────────────────────────────────────────────────

def parse_hex(val: str) -> int:
    """
    把十六进制字符串转为整数
    示例: '0x7e' → 126

    【Python 知识】int(字符串, 进制) 可以按指定进制解析字符串
        int('7e', 16)  → 126
        int('0x7e', 16)→ 126（0x前缀也支持）
    """
    return int(str(val).strip(), 16)
    # str(val)   → 确保输入是字符串（防止传入数字类型）
    # .strip()   → 去掉首尾空格/换行
    # , 16       → 按十六进制解析


def parse_vref_from_compound(val: str) -> int:
    """
    从复合格式字符串中提取 Vref 编码
    示例: '0x24 (0xec)' → 36
          括号前是 Vref 码，括号内是 Delay 码，我们只要 Vref

    【Python 知识】str.split(分隔符) 把字符串切割成列表
        '0x24 (0xec)'.split('(') → ['0x24 ', '0xec)']
        取 [0] 即第一段 '0x24 '
        .strip() 去空格 → '0x24'
    """
    return int(str(val).split("(")[0].strip(), 16)


def load_sheet(filepath: str, sheet: str) -> pd.DataFrame:
    """
    从 Excel 文件读取指定 sheet，并做基本类型清理

    【pandas 知识】pd.read_excel() 读取 Excel → 返回 DataFrame（二维表格）
        DataFrame 可以理解为带列名的二维数组，类似 Excel 表格

    参数:
        filepath - Excel 文件路径
        sheet    - sheet 名称（如 "Rd" 或 "Wr"）

    返回:
        清理好的 DataFrame
    """
    # header=0 表示第 0 行（第一行）是列名
    df = pd.read_excel(filepath, sheet_name=sheet, header=0)

    # fillna("N/A")：把 Diff 列中的空值（NaN）填充为字符串 "N/A"
    # NaN 是 pandas 的"缺失值"表示，需要手动处理
    df["Diff"] = df["Diff"].fillna("N/A")

    # astype(int)：把列强制转为整数类型（Excel 读进来有时是 float）
    # df["列名"] 访问某一列（返回 Series，类似一维数组）
    df["Lane"] = df["Lane"].astype(int)
    df["Area"] = df["Area"].astype(int)
    df["UMC"]  = df["UMC"].astype(int)
    df["CS"]   = df["CS"].astype(int)

    return df   # 返回处理好的 DataFrame


def compute_voltages(df: pd.DataFrame, is_write: bool) -> pd.DataFrame:
    """
    计算每行的电压值和 Margin（裕量）

    【pandas 知识】.apply(函数) 对整列每个元素逐一调用函数，返回新列
        df["列名"] = df["另一列"].apply(某函数)
        等价于：for each cell in 列: result = 某函数(cell)

    参数:
        df       - 包含原始 Vref 编码的 DataFrame
        is_write - True=Write模式用 wr_code_to_mv，False=Read模式用 rd_code_to_mv
    """
    # 三元表达式：变量 = 值A if 条件 else 值B
    # 根据 is_write 选择对应的电压转换函数
    convert = wr_code_to_mv if is_write else rd_code_to_mv

    # 解析三列十六进制编码 → 整数（存为新列）
    df["Trained_Vref_Code"] = df["Trained Vref"].apply(parse_hex)
    df["MinVref_Code"]      = df["Min Vref (Dly)"].apply(parse_vref_from_compound)
    df["MaxVref_Code"]      = df["Max Vref (Dly)"].apply(parse_vref_from_compound)

    # 把编码转为 mV 电压，.round(1) 保留 1 位小数
    df["Trained_Vref_mV"] = df["Trained_Vref_Code"].apply(convert).round(1)
    df["MinVref_mV"]      = df["MinVref_Code"].apply(convert).round(1)
    df["MaxVref_mV"]      = df["MaxVref_Code"].apply(convert).round(1)

    # 计算正向裕量（Trained → Max 还能升多少 mV）
    df["Pos_Margin_mV"] = (df["MaxVref_mV"] - df["Trained_Vref_mV"]).round(1)
    # 计算负向裕量（Trained → Min 还能降多少 mV）
    df["Neg_Margin_mV"] = (df["Trained_Vref_mV"] - df["MinVref_mV"]).round(1)

    return df


def find_min_area(df: pd.DataFrame) -> pd.DataFrame:
    """
    在每个分组 (UMC, CS, Diff) 中，找出 Area 最小的那一行

    【pandas 知识】groupby() + idxmin()：分组后找最小值的行索引
        .groupby(["列A","列B"])  → 按多列分组（类似 SQL GROUP BY）
        ["Area"].idxmin()        → 每组中 Area 最小值所在的行索引（index）
        df.loc[索引列表]          → 按索引取出对应的完整行

    为什么这样做？
        一个 UMC/CS/Diff 组合下有多个 Lane，
        Area 最小的 Lane 代表该组的"最差情况"，最值得关注
    """
    # groupby 按 UMC/CS/Diff 分组，取每组 Area 最小的行索引
    idx = df.groupby(["UMC", "CS", "Diff"])["Area"].idxmin()

    # df.loc[idx] 用这些索引取出对应的完整行
    # .sort_values() 重新排序，让输出更整齐
    # .reset_index(drop=True) 重置行号从 0 开始（drop=True 不保留旧索引）
    return df.loc[idx].sort_values(["UMC", "CS", "Diff"]).reset_index(drop=True)


# ═══════════════════════════════════════════════════════════════════════════
# 输出列定义（列表：有序、可重复的序列，用 [] 表示）
# ═══════════════════════════════════════════════════════════════════════════

# Read sheet 的列标题列表（顺序就是 Excel 中列的顺序）
RD_HEADERS = [
    "UMC", "CS", "Diff", "Lane", "Area",
    "Trained Vref (Hex)", "Trained Vref (mV)",
    "Min Vref (Hex)", "Min Vref (mV)",
    "Max Vref (Hex)", "Max Vref (mV)",
    "Pos Margin (mV)", "Neg Margin (mV)",
]

# Write sheet 的列标题（与 Read 相同结构）
WR_HEADERS = [
    "UMC", "CS", "Diff", "Lane", "Area",
    "Trained Vref (Hex)", "Trained Vref (mV)",
    "Min Vref (Hex)", "Min Vref (mV)",
    "Max Vref (Hex)", "Max Vref (mV)",
    "Pos Margin (mV)", "Neg Margin (mV)",
]


def row_to_values(row: pd.Series, decimal_places: int = 2) -> list:
    """
    把 DataFrame 的一行数据转为 Python 列表（按输出列顺序排好）

    【pandas 知识】pd.Series 就是 DataFrame 的一行或一列（带标签的一维数组）
        row["列名"] 按列名取值

    【Python 知识】函数参数默认值：decimal_places: int = 2
        调用时可以不传这个参数，默认用 2

    参数:
        row           - DataFrame 的一行（pd.Series）
        decimal_places- 小数位数，默认 2

    返回:
        列表，元素顺序对应 RD_HEADERS / WR_HEADERS
    """
    return [
        int(row["UMC"]),            # 强转 int 防止 Excel 读出 float
        int(row["CS"]),
        str(row["Diff"]),           # 保持字符串格式
        int(row["Lane"]),
        int(row["Area"]),
        row["Trained Vref"],        # 保留原始 Hex 字符串
        round(row["Trained_Vref_mV"], decimal_places),  # round(值, 位数) 四舍五入
        hex(row["MinVref_Code"]),   # hex(整数) → '0x...' 字符串
        round(row["MinVref_mV"],    decimal_places),
        hex(row["MaxVref_Code"]),
        round(row["MaxVref_mV"],    decimal_places),
        round(row["Pos_Margin_mV"], decimal_places),
        round(row["Neg_Margin_mV"], decimal_places),
    ]


# ═══════════════════════════════════════════════════════════════════════════
# Excel 样式应用函数
# ═══════════════════════════════════════════════════════════════════════════

def style_header(ws, row_idx: int, col_count: int):
    """
    给指定行应用表头样式（深蓝背景+白色粗体）

    【openpyxl 知识】ws.cell(row=行, column=列) 定位单元格
        行和列都从 1 开始（不是 0）
        .font / .fill / .alignment / .border 设置各种样式

    参数:
        ws        - worksheet 对象（Excel 的一个 sheet）
        row_idx   - 要设置样式的行号
        col_count - 总列数（循环到第几列）
    """
    # range(1, col_count + 1) 生成 1, 2, 3, ... col_count 的整数序列
    for c in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=c)   # 定位单元格
        cell.font      = FONT_HEADER             # 应用字体
        cell.fill      = FILL_HEADER             # 应用背景色
        cell.alignment = ALIGN_C                 # 居中对齐
        cell.border    = THIN_BORDER             # 加边框


def style_data_row(ws, row_idx: int, col_count: int, is_min: bool = False, decimal_format: str = "0.00"):
    """
    给数据行应用样式（普通白色或 min Area 淡黄色高亮）

    参数:
        ws            - worksheet
        row_idx       - 行号
        col_count     - 列数
        is_min        - 是否是最小 Area 行（True=淡黄高亮）
        decimal_format- Excel 数字格式字符串（如 "0.0" 表示 1 位小数）
    """
    # 三元表达式选择背景色
    fill = FILL_MIN if is_min else FILL_WHITE

    for c in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.font      = FONT_BODY
        cell.fill      = fill
        cell.border    = THIN_BORDER

        # 列 1-2（UMC,CS）和列 5+（Area 及后续）居中
        # 列 3-4（Diff, Lane）左对齐
        if c <= 2 or c >= 5:
            cell.alignment = ALIGN_C
        else:
            cell.alignment = ALIGN_L

    # 给电压相关列（第 7,9,11,12,13 列）设置小数格式
    # number_format 是 Excel 内置的数字显示格式，不影响实际值
    for c in [7, 9, 11, 12, 13]:
        ws.cell(row=row_idx, column=c).number_format = decimal_format


# ═══════════════════════════════════════════════════════════════════════════
# Sheet 写入函数
# ═══════════════════════════════════════════════════════════════════════════

def write_sheet(ws, df_min: pd.DataFrame, headers: list, title: str,
                formula_note: str, analysis_notes: list, decimal_places: int = 2):
    """
    写入"汇总 sheet"：只包含每组 min Area 的那一行

    布局（从上到下）:
        第1行: 大标题
        第2行: 公式说明（斜体灰色）
        第3行起: 分析说明文字（可多行）
        空一行
        表头行: 列标题（深蓝背景）
        数据行: 实际数据（淡黄背景，因为全是 min Area）

    参数:
        ws            - worksheet 对象
        df_min        - 只含每组最小 Area 行的 DataFrame
        headers       - 列标题列表
        title         - sheet 大标题文字
        formula_note  - 电压计算公式说明
        analysis_notes- 分析说明（字符串列表，每个元素一行）
        decimal_places- 小数位数

    返回:
        数据结束后的下一行行号（供外部使用）
    """
    col_count = len(headers)   # len() 获取列表长度

    # f-string 动态构建 Excel 数字格式：decimal_places=1 → "0.0"
    # f"0.{'0' * decimal_places}" ：'0' * 1 = '0'，所以结果是 "0.0"
    decimal_format = f"0.{'0' * decimal_places}"

    # ── 写入标题（第 1 行）──
    ws.cell(row=1, column=1, value=title)       # value= 设置单元格值
    ws.cell(row=1, column=1).font = FONT_TITLE  # 单独设置字体（大标题样式）

    # ── 写入公式说明（第 2 行）──
    ws.cell(row=2, column=1, value=formula_note)
    ws.cell(row=2, column=1).font = Font(name="Arial", size=9, italic=True, color="666666")
    # 这里直接 new 一个 Font 对象而不用常量，因为只用一次

    # ── 写入分析说明（第 3 行开始，可能多行）──
    current_row = 3  # 从第 3 行开始写说明
    for note in analysis_notes:  # for...in 遍历列表
        ws.cell(row=current_row, column=1, value=note)
        ws.cell(row=current_row, column=1).font = Font(name="Arial", size=9, color="444444")
        current_row += 1   # 等同于 current_row = current_row + 1

    # ── 写入表头（说明之后空一行）──
    header_row = current_row + 1   # 空一行再写表头
    for ci, h in enumerate(headers, 1):
        # enumerate(列表, 起始值) 同时获取索引和值
        # ci 从 1 开始（列号），h 是对应的标题文字
        ws.cell(row=header_row, column=ci, value=h)
    style_header(ws, header_row, col_count)   # 应用表头样式

    # ── 写入数据行 ──
    for ri, (_, row) in enumerate(df_min.iterrows()):
        # df.iterrows() 遍历 DataFrame，每次返回 (行索引, 行数据)
        # (_, row) 中 _ 表示"我不关心行索引"（约定用 _ 丢弃不需要的变量）
        # ri 从 0 开始，是循环计数器
        excel_row = header_row + 1 + ri   # 数据从表头下一行开始

        values = row_to_values(row, decimal_places)   # 把行数据转为列表

        for ci, v in enumerate(values, 1):  # 遍历列表，ci=列号，v=值
            ws.cell(row=excel_row, column=ci, value=v)

        # 汇总 sheet 全是 min Area 行，所以 is_min=True
        style_data_row(ws, excel_row, col_count, is_min=True, decimal_format=decimal_format)

    # ── 设置列宽 ──
    # 列宽列表，顺序对应第 1, 2, 3, ... 列
    widths = [6, 5, 6, 6, 7, 18, 16, 14, 14, 14, 14, 15, 15]

    # enumerate(widths, 1) → (1,6), (2,5), (3,6) ...
    for i, w in enumerate(widths, 1):
        # get_column_letter(1)='A', get_column_letter(2)='B' ...
        ws.column_dimensions[get_column_letter(i)].width = w

    return header_row + 1 + len(df_min)   # 返回数据区域结束后的行号


def write_detail_sheet(ws, df_full: pd.DataFrame, title: str,
                       formula_note: str, analysis_notes: list, decimal_places: int = 2):
    """
    写入"详细 sheet"：包含全部 Lane 数据，min Area 行用淡黄色高亮

    与 write_sheet 的区别:
        - df_full 包含所有 Lane（不只是 min Area）
        - 需要先计算出哪些行是 min Area，写入时做高亮区分

    参数同 write_sheet，但接收完整 DataFrame 而非筛选后的
    """
    headers = [   # 局部变量（函数内部定义，与全局的 RD_HEADERS 内容相同）
        "UMC", "CS", "Diff", "Lane", "Area",
        "Trained Vref (Hex)", "Trained Vref (mV)",
        "Min Vref (Hex)", "Min Vref (mV)",
        "Max Vref (Hex)", "Max Vref (mV)",
        "Pos Margin (mV)", "Neg Margin (mV)",
    ]
    col_count = len(headers)
    decimal_format = f"0.{'0' * decimal_places}"

    # 预先计算所有 min Area 行的原始索引，存入 set（集合）
    # set 的特点：无序、不重复，查找速度比 list 快（O(1) vs O(n)）
    # 这里用 set 是为了后面 in 查询时速度更快
    min_indices = set(df_full.groupby(["UMC", "CS", "Diff"])["Area"].idxmin())

    # 写标题、公式说明、分析说明（逻辑同 write_sheet）
    ws.cell(row=1, column=1, value=title)
    ws.cell(row=1, column=1).font = FONT_TITLE
    ws.cell(row=2, column=1, value=formula_note)
    ws.cell(row=2, column=1).font = Font(name="Arial", size=9, italic=True, color="666666")

    current_row = 3
    for note in analysis_notes:
        ws.cell(row=current_row, column=1, value=note)
        ws.cell(row=current_row, column=1).font = Font(name="Arial", size=9, color="444444")
        current_row += 1

    header_row = current_row + 1
    for ci, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=ci, value=h)
    style_header(ws, header_row, col_count)

    # 按 UMC → CS → Diff → Lane 排序，便于阅读
    # .reset_index() 重置索引（注意：不加 drop=True，保留原 index 列供后续判断）
    df_sorted = df_full.sort_values(["UMC", "CS", "Diff", "Lane"]).reset_index()

    for ri, (_, row) in enumerate(df_sorted.iterrows()):
        excel_row = header_row + 1 + ri
        values = row_to_values(row, decimal_places)
        for ci, v in enumerate(values, 1):
            ws.cell(row=excel_row, column=ci, value=v)

        # row["index"] 是排序前的原始行号
        # 用 in 判断是否在 min_indices 集合中（即是否是最小 Area 行）
        is_min = row["index"] in min_indices
        style_data_row(ws, excel_row, col_count, is_min=is_min, decimal_format=decimal_format)

    widths = [6, 5, 6, 6, 7, 18, 16, 14, 14, 14, 14, 15, 15]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ═══════════════════════════════════════════════════════════════════════════
# 主流程函数
# ═══════════════════════════════════════════════════════════════════════════

def main(input_path: str):
    """
    程序主逻辑，按顺序执行:
        1. 验证文件存在
        2. 读取 Rd/Wr 两个 sheet
        3. 计算电压和 Margin
        4. 找出每组 min Area 行
        5. 生成分析 Excel（4 个 sheet）
        6. 在控制台打印预览

    参数:
        input_path - 原始 MBIST Excel 文件路径
    """

    # ── 1. 验证文件 ──
    if not os.path.isfile(input_path):   # os.path.isfile() 检查文件是否存在
        print(f"[ERROR] 文件不存在: {input_path}")
        sys.exit(1)   # sys.exit(1) 立即终止程序，返回错误码 1（0 表示正常退出）

    print(f"[INFO] 读取: {input_path}")   # f-string：f"...{变量}..." 嵌入变量值

    # ── 2. 读取 Excel 的两个 sheet ──
    df_rd = load_sheet(input_path, "Rd")   # Read 数据（接收返回的 DataFrame）
    df_wr = load_sheet(input_path, "Wr")   # Write 数据
    print(f"[INFO] Rd: {len(df_rd)} rows,  Wr: {len(df_wr)} rows")

    # ── 3. 计算电压和 Margin ──
    df_rd = compute_voltages(df_rd, is_write=False)   # Read: 用 rd_code_to_mv
    df_wr = compute_voltages(df_wr, is_write=True)    # Write: 用 wr_code_to_mv

    # ── 4. 筛选每组最小 Area ──
    rd_min = find_min_area(df_rd)
    wr_min = find_min_area(df_wr)
    print(f"[INFO] Rd min-area 组数: {len(rd_min)},  Wr min-area 组数: {len(wr_min)}")

    # ── 5. 计算统计数据（用于说明文字）──
    rd_worst_area = rd_min["Area"].min()              # 整列最小值
    rd_worst_row  = rd_min.loc[rd_min["Area"].idxmin()]  # 最小值所在的完整行
    wr_worst_area = wr_min["Area"].min()
    wr_worst_row  = wr_min.loc[wr_min["Area"].idxmin()]

    # ── 6. 构建输出文件路径 ──
    # os.path.splitext("abc.xlsx") → ("abc", ".xlsx")，[0] 取文件名不含扩展名
    # os.path.basename() 取路径最后的文件名（去掉目录部分）
    base = os.path.splitext(os.path.basename(input_path))[0]

    # os.path.dirname(os.path.abspath(__file__)) 获取当前脚本所在目录
    # os.path.join() 拼接路径（自动处理 / 或 \ 分隔符）
    out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), f"{base}_analysis.xlsx")

    # ── 7. 创建 Excel 工作簿 ──
    wb = Workbook()   # 新建空工作簿（自动含一个默认 sheet）

    # ──── Sheet 1: Rd_MinArea（Read 每组最小 Area 汇总）────
    ws = wb.active          # wb.active 获取当前活动 sheet（默认第一个）
    ws.title = "Rd_MinArea" # 重命名 sheet

    # 构造说明文字列表（用 f-string 嵌入实际数据）
    rd_notes = [
        f"说明: 本表显示每组 (UMC/CS/Diff) 中 Area 最小的 Lane，共 {len(rd_min)} 组",
        f"最小 Area: {rd_worst_area}  (UMC{rd_worst_row['UMC']} CS{rd_worst_row['CS']} Diff={rd_worst_row['Diff']} Lane{rd_worst_row['Lane']})",
        "Area = Vref × Delay shmoo 测试的通过区域面积（单位：步进值数量）",
        "Pos/Neg Margin = 电压向上/向下的裕量 (mV)",
    ]
    write_sheet(ws, rd_min, RD_HEADERS,
        title="Read — 每组最小 Area Lane 汇总",
        formula_note="电压公式: V(mV) = VDDQ × Code[8:0] / 512,  VDDQ = 500 mV",
        analysis_notes=rd_notes,
        decimal_places=1)

    # ──── Sheet 2: Wr_MinArea（Write 每组最小 Area 汇总）────
    ws = wb.create_sheet("Wr_MinArea")   # create_sheet() 新建并命名 sheet
    wr_notes = [
        f"说明: 本表显示每组 (UMC/CS) 中 Area 最小的 Lane，共 {len(wr_min)} 组",
        f"最小 Area: {wr_worst_area}  (UMC{wr_worst_row['UMC']} CS{wr_worst_row['CS']} Lane{wr_worst_row['Lane']})",
        "Area = Vref × Delay shmoo 测试的通过区域面积（单位：步进值数量）",
        "Pos/Neg Margin = 电压向上/向下的裕量 (mV)",
    ]
    write_sheet(ws, wr_min, WR_HEADERS,
        title="Write — 每组最小 Area Lane 汇总",
        formula_note="电压公式: 百分比(%) = 10.0 + 0.5 × OP[6:0],  V(mV) = 百分比% × VDDQ,  VDDQ = 500 mV",
        analysis_notes=wr_notes,
        decimal_places=1)

    # ──── Sheet 3: Rd_Detail（Read 全部数据）────
    ws = wb.create_sheet("Rd_Detail")
    rd_detail_notes = [
        f"说明: 本表包含所有 {len(df_rd)} 个 Read lane 的完整数据",
        "淡黄色行 = 该组 (UMC/CS/Diff) 中 Area 最小的 lane",
        "数据已按 UMC → CS → Diff → Lane 排序，便于对比分析",
    ]
    write_detail_sheet(ws, df_rd,
        title="Read — 全部数据（淡黄色 = 各组 Min Area）",
        formula_note="电压公式: V(mV) = VDDQ × Code[8:0] / 512,  VDDQ = 500 mV",
        analysis_notes=rd_detail_notes,
        decimal_places=1)

    # ──── Sheet 4: Wr_Detail（Write 全部数据）────
    ws = wb.create_sheet("Wr_Detail")
    wr_detail_notes = [
        f"说明: 本表包含所有 {len(df_wr)} 个 Write lane 的完整数据",
        "淡黄色行 = 该组 (UMC/CS) 中 Area 最小的 lane",
        "数据已按 UMC → CS → Lane 排序，便于对比分析",
    ]
    write_detail_sheet(ws, df_wr,
        title="Write — 全部数据（淡黄色 = 各组 Min Area）",
        formula_note="电压公式: 百分比(%) = 10.0 + 0.5 × OP[6:0],  V(mV) = 百分比% × VDDQ,  VDDQ = 500 mV",
        analysis_notes=wr_detail_notes,
        decimal_places=1)

    # ── 8. 保存文件 ──
    wb.save(out_path)   # 将 Workbook 写入磁盘
    print(f"[DONE] 输出写入: {out_path}")

    # ── 9. 控制台打印预览 ──
    print("\n" + "=" * 80)   # "=" * 80 把字符串重复 80 次（分隔线）
    print("  READ  — Min Area per (UMC, CS, Diff)")
    print("=" * 80)
    # df[列名列表] 选取多列，.to_string(index=False) 打印为文本（不显示行号）
    print(rd_min[["UMC","CS","Diff","Lane","Area",
                  "Trained Vref","Trained_Vref_mV",
                  "MinVref_Code","MinVref_mV",
                  "MaxVref_Code","MaxVref_mV",
                  "Pos_Margin_mV","Neg_Margin_mV"]].to_string(index=False))

    print("\n" + "=" * 80)
    print("  WRITE — Min Area per (UMC, CS)")
    print("=" * 80)
    print(wr_min[["UMC","CS","Diff","Lane","Area",
                  "Trained Vref","Trained_Vref_mV",
                  "MinVref_Code","MinVref_mV",
                  "MaxVref_Code","MaxVref_mV",
                  "Pos_Margin_mV","Neg_Margin_mV"]].to_string(index=False))

    return out_path   # 返回输出文件路径（供 start.bat 里的 Step 2 使用）


# ═══════════════════════════════════════════════════════════════════════════
# 【Python 基础】脚本入口：__name__ == "__main__"
#
#   Python 文件有两种运行方式：
#     A) 直接运行：python analyze_mbist.py abc.xlsx
#        此时 __name__ 的值 = "__main__"，if 条件为 True，执行下面的代码
#
#     B) 被其他文件 import：from analyze_mbist import main
#        此时 __name__ 的值 = "analyze_mbist"，if 条件为 False，不执行
#
#   这个惯用写法的目的：让文件既可以直接运行，又可以被其他模块导入
# ═══════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    # sys.argv 是命令行参数列表
    # sys.argv[0] = 脚本名本身（"analyze_mbist.py"）
    # sys.argv[1] = 第一个参数（Excel 文件路径）
    # len(sys.argv) < 2 说明用户没有传文件路径参数
    if len(sys.argv) < 2:
        print("Usage:  python analyze_mbist.py <xlsx_path>")
        print("Example: python analyze_mbist.py gpt1_mbistparse-2026-01-27--13-51-35.xlsx")
        sys.exit(1)   # 打印用法提示并退出

    main(sys.argv[1])   # 把第一个参数（文件路径）传给 main() 函数
