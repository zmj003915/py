#!/usr/bin/env python3
# ╔══════════════════════════════════════════════════════════════════════════╗
# ║          mbist_ai_analyzer.py  — 详细注释学习版                          ║
# ║  功能: 读取 analyze_mbist.py 生成的分析 xlsx                             ║
# ║        → 调用 DeepSeek AI API                                            ║
# ║        → 提供交互式命令行对话，让 AI 解读 MBIST 测试数据                  ║
# ╚══════════════════════════════════════════════════════════════════════════╝

# ─────────────────────────────────────────────────────────────────────────
# 【Python 基础】导入模块
# ─────────────────────────────────────────────────────────────────────────
import os           # 操作系统接口：文件路径、环境变量
import sys          # 系统接口：命令行参数、退出程序
import json         # JSON 序列化/反序列化（本文件实际未用到，但保留以备扩展）
import configparser # 读写 .ini 配置文件（就是 config.ini 那个格式）
import pandas as pd # 表格数据处理
from openai import OpenAI
# OpenAI 官方 Python 库
# DeepSeek API 与 OpenAI 接口兼容（格式相同），所以直接复用这个库
# 只需要把 base_url 改成 DeepSeek 的服务器地址即可


# ═══════════════════════════════════════════════════════════════════════════
# 常量定义
# ═══════════════════════════════════════════════════════════════════════════

DEEPSEEK_BASE_URL = "https://api.deepseek.com"   # DeepSeek API 服务器地址
DEFAULT_MODEL = "deepseek-chat"
# 可选模型:
#   "deepseek-chat"     - 速度快，适合日常分析（推荐）
#   "deepseek-reasoner" - 深度推理，更准确但慢

# ─────────────────────────────────────────────────────────────────────────
# 【Python 知识】__file__ 变量
#   __file__ 是 Python 内置变量，值为当前脚本的文件路径
#   os.path.abspath(__file__)  → 转为绝对路径
#   os.path.dirname(...)       → 取目录部分（去掉文件名）
#
#   例如脚本在 C:\mbist\mbist_ai_analyzer.py
#   _SCRIPT_DIR = "C:\mbist"
# ─────────────────────────────────────────────────────────────────────────
_SCRIPT_DIR  = os.path.dirname(os.path.abspath(__file__))
_CONFIG_FILE = os.path.join(_SCRIPT_DIR, "config.ini")   # config.ini 完整路径


# ═══════════════════════════════════════════════════════════════════════════
# API Key 获取函数
# ═══════════════════════════════════════════════════════════════════════════

def _resolve_api_key() -> str:
    """
    按优先级从三个来源获取 DeepSeek API Key:
        1. 环境变量 DEEPSEEK_API_KEY（最高优先级，适合服务器部署）
        2. config.ini 文件（用户手动填写或上次运行时自动保存）
        3. 交互式输入（都没有时，提示用户在终端输入）

    返回:
        有效的 API Key 字符串（以 sk- 开头）
    """

    # ──── 来源 1: 环境变量 ────────────────────────────────────────────────
    # os.environ 是一个字典，存储所有系统环境变量
    # .get("键", 默认值) 取值，键不存在时返回默认值（这里是空字符串 ""）
    # .strip() 去掉前后空白字符
    key = os.environ.get("DEEPSEEK_API_KEY", "").strip()
    if key:   # 非空字符串在 Python 中视为 True
        return key   # 找到了就直接返回，不再往下走

    # ──── 来源 2: config.ini 文件 ─────────────────────────────────────────
    # configparser 是 Python 标准库，专门用来读写 .ini 格式配置文件
    # .ini 格式示例:
    #   [section名]
    #   key = value
    cfg = configparser.ConfigParser()

    if os.path.isfile(_CONFIG_FILE):   # 先检查文件是否存在
        # .read() 读取配置文件（encoding 指定编码，中文用 utf-8）
        cfg.read(_CONFIG_FILE, encoding="utf-8")

        # cfg.get("section", "key", fallback=默认值)
        # 取 [deepseek] 下的 api_key 值，若不存在则返回 ""
        key = cfg.get("deepseek", "api_key", fallback="").strip()

        # 检查 key 有效：非空 且 不是占位符文字
        if key and key != "请填入你的Key":
            return key   # 找到有效 Key，直接返回

    # ──── 来源 3: 交互式输入 ──────────────────────────────────────────────
    # 走到这里说明前两个来源都没有有效 Key
    print("=" * 70)
    print("  未找到 DeepSeek API Key")
    print("  获取地址: https://platform.deepseek.com/api_keys")
    print("=" * 70)

    # while True 死循环，直到用户输入有效 Key 才 break 跳出
    while True:
        # input("提示文字") 在终端等待用户输入，返回输入的字符串
        key = input("  请粘贴 API Key 后按 Enter: ").strip()

        # 简单格式验证：Key 必须以 "sk-" 开头，且长度 > 10
        if key.startswith("sk-") and len(key) > 10:
            break   # 格式正确，跳出循环
        print("  ✗ 格式不对，Key 应以 sk- 开头，请重试")

    # 把新输入的 Key 保存到 config.ini，下次不用再输入
    # cfg["section"] = {key: value} 语法设置配置项
    cfg["deepseek"] = {"api_key": key, "model": DEFAULT_MODEL}

    # open(路径, 模式, encoding) 打开文件
    # "w" = write 模式（覆盖写入），with 语句自动关闭文件（无需手动 .close()）
    with open(_CONFIG_FILE, "w", encoding="utf-8") as f:
        cfg.write(f)   # 把 cfg 内容写入文件

    print(f"  ✓ Key 已保存到 config.ini，下次无需重复输入\n")
    return key


# ─────────────────────────────────────────────────────────────────────────
# 【Python 知识】模块级代码（不在函数里的代码）在 import 时就会执行
#   这一行在模块加载时立即调用 _resolve_api_key()，获取并存储 API Key
#   之后其他函数通过 DEEPSEEK_API_KEY 这个全局变量访问它
# ─────────────────────────────────────────────────────────────────────────
DEEPSEEK_API_KEY = _resolve_api_key()


# ═══════════════════════════════════════════════════════════════════════════
# 数据读取和格式化函数
# ═══════════════════════════════════════════════════════════════════════════

def load_mbist_results(xlsx_path: str) -> dict:
    """
    读取 MBIST 分析结果 Excel 的所有 sheet

    【Python 知识】dict（字典）：键值对集合，用 {} 表示
        {"sheet名": DataFrame对象, ...}
        通过 d[key] 或 d.get(key) 访问

    返回:
        字典，key=sheet名称，value=对应的 DataFrame
    """
    try:
        # ─ try/except：异常处理 ──────────────────────────────────────────
        # try 块中的代码如果出错（抛出异常），会跳到 except 块处理
        # 不加 try/except 的话，出错会直接崩溃并打印乱长的错误信息
        # ────────────────────────────────────────────────────────────────

        # pd.ExcelFile() 打开 Excel 文件（不立即读取数据，只是建立连接）
        xls = pd.ExcelFile(xlsx_path)

        results = {}   # 空字典，准备存放各 sheet 的数据

        # xls.sheet_names 返回所有 sheet 名称的列表
        for sheet_name in xls.sheet_names:
            # 读取每个 sheet 的 DataFrame
            df = pd.read_excel(xls, sheet_name=sheet_name)

            # 自动查找真正的表头行（跳过前面的标题/说明行）
            # analyze_mbist.py 输出的 Excel 前几行是标题文字，第一个数据列是 "UMC"
            for i in range(len(df)):
                # df.iloc[行, 列] 按位置（数字索引）取值（区别于 df.loc 按标签取值）
                # 检查第 0 列的值是否包含 "UMC"
                if df.iloc[i, 0] == "UMC" or (isinstance(df.iloc[i, 0], str) and "UMC" in df.iloc[i, 0]):
                    # isinstance(变量, 类型) 检查变量是否是指定类型
                    # 找到表头行后，用 skiprows 参数重新读取，跳过前 i 行
                    df = pd.read_excel(xls, sheet_name=sheet_name, skiprows=i)
                    break   # break 跳出 for 循环

            results[sheet_name] = df   # 存入字典

        return results

    except Exception as e:
        # Exception 是所有异常的基类，e 是异常对象（包含错误信息）
        print(f"错误: 无法读取文件 {xlsx_path}")
        print(f"详情: {e}")
        sys.exit(1)   # 发生异常则退出程序


def format_data_for_ai(results: dict) -> str:
    """
    将 DataFrame 数据格式化为 AI 能理解的纯文本字符串

    为什么要格式化？
        AI（DeepSeek）的输入是文本，不能直接传 DataFrame 对象
        需要把表格转为文字描述，让 AI 能"读懂"数据

    返回:
        多行文本字符串，包含 Read/Write 的数据表格和统计信息
    """
    output = []   # 用列表收集各段文字，最后 join 成一个字符串（比 += 拼接效率高）

    # ── 查找 Read sheet ────────────────────────────────────────────────────
    # 自动识别：sheet 名含 'rd' 或 'read'（不区分大小写，用 .lower()）
    rd_sheet = None   # None 是 Python 的"空值"（类似其他语言的 null）
    for key in results.keys():   # dict.keys() 返回所有键
        if 'rd' in key.lower() or 'read' in key.lower():
            rd_sheet = key
            break   # 找到第一个匹配就停止

    if rd_sheet:   # None 在 if 中视为 False，非 None 视为 True
        df = results[rd_sheet]   # 取出对应的 DataFrame

        # 向 output 列表追加文本块
        output.append("=" * 80)
        output.append("READ - 每组最小 Area Lane 汇总")
        output.append("=" * 80)
        output.append("电压公式: V(mV) = VDDQ × Code[8:0] / 512, VDDQ = 500mV\n")

        # df.to_string(index=False) 把 DataFrame 转为文本表格（不显示行号）
        output.append(df.to_string(index=False))
        output.append("\n")

        # 添加统计摘要（让 AI 快速了解数据范围）
        output.append("Read 关键统计:")
        output.append(f"  - 总组数: {len(df)}")   # len(df) 返回 DataFrame 的行数

        # 'Area' in df.columns 检查列名是否存在（防止 KeyError 报错）
        if 'Area' in df.columns:
            output.append(f"  - 最小 Area: {df['Area'].min()}")   # .min() 求最小值
            output.append(f"  - 最大 Area: {df['Area'].max()}")   # .max() 求最大值
            output.append(f"  - 平均 Area: {df['Area'].mean():.1f}")
            # .mean() 求平均值
            # :.1f 是 f-string 的格式说明符，表示保留 1 位小数（f = float）

        if 'Pos Margin (mV)' in df.columns:
            output.append(f"  - Pos Margin 范围: {df['Pos Margin (mV)'].min():.1f} ~ {df['Pos Margin (mV)'].max():.1f} mV")
            output.append(f"  - Neg Margin 范围: {df['Neg Margin (mV)'].min():.1f} ~ {df['Neg Margin (mV)'].max():.1f} mV")
        output.append("\n")

    # ── 查找 Write sheet（逻辑同 Read）────────────────────────────────────
    wr_sheet = None
    for key in results.keys():
        if 'wr' in key.lower() or 'write' in key.lower():
            wr_sheet = key
            break

    if wr_sheet:
        df = results[wr_sheet]
        output.append("=" * 80)
        output.append("WRITE - 每组最小 Area Lane 汇总")
        output.append("=" * 80)
        output.append("电压公式: 百分比(%) = 10.0 + 0.5 × OP[6:0], V(mV) = 百分比% × VDDQ, VDDQ = 500mV\n")
        output.append(df.to_string(index=False))
        output.append("\n")

        output.append("Write 关键统计:")
        output.append(f"  - 总组数: {len(df)}")
        if 'Area' in df.columns:
            output.append(f"  - 最小 Area: {df['Area'].min()}")
            output.append(f"  - 最大 Area: {df['Area'].max()}")
            output.append(f"  - 平均 Area: {df['Area'].mean():.1f}")
        if 'Pos Margin (mV)' in df.columns:
            output.append(f"  - Pos Margin 范围: {df['Pos Margin (mV)'].min():.1f} ~ {df['Pos Margin (mV)'].max():.1f} mV")
            output.append(f"  - Neg Margin 范围: {df['Neg Margin (mV)'].min():.1f} ~ {df['Neg Margin (mV)'].max():.1f} mV")
        output.append("\n")

    # ── 兜底：没找到任何数据时给出调试信息 ───────────────────────────────
    if not output:   # 空列表视为 False，not [] → True
        output.append("警告: 未找到 Read/Write 数据")
        output.append(f"可用的 sheet: {list(results.keys())}")
        # list(dict.keys()) 把 dict_keys 对象转为普通列表，print 更友好

    # "\n".join(列表) 把列表中的字符串用换行符拼接成一个大字符串
    # 比循环 += 效率更高
    return "\n".join(output)


# ═══════════════════════════════════════════════════════════════════════════
# DeepSeek AI 交互类
# ═══════════════════════════════════════════════════════════════════════════

class DeepSeekAnalyzer:
    """
    封装与 DeepSeek API 的所有交互逻辑

    【Python 知识】class（类）：面向对象编程的基本单元
        类 = 数据（属性）+ 操作（方法）的打包
        self = 实例自身的引用（类似其他语言的 this）
        __init__ = 构造函数，创建对象时自动调用

    使用方式:
        analyzer = DeepSeekAnalyzer(api_key)   # 创建实例（调用 __init__）
        analyzer.set_data_context(data)        # 设置数据
        response = analyzer.get_response()     # 获取 AI 回复
    """

    def __init__(self, api_key: str, base_url: str = DEEPSEEK_BASE_URL):
        """
        构造函数：初始化 AI 客户端和对话历史

        参数:
            api_key  - DeepSeek API Key
            base_url - API 服务器地址（默认 DeepSeek 官方）
        """
        # OpenAI() 创建 API 客户端对象
        # base_url 改为 DeepSeek 地址，使 OpenAI SDK 对接 DeepSeek 服务
        self.client = OpenAI(api_key=api_key, base_url=base_url)
        # self.xxx 创建实例属性（每个对象独立拥有）

        self.conversation_history = []   # 对话历史列表（空列表开始）
        # DeepSeek/OpenAI API 的多轮对话原理：
        #   每次请求都要把完整历史带上，API 才能理解"上下文"
        #   [{"role": "user", "content": "..."}, {"role": "assistant", "content": "..."}, ...]

        self.data_context = ""   # 数据上下文文本（空字符串开始）

    def set_data_context(self, data_text: str):
        """
        初始化对话：设置 MBIST 数据上下文和 AI 角色定义

        【AI API 知识】消息角色（role）:
            "system"    - 系统提示：定义 AI 的角色、背景知识、行为规范
                          用户不可见，是给 AI 的"幕后指令"
            "user"      - 用户消息（人类说的话）
            "assistant" - AI 回复（上一轮 AI 说的话）

        多轮对话时需要把完整历史传给 API，AI 才知道"之前聊了什么"
        """
        self.data_context = data_text

        # system 消息：定义 AI 是谁、懂什么、怎么回答
        system_message = {
            "role": "system",
            "content": (
                "你是一个专业的 DRAM MBIST (Memory Built-In Self-Test) 测试数据分析专家。"
                "你的任务是帮助工程师分析 Read/Write Vref margin 测试结果，识别问题，给出建议。\n\n"
                "背景知识:\n"
                "- Area: Vref × Delay shmoo 测试的通过区域面积，越大越好\n"
                "- Pos/Neg Margin: 电压向上/下的裕量 (mV)，表示 Vref 的调整空间\n"
                "- Read 使用 RxVrefDac (9-bit), Write 使用 VrefDQ (7-bit JEDEC)\n"
                "- UMC/CS/Diff/Lane: 芯片内存控制器的层级结构\n\n"
                "请用中文回答，专业、简洁、有针对性。"
                # 括号内多个字符串会自动拼接（Python 特性）
            )
        }

        # 初始化对话历史：第一条是角色定义，第二条是数据上下文
        self.conversation_history = [
            system_message,
            {
                "role": "system",
                # f-string 把数据内容嵌入提示词
                "content": f"以下是本次 MBIST 原始测试数据，请基于这些数据回答问题：\n\n{self.data_context}"
            }
        ]

    def add_user_message(self, message: str):
        """
        向对话历史追加一条用户消息

        【Python 知识】list.append(元素) 在列表末尾添加元素（原地修改）
        """
        self.conversation_history.append({
            "role": "user",
            "content": message
        })

    def get_response(self, model: str = DEFAULT_MODEL) -> str:
        """
        调用 DeepSeek API，获取 AI 对当前对话的回复

        流程:
            1. 把完整对话历史发给 API
            2. API 返回 AI 的回复文本
            3. 把回复追加到对话历史（下次调用时 AI 能"记住"）

        参数:
            model - 使用的模型名称

        返回:
            AI 回复的文本字符串，出错时返回错误描述
        """
        try:
            # client.chat.completions.create() 是核心 API 调用
            # 这是标准的 OpenAI Chat Completions API 格式
            response = self.client.chat.completions.create(
                model=model,                              # 指定模型
                messages=self.conversation_history,       # 完整对话历史
                temperature=0.7,
                # temperature：控制回复的"随机性"
                # 0.0 = 完全确定性（每次相同输入得到相同输出）
                # 1.0 = 高创意/随机（适合创意写作）
                # 0.7 = 平衡（专业分析的常用值）
                max_tokens=4000,
                # max_tokens：限制回复的最大 token 数（大约 1 token ≈ 1.5 个中文字）
            )

            # 从响应对象中提取 AI 回复的文本
            # response.choices[0].message.content 是固定的取值路径（OpenAI API 规范）
            # choices[0] = 第一个（也是唯一一个）候选回复
            assistant_message = response.choices[0].message.content

            # 把 AI 的回复也加入历史，下次对话时 AI 能看到自己说过什么
            self.conversation_history.append({
                "role": "assistant",
                "content": assistant_message
            })

            return assistant_message

        except Exception as e:
            # API 调用失败（网络问题、Key 无效、余额不足等）时返回错误信息
            # 不让程序崩溃，而是优雅地返回错误文字
            return f"错误: API 调用失败 - {str(e)}"

    def analyze_summary(self) -> str:
        """
        自动生成 MBIST 数据分析报告（无需用户手动提问）

        流程:
            1. 构造一个详细的分析提示词（prompt）
            2. 作为"用户消息"发给 AI
            3. 返回 AI 生成的分析报告

        返回:
            AI 生成的分析报告文本
        """
        # 多行字符串（三引号 '''...''' 或 """..."""）
        # 包含换行符，适合写长文本
        prompt = f"""请基于以下 MBIST 测试数据，生成一份简洁的分析报告，包括：

1. **整体评估**: Read/Write 的 margin 情况是否健康
2. **风险识别**: 找出 Area 最小、Margin 最窄的 lane，指出潜在风险
3. **UMC 对比**: 不同 UMC 之间的性能差异
4. **改进建议**: 针对性的优化建议（如需调整 Vref training）

数据如下:
{self.data_context}

请用专业但易懂的语言，重点突出问题和建议。
"""
        # f-string 中用 {self.data_context} 把数据嵌入 prompt

        self.add_user_message(prompt)   # 把 prompt 加入对话历史
        return self.get_response()      # 调用 API 获取回复


# ═══════════════════════════════════════════════════════════════════════════
# 交互式命令行界面函数
# ═══════════════════════════════════════════════════════════════════════════

def print_header():
    """打印欢迎界面和命令帮助"""
    print("\n" + "=" * 80)
    print("  MBIST 智能分析助手 (powered by DeepSeek)")
    print("=" * 80)
    print("命令:")
    print("  summary  - 自动生成分析总结")
    print("  data     - 显示原始数据")
    print("  help     - 显示帮助")
    print("  quit/exit - 退出")
    print("  其他输入 - 自由提问（例如：哪个 UMC 的 margin 最差？）")
    print("=" * 80 + "\n")


def interactive_mode(analyzer: DeepSeekAnalyzer, results: dict):
    """
    交互式对话主循环

    【Python 知识】while True 无限循环：
        持续运行直到用户输入 quit/exit，或按 Ctrl+C

    参数:
        analyzer - DeepSeekAnalyzer 实例（已加载数据）
        results  - 原始 DataFrame 字典（用于 'data' 命令显示）
    """
    print_header()

    # 主循环
    while True:
        try:
            # input("提示") 显示提示符并等待用户输入
            # .strip() 去除首尾空白（处理用户多打了空格的情况）
            user_input = input("\n你> ").strip()

            if not user_input:   # 用户只按了 Enter（空输入）→ 跳过
                continue   # continue 跳过本次循环剩余代码，进入下一次循环

            # ── 退出命令 ──────────────────────────────────────────────────
            # .lower() 转小写，实现大小写不敏感的命令匹配
            # in [...] 检查是否在列表中
            if user_input.lower() in ["quit", "exit", "q"]:
                print("\n再见！")
                break   # break 跳出 while 循环，程序结束

            # ── help 命令 ─────────────────────────────────────────────────
            if user_input.lower() == "help":
                print_header()
                continue

            # ── data 命令：显示格式化后的原始数据 ────────────────────────
            if user_input.lower() == "data":
                print("\n" + analyzer.data_context)
                continue

            # ── summary 命令：触发自动分析 ────────────────────────────────
            if user_input.lower() == "summary":
                print("\nAI> 正在生成分析报告...\n")
                response = analyzer.analyze_summary()   # 调用自动分析方法
                print(f"AI> {response}\n")
                continue

            # ── 自由提问：直接转发给 AI ────────────────────────────────────
            analyzer.add_user_message(user_input)   # 添加到对话历史
            print("\nAI> 思考中...\n")
            response = analyzer.get_response()       # 调用 API
            print(f"AI> {response}\n")

        except KeyboardInterrupt:
            # 用户按 Ctrl+C 时触发 KeyboardInterrupt 异常
            # 这里捕获它，优雅地退出而不是打印红色报错
            print("\n\n再见！")
            break

        except Exception as e:
            # 捕获其他所有异常（网络断了、API 报错等），打印提示但不崩溃
            print(f"\n错误: {e}")


# ═══════════════════════════════════════════════════════════════════════════
# 主函数
# ═══════════════════════════════════════════════════════════════════════════

def main():
    """
    程序入口：串联所有模块

    完整流程:
        1. 验证命令行参数（必须提供 xlsx 文件路径）
        2. 检查文件是否存在
        3. 读取分析 Excel 的所有 sheet → results 字典
        4. 把表格数据格式化为 AI 可读的文本
        5. 创建 DeepSeekAnalyzer 实例并初始化 AI 上下文
        6. 进入交互式对话循环
    """

    # ── 参数验证 ────────────────────────────────────────────────────────────
    # sys.argv 示例: ["mbist_ai_analyzer.py", "data_analysis.xlsx"]
    # sys.argv[0] 永远是脚本名，sys.argv[1] 才是第一个用户参数
    if len(sys.argv) < 2:
        print("使用方法: python mbist_ai_analyzer.py <mbist_analysis.xlsx>")
        print("示例: python mbist_ai_analyzer.py mbist_analysis.xlsx")
        sys.exit(1)   # 没有参数则打印用法并退出

    xlsx_path = sys.argv[1]   # 取第一个参数作为文件路径

    if not os.path.isfile(xlsx_path):
        print(f"错误: 文件不存在 - {xlsx_path}")
        sys.exit(1)

    # ── 加载数据（显示进度提示）────────────────────────────────────────────
    print("\n[1/3] 加载 MBIST 测试数据...")
    results = load_mbist_results(xlsx_path)    # 读取所有 sheet → 字典
    print(f"      读取到 {len(results)} 个 sheet")

    print("\n[2/3] 格式化数据...")
    data_text = format_data_for_ai(results)    # 转为 AI 可读文本

    print("\n[3/3] 初始化 DeepSeek AI...")
    analyzer = DeepSeekAnalyzer(DEEPSEEK_API_KEY)   # 创建 AI 分析器实例
    analyzer.set_data_context(data_text)             # 注入数据上下文
    print("      连接成功！\n")

    # ── 进入交互模式 ─────────────────────────────────────────────────────────
    interactive_mode(analyzer, results)


# ─────────────────────────────────────────────────────────────────────────
# 脚本入口保护（详见 analyze_mbist.py 的同位置注释）
# ─────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    main()
