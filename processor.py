# 导入 pandas 库，用于数据处理和生成 Excel 文件
import pandas as pd
# 导入日志模块，用于打印程序运行状态、警告、错误
import logging
# 导入类型提示工具，用于标注列表、字典、可选类型等，让代码更规范
from typing import List, Dict, Optional
# 导入路径处理工具，用于跨平台创建文件夹、管理文件路径
from pathlib import Path


# # 配置日志输出格式：时间 + 日志级别 + 日志内容
# logging.basicConfig(
#     level=logging.INFO,
#     format='%(asctime)s - %(levelname)s - %(message)s'
# )

# 创建当前模块的日志器
logger = logging.getLogger(__name__)

# AT 命令处理核心类
# 作用：解析文本、分割AT命令片段、提取内容、保存Excel
class ATCommandProcessor:
    # 构造函数：初始化处理器的核心参数
    # split_marker：分割标记（默认OK）
    # column_names：Excel 列名（默认提供两套）
    # skip_empty：是否跳过空片段
    def __init__(self, 
                 split_marker: str = 'OK',
                 column_names: Optional[Dict[str, str]] = None,
                 skip_empty: bool = True):     # 类型注释1. 变量:类型 是参数类型说明
        # 保存分割标记（如 OK）
        self.split_marker = split_marker
        # 如果没传入列名，则使用默认列名
        self.column_names = column_names or {
            'first_line': '第一行内容 (命令/标识)',
            'content': '对应片段结果 (Content)'
        }
        # 是否过滤空片段
        self.skip_empty = skip_empty

    # 方法：解码 Unicode 转义字符（如 \u0026 → &）
    def decode_unicode(self, text: str) -> str:  # 类型注释2. 函数-> 类型 是返回值类型说明
        try:
            # 尝试把 Unicode 转义字符还原成正常字符
            return text.encode('utf-8').decode('unicode_escape')
        except Exception as e:
            # 解码失败则打印警告，返回原文本
            logger.warning(f"Unicode 解码失败：{e}")
            return text

    # 方法：根据分割标记（如 OK）把文本切成多个片段
    def split_content(self, text: str) -> List[str]:   # 返回值是字符串列表
        # 按分割标记分割文本
        parts = text.split(self.split_marker)
        # 如果开启跳过空片段，则过滤空白内容并去除首尾空格
        if self.skip_empty:
            parts = [p.strip() for p in parts if p.strip()]
        # 否则只去空格，不过滤
        else:
            parts = [p.strip() for p in parts]
        # 输出分割后的片段数量
        logger.info(f"分割完成，共 {len(parts)} 个片段")
        return parts

    # 方法：从一段文本中提取**第一行非空内容**
    def extract_first_line(self, text: str) -> str:
        # 按换行符拆分每一行
        for line in text.split('\n'):
            # 找到第一个非空行，返回
            if line.strip():
                return line.strip()
        # 没有任何内容则返回空字符串
        return ""

    # 核心方法：处理输入文本 → 返回结构化的 DataFrame 表格数据
    def process(self, input_text: str) -> pd.DataFrame:    #返回 pandas 表格
        logger.info("开始处理文本内容")
        # 1. 解码 Unicode 特殊字符
        clean_text = self.decode_unicode(input_text)
        # 2. 按分割符切分成多条 AT 命令片段
        parts = self.split_content(clean_text)

        # 存储最终表格数据
        data = []
        # 遍历每一个片段，提取命令和内容
        for i, part in enumerate(parts, 1):
            # 提取片段第一行（一般是 AT 指令）
            first_line = self.extract_first_line(part)
            # 加入表格数据
            data.append({
                self.column_names['first_line']: first_line,
                self.column_names['content']: part
            })
            # 调试日志：记录每条片段的前50个字符
            logger.debug(f"片段 {i}: 第一行='{first_line[:50]}...'")

        # 把列表转成 pandas 表格
        df = pd.DataFrame(data)
        logger.info(f"处理完成，共 {len(df)} 条记录")
        return df

    # 方法：将处理好的表格保存为 Excel 文件
    def save_to_excel(self, df: pd.DataFrame, output_path: str) -> bool:   # 此返回值是True/False， 若是-> None	函数不返回任何东西
        try:
            # 自动创建输出文件夹（不存在则创建）
            Path(output_path).parent.mkdir(parents=True, exist_ok=True)
            # 保存为 Excel，不保存行索引
            df.to_excel(output_path, index=False)
            logger.info(f"文件已保存：{output_path}")
            return True
        except Exception as e:
            # 保存失败则打印错误
            logger.error(f"保存失败：{e}")
            return False

    # 整合方法：一键处理文本 + 保存 Excel
    def process_and_save(self, input_text: str, output_path: str) -> Optional[pd.DataFrame]:   # Optional[str]返回值是可以是 str 或 None
        # 1. 处理文本
        df = self.process(input_text)
        # 2. 如果没有数据，直接返回空
        if df.empty:
            logger.warning("无有效数据，跳过保存")
            return None
        # 3. 保存文件
        success = self.save_to_excel(df, output_path)
        # 4. 成功返回表格，失败返回 None
        return df if success else None