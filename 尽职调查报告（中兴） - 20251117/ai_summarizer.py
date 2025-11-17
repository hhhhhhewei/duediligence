"""
AI文本提炼模块
使用通义千问大模型对判决结果进行提炼
"""

import os
from openai import OpenAI
from typing import Optional
import re

class JudgmentSummarizer:
    """判决结果提炼器"""
    
    def __init__(self):
        """初始化AI客户端"""
        # 从环境变量获取配置
        self.api_key = os.environ.get('QIANWEN_API_KEY')
        self.base_url = os.environ.get('QIANWEN_BASE_URL', 'https://dashscope.aliyuncs.com/compatible-mode/v1')
        self.model = os.environ.get('QIANWEN_MODEL', 'qwen-turbo')
        
        if not self.api_key:
            print("警告：未配置QIANWEN_API_KEY，将使用原始判决结果")
            self.client = None
        else:
            try:
                self.client = OpenAI(
                    api_key=self.api_key,
                    base_url=self.base_url,
                )
            except Exception as e:
                print(f"初始化通义千问客户端失败: {e}")
                self.client = None
    
    def check_public_figure(self, shareholders: list) -> dict:
        """
        检查股东列表中是否包含公众人物（政治人物、知名企业家等）
        
        Args:
            shareholders: 股东信息列表，每个股东包含name等字段
            
        Returns:
            dict: {
                'has_public_figure': bool,  # 是否发现公众人物
                'details': list,            # 公众人物详情列表
                'reason': str               # 判断原因说明
            }
        """
        if not self.client:
            print("AI客户端未初始化，无法进行公众人物检测")
            return {
                'has_public_figure': False,
                'details': [],
                'reason': 'AI功能未启用'
            }
        
        if not shareholders or len(shareholders) == 0:
            return {
                'has_public_figure': False,
                'details': [],
                'reason': '无股东信息'
            }
        
        # 提取股东姓名/名称
        shareholder_names = []
        for s in shareholders:
            name = s.get('stockName') or s.get('name') or ''
            if name and name.strip():
                shareholder_names.append(name.strip())
        
        if not shareholder_names:
            return {
                'has_public_figure': False,
                'details': [],
                'reason': '股东姓名为空'
            }
        
        # 构建AI提示词
        prompt = f"""你是一位专业的尽职调查分析师，需要判断以下股东中是否包含公众人物。

公众人物定义：
1. 政治人物：现任或曾任政府官员、人大代表、政协委员等
2. 知名企业家：上市公司董事长/CEO、行业领军人物、福布斯/胡润榜单人物等
3. 公众知名人士：在社会上有较高知名度和影响力的人物

股东名单：
{', '.join(shareholder_names)}

请严格按照以下JSON格式输出（不要有任何其他文字）：
{{
    "has_public_figure": true/false,
    "details": [
        {{"name": "股东姓名", "type": "政治人物/知名企业家/公众知名人士", "description": "简短说明其身份背景"}}
    ],
    "reason": "判断理由说明"
}}

注意：
1. 如果没有发现公众人物，返回has_public_figure为false，details为空数组
2. 只有确认是公众人物才返回true，普通企业或个人应返回false
3. 必须返回纯JSON格式，不要包含markdown代码块标记
"""
        
        try:
            print(f"🤖 正在使用AI检测公众人物（共{len(shareholder_names)}个股东）...")
            
            response = self.client.chat.completions.create(
                model=self.model,
                messages=[
                    {
                        "role": "system",
                        "content": "你是一位专业的尽职调查分析师，擅长识别公众人物和政治人物。你的回答必须是纯JSON格式，不包含任何markdown标记。"
                    },
                    {
                        "role": "user",
                        "content": prompt
                    }
                ],
                temperature=0.1,  # 降低随机性，提高准确性
            )
            
            result_text = response.choices[0].message.content.strip()
            
            # 清理可能的markdown代码块标记
            result_text = re.sub(r'^```json\s*', '', result_text)
            result_text = re.sub(r'^```\s*', '', result_text)
            result_text = re.sub(r'\s*```$', '', result_text)
            result_text = result_text.strip()
            
            # 解析JSON结果
            import json
            result = json.loads(result_text)
            
            if result.get('has_public_figure'):
                print(f"✅ AI检测发现公众人物：{result.get('reason', '未提供原因')}")
            else:
                print(f"✅ AI检测未发现公众人物")
            
            return result
            
        except json.JSONDecodeError as e:
            print(f"⚠️ AI返回结果解析失败: {e}")
            print(f"原始返回: {result_text}")
            return {
                'has_public_figure': False,
                'details': [],
                'reason': f'AI返回格式错误: {str(e)}'
            }
        except Exception as e:
            print(f"⚠️ AI公众人物检测失败: {e}")
            return {
                'has_public_figure': False,
                'details': [],
                'reason': f'AI调用异常: {str(e)}'
            }

    def _clean_judgment_text(self, text: str) -> str:
        """清理判决结果文本，移除HTML标签和多余空白"""
        if not text:
            return ""
        
        # 移除HTML标签
        text = re.sub(r'<[^>]+>', '', str(text))
        # 移除多余的空白字符
        text = re.sub(r'\s+', ' ', text).strip()
        # 移除特殊符号
        text = text.replace('\n', ' ').replace('\r', ' ')
        
        return text
    
    def _remove_markdown_format(self, text: str) -> str:
        """移除markdown格式标记，转换为纯文本"""
        if not text:
            return ""
        
        # 移除markdown标题标记 (###、##、#)
        text = re.sub(r'^#{1,6}\s+', '', text, flags=re.MULTILINE)
        
        # 移除markdown加粗标记 (**text** 或 __text__)
        text = re.sub(r'\*\*([^*]+)\*\*', r'\1', text)
        text = re.sub(r'__([^_]+)__', r'\1', text)
        
        # 移除markdown斜体标记 (*text* 或 _text_)
        text = re.sub(r'\*([^*]+)\*', r'\1', text)
        text = re.sub(r'_([^_]+)_', r'\1', text)
        
        # 移除markdown列表标记 (- 或 * 或 数字.)
        text = re.sub(r'^\s*[-*]\s+', '', text, flags=re.MULTILINE)
        text = re.sub(r'^\s*\d+\.\s+', '', text, flags=re.MULTILINE)
        
        # 移除markdown代码块标记 (``` 或 `)
        text = re.sub(r'```[^`]*```', '', text)
        text = re.sub(r'`([^`]+)`', r'\1', text)
        
        # 移除markdown链接标记 [text](url)
        text = re.sub(r'\[([^\]]+)\]\([^\)]+\)', r'\1', text)
        
        # 移除markdown引用标记 (>)
        text = re.sub(r'^\s*>\s+', '', text, flags=re.MULTILINE)
        
        # 移除多余的空行，保留单个换行
        text = re.sub(r'\n{3,}', '\n\n', text)
        
        return text.strip()

    def summarize_judgment(self, judgment_text: str, max_length: int = 100) -> str:
        """
        提炼判决结果（通用版本，保留向后兼容）
        
        Args:
            judgment_text: 原始判决结果文本
            max_length: 提炼后的最大字符数
            
        Returns:
            提炼后的判决结果文本
        """
        if not judgment_text or judgment_text.strip() in ['N/A', '', '-']:
            return 'N/A'
        
        # 清理文本
        cleaned_text = self._clean_judgment_text(judgment_text)
        
        # 如果文本已经很短，直接返回
        # if len(cleaned_text) <= max_length:
        #     return cleaned_text
        
        # 如果没有配置AI，直接截断返回
        if not self.client:
            return cleaned_text[:max_length] + "..." if len(cleaned_text) > max_length else cleaned_text
        
        try:
            # 构建提炼请求
            prompt = f"""
请对以下法院判决结果进行提炼，按照以下格式和要求：

**格式要求**：
- 简洁明了地表述判决的主要内容
- 保留案号、法院名称等关键信息
- 保留具体的金额数字
- 使用"维持"、"撤销"、"变更"、"驳回"等标准法律用词
- 控制在{max_length}字以内

**参考示例**：
"对深圳福田区法院的（2020）粤0304民初47235、57814号民事判决，维持一、二、四项；撤销第五项；变更第三项为中通服建设公司支付刘解除劳动合同经济补偿金 52429.17 元；另增判该公司支付刘2020 年 2 月工资差额 3379.2 元、2019 年未休年休假工资 7612.22 元；驳回刘 ** 其他诉求。"

原始判决结果：
{cleaned_text}

请按照上述格式提炼判决结果：
"""

            response = self.client.chat.completions.create(
                model=self.model,  # 使用配置的通义千问模型
                messages=[
                    {"role": "system", "content": "你是一个专业的法律文书处理助手，擅长提炼和总结法院判决结果。"},
                    {"role": "user", "content": prompt}
                ],
                max_tokens=200,
                temperature=0.1,  # 降低随机性，保证结果的一致性
            )
            
            summarized_text = response.choices[0].message.content.strip()
            # 移除AI返回内容中的markdown格式
            summarized_text = self._remove_markdown_format(summarized_text)
            
            # 只有在指定了合理的max_length时才截断
            if max_length and max_length < 10000 and len(summarized_text) > max_length:
                summarized_text = summarized_text[:max_length] + "..."
            
            return summarized_text if summarized_text else (cleaned_text[:max_length] + "..." if max_length and max_length < 10000 and len(cleaned_text) > max_length else cleaned_text)
            
        except Exception as e:
            print(f"AI提炼失败: {e}")
            # 如果AI调用失败，返回原文（只有在指定了合理的max_length时才截断）
            if max_length and max_length < 10000 and len(cleaned_text) > max_length:
                return cleaned_text[:max_length] + "..."
            else:
                return cleaned_text

    def summarize_first_instance_judgment(self, judgment_text: str) -> str:
        """
        提炼一审判决书的判决结果
        专注于提取金钱给付类关键信息，合并同一支付方的多笔支付义务
        
        Args:
            judgment_text: 原始判决结果文本
            
        Returns:
            提炼后的判决结果文本
        """
        if not judgment_text or judgment_text.strip() in ['N/A', '', '-']:
            return 'N/A'
        
        # 清理文本
        cleaned_text = self._clean_judgment_text(judgment_text)
        
        # 如果没有配置AI，直接返回原文
        if not self.client:
            return cleaned_text
        
        try:
            prompt = f"""
请处理一审判决书的判决结果部分，仅提取 "金钱给付类关键信息"，需将 "同一支付方" 的多笔支付义务合并表述，无需包含驳回诉讼请求、诉讼费负担、上诉权利、迟延履行利息等无关内容。

合并后需清晰包含 "支付方、统一履行时间、各接收方、对应金额、支付事由（如有）"，语言精简无多余内容。

原始判决结果：
{cleaned_text}

请按照上述要求提炼判决结果：
"""

            response = self.client.chat.completions.create(
                model=self.model,
                messages=[
                    {"role": "system", "content": "你是一个专业的法律文书处理助手，擅长提炼一审判决书中的金钱给付信息。"},
                    {"role": "user", "content": prompt}
                ],
                max_tokens=500,
                temperature=0.1,
            )
            
            summarized_text = response.choices[0].message.content.strip()
            # 移除AI返回内容中的markdown格式
            summarized_text = self._remove_markdown_format(summarized_text)
            return summarized_text if summarized_text else cleaned_text
            
        except Exception as e:
            print(f"AI提炼一审判决失败: {e}")
            return cleaned_text

    def summarize_first_instance_criminal_judgment(self, judgment_text: str) -> str:
        """
        提炼一审刑事判决书的判决结果
        精准提取核心信息，保留定罪量刑关键要素
        
        Args:
            judgment_text: 原始判决结果文本
            
        Returns:
            提炼后的判决结果文本
        """
        if not judgment_text or judgment_text.strip() in ['N/A', '', '-']:
            return 'N/A'
        
        # 清理文本
        cleaned_text = self._clean_judgment_text(judgment_text)
        
        # 如果没有配置AI，直接返回原文
        if not self.client:
            return cleaned_text
        
        try:
            prompt = f"""
请处理一审刑事判决书的判决结果部分，仅精准提取核心信息，严格按照 "需保留要素" 筛选内容，完全剔除 "需剔除内容"，不增删、不修改原文核心表述，仅做无关信息删减。

**需保留要素**：
1. 涉案主体（被告单位/被告人姓名/名称）
2. 定罪罪名（如 "犯XX罪"）
3. 量刑结果：包括主刑（有期徒刑、无期徒刑等）、附加刑（罚金、没收财产等）、缓刑相关（缓刑期限）
4. 关键金额（罚金数额、没收财产数额等）
5. 原文序号（按裁判结果原有序号分点呈现）

**需剔除内容**：
1. 程序性信息：上诉权利、上诉期限、上诉法院、文书份数、送达相关等
2. 执行细节：缓刑考验期计算方式、罚金缴纳期限、刑期起算日期等
3. 其他无关内容：司法解释引用、法官署名、判决日期（若未包含在量刑核心信息中）等

**输出要求**：
1. 按原文序号分点呈现，保持表述与原文一致，仅删除 "需剔除内容"
2. 无多余括号、注释或补充说明，格式简洁明了
3. 核心信息不遗漏、不篡改，确保提取结果的准确性和规范性

原始判决结果：
{cleaned_text}

请按照上述要求提炼判决结果：
"""

            response = self.client.chat.completions.create(
                model=self.model,
                messages=[
                    {"role": "system", "content": "你是一个专业的法律文书处理助手，擅长提炼一审刑事判决书中的定罪量刑信息。"},
                    {"role": "user", "content": prompt}
                ],
                max_tokens=500,
                temperature=0.1,
            )
            
            summarized_text = response.choices[0].message.content.strip()
            # 移除AI返回内容中的markdown格式
            summarized_text = self._remove_markdown_format(summarized_text)
            return summarized_text if summarized_text else cleaned_text
            
        except Exception as e:
            print(f"AI提炼一审刑事判决失败: {e}")
            return cleaned_text

    def summarize_second_instance_criminal_judgment(self, judgment_text: str) -> str:
        """
        提炼二审刑事判决书的判决结果
        包含一审法院信息、二审处理方式及终审判决标识
        
        Args:
            judgment_text: 原始判决结果文本
            
        Returns:
            提炼后的判决结果文本
        """
        if not judgment_text or judgment_text.strip() in ['N/A', '', '-']:
            return 'N/A'
        
        # 清理文本
        cleaned_text = self._clean_judgment_text(judgment_text)
        
        # 如果没有配置AI，直接返回原文
        if not self.client:
            return cleaned_text
        
        try:
            prompt = f"""
请处理二审刑事判决书的判决结果部分，提炼结果需包含：

**必须包含**：
1. 一审法院名称及案号
2. 二审对一审判决的处理方式（维持、撤销的具体判项序号及对应完整内容）
3. 二审新增/改判的核心信息（涉案主体、定罪罪名、主刑、附加刑、缓刑期限、罚金数额）
4. 终审判决标识（如 "本判决为终审判决"）

**需剔除内容**：
1. 执行细节：缓刑考验期计算方式、刑期起算日期等
2. 冗余重复：无需额外拆分一审判项原文结构，仅按 "维持XX项：XXX，撤销XX项：XXX" 的格式合并表述
3. 其他无关：司法解释引用、程序性备注等非核心信息

**输出要求**：
1. 分点呈现：第一点合并表述对一审的维持、撤销情况，第二点呈现二审改判/新增判项
2. 语言简洁规整，保持原文核心表述一致，仅做无关信息删减
3. 保留终审判决标识，格式清晰无多余括号或注释

原始判决结果：
{cleaned_text}

请按照上述要求提炼判决结果：
"""

            response = self.client.chat.completions.create(
                model=self.model,
                messages=[
                    {"role": "system", "content": "你是一个专业的法律文书处理助手，擅长提炼二审刑事判决书中的关键信息。"},
                    {"role": "user", "content": prompt}
                ],
                max_tokens=500,
                temperature=0.1,
            )
            
            summarized_text = response.choices[0].message.content.strip()
            # 移除AI返回内容中的markdown格式
            summarized_text = self._remove_markdown_format(summarized_text)
            return summarized_text if summarized_text else cleaned_text
            
        except Exception as e:
            print(f"AI提炼二审刑事判决失败: {e}")
            return cleaned_text

    def summarize_second_instance_judgment(self, judgment_text: str) -> str:
        """
        提炼二审判决书的判决结果
        按"维持一审判决项、撤销一审判决项、变更一审判决项、新增给付项"的逻辑分类提炼
        
        Args:
            judgment_text: 原始判决结果文本
            
        Returns:
            提炼后的判决结果文本
        """
        if not judgment_text or judgment_text.strip() in ['N/A', '', '-']:
            return 'N/A'
        
        # 清理文本
        cleaned_text = self._clean_judgment_text(judgment_text)
        
        # 如果没有配置AI，直接返回原文
        if not self.client:
            return cleaned_text
        
        try:
            prompt = f"""
请处理二审判决书的判决结果部分，按 "维持一审判决项、撤销一审判决项、变更一审判决项、新增给付项" 的逻辑分类提炼关键信息，需合并同类主体的给付义务，剔除迟延履行利息、诉讼费负担、"本判决为终审判决" 等无关内容。

提炼结果需包含 "一审法院名称及案号"，各处理项用简洁语句表述，同一主体的多笔给付金额需合并在对应分类下，整体语言精简、逻辑清晰，无冗余信息。

原始判决结果：
{cleaned_text}

请按照上述要求提炼判决结果：
"""

            response = self.client.chat.completions.create(
                model=self.model,
                messages=[
                    {"role": "system", "content": "你是一个专业的法律文书处理助手，擅长提炼二审判决书中的关键信息。"},
                    {"role": "user", "content": prompt}
                ],
                max_tokens=500,
                temperature=0.1,
            )
            
            summarized_text = response.choices[0].message.content.strip()
            # 移除AI返回内容中的markdown格式
            summarized_text = self._remove_markdown_format(summarized_text)
            return summarized_text if summarized_text else cleaned_text
            
        except Exception as e:
            print(f"AI提炼二审判决失败: {e}")
            return cleaned_text

    def batch_summarize(self, judgment_list: list, max_length: int = 100) -> list:
        """
        批量提炼判决结果
        
        Args:
            judgment_list: 判决结果文本列表
            max_length: 每条提炼后的最大字符数
            
        Returns:
            提炼后的判决结果列表
        """
        summarized_list = []
        
        for i, judgment in enumerate(judgment_list, 1):
            print(f"正在提炼第 {i}/{len(judgment_list)} 条判决结果...")
            summarized = self.summarize_judgment(judgment, max_length)
            summarized_list.append(summarized)
        
        return summarized_list

class NewsDeduplicator:
    """负面新闻去重器"""
    
    def __init__(self):
        """初始化AI客户端"""
        # 从环境变量获取配置
        self.api_key = os.environ.get('QIANWEN_API_KEY')
        self.base_url = os.environ.get('QIANWEN_BASE_URL', 'https://dashscope.aliyuncs.com/compatible-mode/v1')
        self.model = os.environ.get('QIANWEN_MODEL', 'qwen-turbo')
        
        if not self.api_key:
            print("警告：未配置QIANWEN_API_KEY，将不进行AI去重")
            self.client = None
        else:
            try:
                self.client = OpenAI(
                    api_key=self.api_key,
                    base_url=self.base_url,
                )
            except Exception as e:
                print(f"初始化通义千问客户端失败: {e}")
                self.client = None
    
    def deduplicate_news(self, news_list: list) -> list:
        """
        对负面新闻列表进行AI去重
        
        Args:
            news_list: 新闻列表，每个元素是包含 title、content、time、url 等字段的字典
            
        Returns:
            去重后的新闻列表
        """
        if not news_list:
            return []
        
        # 如果没有配置AI，不进行去重，直接返回原列表
        if not self.client:
            print("未配置AI，跳过新闻去重")
            return news_list
        
        if len(news_list) <= 1:
            return news_list
        
        print(f"开始对 {len(news_list)} 条新闻进行AI去重...")
        
        try:
            # 构建新闻列表的简要信息（用于AI分析）
            news_summary = []
            for i, news in enumerate(news_list):
                title = news.get('title', 'N/A')
                content = str(news.get('content', 'N/A'))[:200]  # 只取前200字
                time = news.get('time', 'N/A')
                news_summary.append(f"[{i}] 标题：{title}\n    内容摘要：{content}\n    发布时间：{time}")
            
            # 构建AI提示
            prompt = f"""
请分析以下 {len(news_list)} 条负面新闻，识别出内容重复或高度相似的新闻。

**判断标准**：
1. 标题和内容主题相同或高度相似
2. 报道的是同一事件（即使时间略有不同）
3. 只是转载关系的新闻

**任务**：
- 对于重复的新闻组，只保留时间最早的那条（编号最小的）
- 输出应该保留的新闻编号列表（用逗号分隔，如：0,2,5,7）

**新闻列表**：
{chr(10).join(news_summary)}

请直接输出应保留的新闻编号（用逗号分隔），不要有任何其他说明文字：
"""
            
            response = self.client.chat.completions.create(
                model=self.model,
                messages=[
                    {"role": "system", "content": "你是一个专业的信息去重助手，擅长识别重复和相似的新闻内容。"},
                    {"role": "user", "content": prompt}
                ],
                max_tokens=500,
                temperature=0.1,
            )
            
            result_text = response.choices[0].message.content.strip()
            print(f"AI去重结果: {result_text}")
            
            # 解析AI返回的编号列表
            kept_indices = []
            try:
                # 尝试提取数字（支持各种格式）
                numbers = re.findall(r'\d+', result_text)
                kept_indices = [int(n) for n in numbers if 0 <= int(n) < len(news_list)]
                
                if not kept_indices:
                    # 如果解析失败，保留所有新闻
                    print("AI返回格式无法解析，保留所有新闻")
                    return news_list
                
                # 去重并排序
                kept_indices = sorted(list(set(kept_indices)))
                
            except Exception as e:
                print(f"解析AI返回结果失败: {e}，保留所有新闻")
                return news_list
            
            # 根据保留的索引筛选新闻
            deduplicated_news = [news_list[i] for i in kept_indices]
            
            print(f"去重完成：从 {len(news_list)} 条新闻中保留了 {len(deduplicated_news)} 条")
            return deduplicated_news
            
        except Exception as e:
            print(f"AI去重失败: {e}，保留所有新闻")
            return news_list

# 全局实例
judgment_summarizer = JudgmentSummarizer()
news_deduplicator = NewsDeduplicator()

def summarize_judgment_result(text: str, max_length: int = None) -> str:
    """
    便捷函数：提炼单个判决结果（通用版本）
    
    Args:
        text: 原始判决结果文本
        max_length: 最大字符数，None表示不限制长度
        
    Returns:
        提炼后的文本
    """
    # 如果不限制长度，使用一个很大的数值
    if max_length is None:
        max_length = 10000  # 足够大的数值，实际不会截断
    return judgment_summarizer.summarize_judgment(text, max_length)

def summarize_first_instance_judgment_result(text: str) -> str:
    """
    便捷函数：提炼一审判决书的判决结果
    
    Args:
        text: 原始判决结果文本
        
    Returns:
        提炼后的文本
    """
    return judgment_summarizer.summarize_first_instance_judgment(text)

def summarize_second_instance_judgment_result(text: str) -> str:
    """
    便捷函数：提炼二审民事判决书的判决结果
    
    Args:
        text: 原始判决结果文本
        
    Returns:
        提炼后的文本
    """
    return judgment_summarizer.summarize_second_instance_judgment(text)

def summarize_first_instance_criminal_judgment_result(text: str) -> str:
    """
    便捷函数：提炼一审刑事判决书的判决结果
    
    Args:
        text: 原始判决结果文本
        
    Returns:
        提炼后的文本
    """
    return judgment_summarizer.summarize_first_instance_criminal_judgment(text)

def summarize_second_instance_criminal_judgment_result(text: str) -> str:
    """
    便捷函数：提炼二审刑事判决书的判决结果
    
    Args:
        text: 原始判决结果文本
        
    Returns:
        提炼后的文本
    """
    return judgment_summarizer.summarize_second_instance_criminal_judgment(text)

def deduplicate_news_list(news_list: list) -> list:
    """
    便捷函数：对新闻列表进行AI去重
    
    Args:
        news_list: 新闻列表
        
    Returns:
        去重后的新闻列表
    """
    return news_deduplicator.deduplicate_news(news_list)
