from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.shared import OxmlElement, qn
import os
import re
from datetime import datetime
from typing import Dict, List, Tuple
import tempfile
import matplotlib.pyplot as plt
import matplotlib.font_manager as fm
from collections import Counter, defaultdict
import numpy as np
from ai_summarizer import (
    summarize_judgment_result, 
    summarize_first_instance_judgment_result, 
    summarize_second_instance_judgment_result,
    summarize_first_instance_criminal_judgment_result,
    summarize_second_instance_criminal_judgment_result
)
import pandas as pd


class DueDiligenceReportGenerator:
    """尽职调查报告生成器"""
    
    # 事件分类枚举字典
    EVENT_TAG_MAPPING = {
        "0101001": "实控人变更", "0101002": "职位变动", "0101004": "人身安全",
        "0101005": "婚姻危机", "0101006": "高管无法履职", "0101007": "高管被查",
        "0102001": "自杀猝死", "0102002": "裁员信息", "0102003": "招聘信息",
        "0102004": "员工关怀", "0102005": "股权激励", "0102006": "员工持股计划",
        "0201001": "业绩亏损/下降", "0201008": "财务延期披露", "0201002": "资产风险",
        "0201003": "现金流恶化", "0201004": "财务造假", "0201005": "财务向好",
        "0201006": "利润分配", "0201007": "政府补贴", "0202001": "重要合作",
        "0202002": "股权质押", "0202003": "股权冻结", "0202004": "担保",
        "0202005": "招投标", "0202006": "重大合同", "0202007": "资产重组",
        "0202008": "资产抵押", "0202009": "中介机构变更", "0202010": "接管托管",
        "0202011": "关联交易", "0202012": "事件澄清", "0202013": "理财",
        "0202014": "破产清算", "0202015": "工商变更", "0202016": "生产投产",
        "0202017": "项目延期", "0202022": "项目质量问题", "0202023": "项目取消/终止",
        "0202018": "停工停产", "0202019": "资产冻结", "0202020": "经营异常",
        "0202021": "不可抗力", "0301001": "股份增持", "0301002": "股份减持",
        "0301003": "承诺不减持", "0301004": "股权转让", "0301005": "股份回购",
        "0301006": "投资融资", "0301007": "发行上市", "0301008": "推迟/取消发行",
        "0301009": "停复牌", "0301010": "机构调研", "0301011": "股价波动",
        "0301012": "大宗交易", "0301013": "限售股解禁", "0301014": "对赌",
        "0301015": "证券戴帽", "0301016": "退市风险", "0301017": "摘星摘帽",
        "0301018": "暂停上市", "0301019": "恢复上市", "0301020": "绿色金融",
        "0301021": "绿色基金", "0301022": "绿色信托", "0301023": "绿色租赁",
        "0301024": "绿色保险", "0301025": "绿色证券", "0301026": "绿色信贷",
        "0301027": "碳金融", "0301028": "科创金融", "0301029": "科创基金",
        "0301030": "科创信托", "0301031": "科创信贷", "0301032": "投贷联动",
        "0301033": "科创融资租赁", "0401001": "监管函", "0401002": "问询函",
        "0401003": "关注函", "0401004": "监管(约见)谈话", "0402001": "警示",
        "0402002": "通报批评", "0402003": "责令改正", "0402004": "公开谴责",
        "0402005": "市场禁入", "0501001": "立案调查", "0501002": "合同纠纷",
        "0501003": "侵权抄袭", "0501004": "贪污受贿", "0501006": "安全事故",
        "0501007": "环保问题", "0501008": "劳务纠纷", "0501012": "股东利益纠纷",
        "0501013": "非法集资", "0501009": "偷税漏税", "0501010": "垄断",
        "0501011": "无证施工", "0501999": "其他违法违规", "0601001": "评级下调",
        "0601002": "评级上调", "0601003": "评级信息", "0601004": "列入观察名单",
        "0601005": "移出观察名单", "0601006": "评级展望负面", "0601007": "延迟评级",
        "0601008": "终止评级", "0601009": "评级关注", "0602001": "授信",
        "0603001": "付息兑付", "0603002": "债务违约", "0603003": "提前还本",
        "0603004": "利率变动", "0603005": "偿付不确定", "0701001": "资质牌照",
        "0701002": "专利", "0701003": "荣誉奖项", "0801001": "产品信息",
        "0802001": "虚假宣传", "0802002": "客户投诉", "0802010": "产品销量不佳",
        "0802003": "产品问题", "0802004": "产品召回", "0901001": "领导视察",
        "0902001": "其他新闻"
    }
    
    def __init__(self):
        self.doc = Document()
        self._setup_document_style()
        self._setup_chinese_font()
        self.sector_dict = self._load_sector_data()
    
    def _load_sector_data(self):
        """加载行业代码CSV文件并构建查询字典"""
        # 获取当前文件所在目录
        current_dir = os.path.dirname(os.path.abspath(__file__))
        # 构建CSV文件的绝对路径
        csv_path = os.path.join(current_dir, 'data_dicts', 't_industry_(企业行业信息）枚举.csv')
        
        if not os.path.exists(csv_path):
            print(f"Warning: Sector data file not found at {csv_path}")
            return {}
            
        try:
            df = pd.read_csv(csv_path)
            sector_dict = {
                row['板块代码']: {
                    '板块名称': row['板块名称'],
                    '级数': row['级数']
                }
                for _, row in df.iterrows()
            }
            return sector_dict
        except Exception as e:
            print(f"Error loading sector data: {e}")
            return {}

    def _get_sector_info(self, code):
        """根据代码查询行业信息"""
        return self.sector_dict.get(code)
    
    def _set_cell_background(self, cell, color_rgb):
        """
        设置单元格背景色（兼容WPS）
        
        Args:
            cell: 单元格对象
            color_rgb: RGB颜色元组，例如 (255, 0, 0) 表示红色
        """
        # 创建shading元素
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:fill'), '{:02X}{:02X}{:02X}'.format(*color_rgb))
        cell._element.get_or_add_tcPr().append(shading_elm)
    
    def _set_column_widths_strict(self, table, col_widths):
        """
        严格设置表格列宽（兼容WPS）
        
        Args:
            table: 表格对象
            col_widths: 列宽列表，单位为Cm对象
        """
        # 禁用自动调整
        table.autofit = False
        table.allow_autofit = False
        
        # 为表格设置固定宽度布局
        tbl = table._element
        tblPr = tbl.tblPr
        if tblPr is None:
            tblPr = OxmlElement('w:tblPr')
            tbl.insert(0, tblPr)
        
        # 设置表格布局为固定（fixed layout）
        tblLayout = tblPr.find(qn('w:tblLayout'))
        if tblLayout is None:
            tblLayout = OxmlElement('w:tblLayout')
            tblLayout.set(qn('w:type'), 'fixed')
            tblPr.append(tblLayout)
        
        # 设置表格宽度
        tblW = tblPr.find(qn('w:tblW'))
        if tblW is None:
            tblW = OxmlElement('w:tblW')
            tblW.set(qn('w:type'), 'dxa')
            tblW.set(qn('w:w'), str(sum([w.twips for w in col_widths])))
            tblPr.append(tblW)
        
        # 为每一列设置宽度
        tblGrid = tbl.tblGrid
        for i, width in enumerate(col_widths):
            if i < len(tblGrid):
                gridCol = tblGrid[i]
                gridCol.set(qn('w:w'), str(width.twips))
        
        # 为每个单元格设置宽度
        for row in table.rows:
            for i, cell in enumerate(row.cells):
                if i < len(col_widths):
                    cell.width = col_widths[i]
                    # 通过XML直接设置单元格宽度
                    tcPr = cell._element.get_or_add_tcPr()
                    tcW = tcPr.find(qn('w:tcW'))
                    if tcW is None:
                        tcW = OxmlElement('w:tcW')
                        tcPr.append(tcW)
                    tcW.set(qn('w:type'), 'dxa')
                    tcW.set(qn('w:w'), str(col_widths[i].twips))
    
    def _setup_document_style(self):
        """
        设置文档样式，根据修改意见V1：
        - 所有字体都用宋体
        - 一级标题：宋体四号加粗蓝色
        - 二级和三级标题：宋体小四加粗蓝色
        - 正文：宋体小四
        """
        # 设置默认正文字体 - 宋体小四（12pt）
        style = self.doc.styles['Normal']
        font = style.font
        font.name = 'Times New Roman'  # 设置西文字体
        font.size = Pt(12)  # 小四 = 12pt
        
        # 通过底层XML操作，设置中文字体为宋体
        r = style.element.rPr
        r.rFonts.set(qn('w:eastAsia'), '宋体')

        # 设置一级标题样式 - 宋体四号加粗蓝色
        heading1 = self.doc.styles['Heading 1']
        heading1.font.name = 'Times New Roman'
        heading1.font.size = Pt(14)  # 四号 = 14pt
        heading1.font.bold = True
        heading1.font.color.rgb = RGBColor(0, 0, 255)  # 蓝色
        r1 = heading1.element.rPr
        r1.rFonts.set(qn('w:eastAsia'), '宋体')
        
        # 设置二级标题样式 - 宋体小四加粗蓝色
        heading2 = self.doc.styles['Heading 2']
        heading2.font.name = 'Times New Roman'
        heading2.font.size = Pt(12)  # 小四 = 12pt
        heading2.font.bold = True
        heading2.font.color.rgb = RGBColor(0, 0, 255)  # 蓝色
        r2 = heading2.element.rPr
        r2.rFonts.set(qn('w:eastAsia'), '宋体')
        
        # 设置三级标题样式 - 宋体小四加粗蓝色
        heading3 = self.doc.styles['Heading 3']
        heading3.font.name = 'Times New Roman'
        heading3.font.size = Pt(12)  # 小四 = 12pt
        heading3.font.bold = True
        heading3.font.color.rgb = RGBColor(0, 0, 255)  # 蓝色
        r3 = heading3.element.rPr
        r3.rFonts.set(qn('w:eastAsia'), '宋体')
        
        # 四级标题也设置为宋体（以防万一使用）
        heading4 = self.doc.styles['Heading 4']
        heading4.font.name = 'Times New Roman'
        heading4.font.size = Pt(12)  # 小四 = 12pt
        heading4.font.bold = True
        heading4.font.color.rgb = RGBColor(0, 0, 255)  # 蓝色
        r4 = heading4.element.rPr
        r4.rFonts.set(qn('w:eastAsia'), '宋体')
    
    def _setup_chinese_font(self):
        """设置matplotlib中文字体"""
        plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'DejaVu Sans']
        plt.rcParams['axes.unicode_minus'] = False
    
    @staticmethod
    def _clean_html_tags(text: str) -> str:
        """清理HTML标签，如<em>、</em>等"""
        if not text or text == 'N/A':
            return text
        # 移除所有HTML标签
        cleaned = re.sub(r'<[^>]+>', '', text)
        return cleaned
    
    def _add_heading_with_font(self, text, level):
        """添加标题并强制设置宋体字体"""
        heading = self.doc.add_heading(text, level=level)
        # 强制设置标题中每个run的字体为宋体
        for run in heading.runs:
            run.font.name = '宋体'
            # 设置中文字体为宋体
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            # 保持蓝色和粗体
            run.font.color.rgb = RGBColor(0, 0, 255)
            run.font.bold = True
            # 根据级别设置字体大小
            if level == 1:
                run.font.size = Pt(14)  # 四号
            else:
                run.font.size = Pt(12)  # 小四
        return heading

    def _generate_lawsuit_charts(self, lawsuit_list: List[Dict]) -> List[str]:
        """
        生成裁判文书统计图表
        
        Args:
            lawsuit_list: 裁判文书列表数据
            
        Returns:
            List[str]: 生成的图片文件路径列表
        """
        chart_files = []
        
        if not lawsuit_list:
            return chart_files
        
        # 图一：涉诉身份统计
        chart_files.append(self._create_identity_chart(lawsuit_list))
        
        # 图二：判决年份和数量统计
        chart_files.append(self._create_year_chart(lawsuit_list))
        
        # 图三：案件类型统计
        chart_files.append(self._create_case_type_chart(lawsuit_list))
        
        # 图四：案由TOP10统计
        chart_files.append(self._create_cause_top10_chart(lawsuit_list))
        
        return chart_files

    def _create_identity_chart(self, lawsuit_list: List[Dict]) -> str:
        """创建涉诉身份统计图表 - 表格形式"""
        # 统计各种案件类型的身份数据
        stats = {
            '全部': {'原告': 0, '被告': 0, '其他当事人': 0},
            '民事': {'原告': 0, '被告': 0, '其他当事人': 0},
            '执行': {'原告': 0, '被告': 0, '其他当事人': 0},
            '行政': {'原告': 0, '被告': 0, '其他当事人': 0},
            '保全': {'原告': 0, '被告': 0, '其他当事人': 0},
            '刑事': {'原告': 0, '被告': 0, '其他当事人': 0},
            '管辖': {'原告': 0, '被告': 0, '其他当事人': 0},
            '其他': {'原告': 0, '被告': 0, '其他当事人': 0}
        }
        
        # 分析每个案件的身份和类型 (使用裁判文书列表数据)
        for item in lawsuit_list:
            # 直接从item获取案件信息 (列表数据结构)
            case_type = item.get('type', '')
            
            # 确定案件类型分类
            if '民事' in case_type:
                type_key = '民事'
            elif '执行' in case_type:
                type_key = '执行'
            elif '行政' in case_type:
                type_key = '行政'
            elif '保全' in case_type:
                type_key = '保全'
            elif '刑事' in case_type:
                type_key = '刑事'
            elif '管辖' in case_type:
                type_key = '管辖'
            else:
                type_key = '其他'
            
            # 直接使用list_item中的role字段，这是目标企业在该案件中的身份
            enterprise_role = item.get('role', '-')
            
            # 将API返回的role值映射到我们的分类
            if enterprise_role in ['原告', '申请人', '上诉人']:
                primary_role = '原告'
            elif enterprise_role in ['被告', '被申请人', '被上诉人']:
                primary_role = '被告'
            elif enterprise_role == '-' or not enterprise_role or enterprise_role == '其他':
                primary_role = '其他当事人'
            else:
                # 对于其他特殊角色，也归类为其他当事人
                primary_role = '其他当事人'
                
            # 调试信息：打印每个案件的身份映射
            print(f"案件身份映射: {enterprise_role} -> {primary_role}")
            
            # 按照主要身份统计（每个案件只计算一次）
            stats['全部'][primary_role] += 1
            stats[type_key][primary_role] += 1
        
        # 调试信息：打印统计结果
        total_cases = len(lawsuit_list)
        
        # 收集所有原始身份数据
        all_roles = []
        for item in lawsuit_list:
            role = item.get('role', '-')
            all_roles.append(role)
        
        print(f"涉诉身份统计调试信息：")
        print(f"总案件数: {total_cases}")
        print(f"所有原始身份: {all_roles}")
        print(f"统计结果: {stats['全部']}")
        print(f"验证总数: {sum(stats['全部'].values())}")
        print("---")
        
        # 创建表格式图表
        fig, ax = plt.subplots(figsize=(12, 8))
        ax.axis('tight')
        ax.axis('off')
        
        # 准备表格数据
        categories = ['全部', '民事', '执行', '行政', '保全', '刑事', '管辖', '其他']
        table_data = []
        
        # 添加标题行
        header = ['身份', '原告', '被告', '其他当事人']
        table_data.append(header)
        
        # 计算总数用于百分比
        total_cases = max(1, sum(stats['全部'].values()))
        
        # 添加数据行
        for category in categories:
            plaintiff_count = stats[category]['原告']
            defendant_count = stats[category]['被告'] 
            other_count = stats[category]['其他当事人']
            
            if category == '全部':
                # 全部行显示百分比和数量
                plaintiff_pct = (plaintiff_count / total_cases) * 100 if total_cases > 0 else 0
                defendant_pct = (defendant_count / total_cases) * 100 if total_cases > 0 else 0
                other_pct = (other_count / total_cases) * 100 if total_cases > 0 else 0
                
                row = [
                    category,
                    f'{plaintiff_pct:.2f}% {plaintiff_count}',
                    f'{defendant_pct:.2f}% {defendant_count}',
                    f'{other_pct:.2f}% {other_count}'
                ]
            else:
                # 其他行只显示数量
                row = [category, str(plaintiff_count), str(defendant_count), str(other_count)]
            
            table_data.append(row)
        
        # 创建表格
        table = ax.table(cellText=table_data, cellLoc='center', loc='center',
                        colWidths=[0.2, 0.25, 0.25, 0.3])
        
        # 设置表格样式
        table.auto_set_font_size(False)
        table.set_fontsize(10)
        table.scale(1, 2)
        
        # 设置标题行样式
        for i in range(len(header)):
            table[(0, i)].set_facecolor('#E6F3FF')
            table[(0, i)].set_text_props(weight='bold')
        
        # 设置数据行颜色
        colors = ['#F0F8FF', '#E6F3FF', '#FFF0E6', '#E6FFE6']
        for i in range(1, len(table_data)):
            for j in range(len(header)):
                if j == 1:  # 原告列
                    table[(i, j)].set_facecolor('#FFE6E6')
                elif j == 2:  # 被告列
                    table[(i, j)].set_facecolor('#E6E6FF')
                elif j == 3:  # 其他当事人列
                    table[(i, j)].set_facecolor('#E6FFE6')
        
        ax.set_title('图一：涉诉身份统计', fontsize=14, fontweight='bold', pad=20)
        
        # 保存图片
        chart_path = os.path.join(tempfile.gettempdir(), 'lawsuit_identity_chart.png')
        plt.savefig(chart_path, dpi=300, bbox_inches='tight')
        plt.close()
        
        return chart_path

    def _create_year_chart(self, lawsuit_list: List[Dict]) -> str:
        """创建判决年份和数量统计图表"""
        year_counter = Counter()
        
        for item in lawsuit_list:
            # 直接从item获取日期 (列表数据结构)
            date_str = item.get('date', '')
            
            if date_str and len(date_str) >= 4:
                try:
                    year = int(date_str[:4])
                    if 2000 <= year <= 2030:  # 合理年份范围
                        year_counter[year] += 1
                except ValueError:
                    continue
        
        if not year_counter:
            # 如果没有数据，创建示例数据
            years = list(range(2013, 2026))
            counts = [2, 3, 5, 3, 8, 10, 12, 20, 12, 13, 13, 4, 1]
        else:
            years = sorted(year_counter.keys())
            counts = [year_counter[year] for year in years]
        
        # 创建图表
        fig, ax = plt.subplots(figsize=(12, 6))
        
        ax.plot(years, counts, marker='o', linewidth=2, markersize=6, color='#4472C4')
        ax.fill_between(years, counts, alpha=0.3, color='#4472C4')
        
        ax.set_xlabel('判决年份')
        ax.set_ylabel('判决年份&数量')
        ax.set_title('图二：判决年份和数量统计')
        ax.grid(True, alpha=0.3)
        
        # 设置x轴
        ax.set_xlim(min(years) - 1, max(years) + 1)
        ax.set_xticks(years[::2])  # 每隔一年显示一个标签
        
        # 保存图片
        chart_path = os.path.join(tempfile.gettempdir(), 'lawsuit_year_chart.png')
        plt.savefig(chart_path, dpi=300, bbox_inches='tight')
        plt.close()
        
        return chart_path

    def _create_case_type_chart(self, lawsuit_list: List[Dict]) -> str:
        """创建案件类型统计图表 - 水平条形图，仿照示例图样式"""
        type_counter = Counter()
        
        for item in lawsuit_list:
            # 直接从item获取案件类型 (列表数据结构)
            case_type = item.get('type', '')
            
            if '民事' in case_type:
                type_counter['民事案件'] += 1
            elif '执行' in case_type:
                type_counter['执行案件'] += 1
            elif '行政' in case_type:
                type_counter['行政案件'] += 1
            elif '管辖' in case_type:
                type_counter['管辖案件'] += 1
            elif '刑事' in case_type:
                type_counter['刑事案件'] += 1
            else:
                # 其他未分类的案件类型，使用原始类型名称
                if case_type:  # 只要不是空字符串就统计
                    type_counter[case_type] += 1
        
        if not type_counter:
            # 示例数据（按您的示例图）
            type_counter = {'民事案件': 91, '执行案件': 14, '行政案件': 6, '管辖案件': 4}
        
        # 过滤掉数量为0的类型，并按数量排序（数量多的在上面）
        filtered_items = [(k, v) for k, v in type_counter.items() if v > 0]
        sorted_items = sorted(filtered_items, key=lambda x: x[1], reverse=True)
        
        types = [item[0] for item in sorted_items]
        counts = [item[1] for item in sorted_items]
        
        # 创建图表 - 调整图形大小以匹配示例
        fig, ax = plt.subplots(figsize=(12, max(4, len(types) * 0.8)))
        
        # 使用蓝色系渐变色，主要使用蓝色调
        colors = ['#4472C4', '#5B85D6', '#7295E0', '#89A5EA', '#A0B5F4'][:len(types)]
        
        # 创建水平条形图，调整条形高度
        bars = ax.barh(types, counts, color=colors, height=0.6)
        
        # 在条形图右侧添加数值标签
        max_count = max(counts) if counts else 1
        for i, (bar, count) in enumerate(zip(bars, counts)):
            # 数值标签位置：条形右端 + 小偏移
            ax.text(bar.get_width() + max_count * 0.02, 
                   bar.get_y() + bar.get_height()/2, 
                   str(count), 
                   ha='left', va='center', 
                   fontsize=12, fontweight='bold', color='black')
        
        # 设置图表样式 - 模仿示例图
        ax.set_title('案件类型', fontsize=16, fontweight='bold', loc='left', pad=20)
        
        # 移除边框和网格
        ax.spines['top'].set_visible(False)
        ax.spines['right'].set_visible(False)
        ax.spines['bottom'].set_visible(False)
        ax.spines['left'].set_visible(False)
        
        # 隐藏刻度
        ax.set_xticks([])
        ax.set_yticks([])
        
        # 设置Y轴标签样式
        ax.tick_params(left=False, bottom=False)
        
        # Y轴反转（数量多的在上面）
        ax.invert_yaxis()
        
        # 显示类型标签在左侧
        for i, (bar, type_name) in enumerate(zip(bars, types)):
            ax.text(-max_count * 0.02, bar.get_y() + bar.get_height()/2, 
                   type_name, ha='right', va='center', 
                   fontsize=12, color='black')
        
        # 调整边距
        plt.subplots_adjust(left=0.25, right=0.85, top=0.9, bottom=0.1)
        
        # 设置X轴范围，给标签留出空间
        if counts:
            ax.set_xlim(0, max(counts) * 1.15)
        
        plt.tight_layout()
        
        # 保存图片
        chart_path = os.path.join(tempfile.gettempdir(), 'lawsuit_type_chart.png')
        plt.savefig(chart_path, dpi=300, bbox_inches='tight')
        plt.close()
        
        return chart_path

    def _create_cause_top10_chart(self, lawsuit_list: List[Dict]) -> str:
        """创建案由TOP10统计图表 - 垂直条形图"""
        cause_counter = Counter()
        
        for item in lawsuit_list:
            # 直接从item获取案由 (列表数据结构)
            cause = item.get('case_cause', '')
            
            if cause and cause != 'N/A':
                cause_counter[cause] += 1
        
        if not cause_counter:
            # 示例数据（按您的示例图）
            causes = [
                '建设工程合同纠纷', '引进技术合同纠纷', '技术开发合同纠纷', 
                '技术咨询合同纠纷', '建设工程设计合同纠纷', '货物买卖合同纠纷',
                '服务合同纠纷', '产品责任纠纷', '侵权责任纠纷', '劳动争议'
            ]
            counts = [20, 12, 10, 9, 7, 7, 6, 5, 5, 5]
        else:
            # 获取前10个最多的案由
            top_causes = cause_counter.most_common(10)
            causes = [item[0] for item in top_causes]
            counts = [item[1] for item in top_causes]
        
        # 确保最多10个
        if len(causes) > 10:
            causes = causes[:10]
            counts = counts[:10]
        
        # 创建图表，增加图表尺寸以容纳更大的字体
        fig, ax = plt.subplots(figsize=(16, 10))
        
        # 使用蓝色
        colors = ['#4472C4'] * len(causes)
        bars = ax.bar(range(len(causes)), counts, color=colors)
        
        # 添加数值标签在柱子顶部
        for i, (bar, count) in enumerate(zip(bars, counts)):
            ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + max(counts) * 0.01,
                   str(count), ha='center', va='bottom', fontsize=12, fontweight='bold')
        
        # 设置样式
        ax.set_xlabel('案由类型', fontsize=12)
        ax.set_ylabel('案件数量', fontsize=12)
        ax.set_title('图四：案由TOP10统计', fontsize=16, fontweight='bold')
        
        # 设置X轴标签，增大字体并调整旋转角度
        ax.set_xticks(range(len(causes)))
        ax.set_xticklabels(causes, rotation=-10, ha='left', fontsize=15, fontweight='normal')
        
        # 设置Y轴范围，给标签留出空间
        if counts:
            ax.set_ylim(0, max(counts) * 1.15)
        
        # 移除右侧和顶部的边框
        ax.spines['top'].set_visible(False)
        ax.spines['right'].set_visible(False)
        
        # 设置网格
        ax.grid(axis='y', alpha=0.3, linestyle='--')
        ax.set_axisbelow(True)
        
        # 调整布局，为倾斜的X轴标签留出更多空间
        plt.subplots_adjust(bottom=0.25, left=0.1, right=0.95, top=0.9)
        
        # 保存图片
        chart_path = os.path.join(tempfile.gettempdir(), 'lawsuit_cause_chart.png')
        plt.savefig(chart_path, dpi=300, bbox_inches='tight')
        plt.close()
        
        return chart_path
    
    def _add_title_page(self, company_name: str, report_date: str = None, logo_path: str = None):
        """
        添加标题页
        
        Args:
            company_name: 第三方企业名称
            report_date: 报告出具日期，格式为"202X年XX月XX日"
            logo_path: ZTE logo图片路径（可选）
        """
        if report_date is None:
            report_date = datetime.now().strftime("%Y年%m月%d日")
        
        # 插入ZTE logo到左上角（如果提供了路径）
        if logo_path and os.path.exists(logo_path):
            try:
                # 添加一个段落用于放置logo
                logo_paragraph = self.doc.add_paragraph()
                logo_paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
                logo_run = logo_paragraph.add_run()
                # 插入图片，设置合适的宽度（例如4cm）
                logo_run.add_picture(logo_path, width=Inches(1.57))  # 4cm ≈ 1.57 inches
                # logo段落后不额外空行
            except Exception as e:
                print(f"⚠️ 无法插入logo图片: {e}")
        
        # 段前空一行（通过添加空段落实现）
        self.doc.add_paragraph()
        
        # 主标题："尽职调查报告" - 宋体20号加粗，居中
        title = self.doc.add_paragraph('尽职调查报告')
        title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        title_run = title.runs[0]
        title_run.font.name = '宋体'
        title_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        title_run.font.size = Pt(20)
        title_run.font.bold = True
        
        # 段前空三行
        self.doc.add_paragraph()
        self.doc.add_paragraph()
        self.doc.add_paragraph()
        
        # 副标题："中兴通讯反商业贿赂合规部尽职调查报告" - 宋体四号靠左
        subtitle = self.doc.add_paragraph('中兴通讯反商业贿赂合规部尽职调查报告')
        subtitle.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
        subtitle_run = subtitle.runs[0]
        subtitle_run.font.name = '宋体'
        subtitle_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        subtitle_run.font.size = Pt(14)  # 四号 = 14pt
        
        # 段前空一行
        self.doc.add_paragraph()
        
        # 报告日期 - 宋体四号靠左
        date_p = self.doc.add_paragraph(f'{report_date}（报告出具日期）')
        date_p.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
        date_run = date_p.runs[0]
        date_run.font.name = '宋体'
        date_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        date_run.font.size = Pt(14)  # 四号 = 14pt
        
        # 段前空两行
        self.doc.add_paragraph()
        self.doc.add_paragraph()
        
        # 第三方名称 - 宋体小四靠左
        company_p = self.doc.add_paragraph(f'第三方名称：{company_name}')
        company_p.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
        company_run = company_p.runs[0]
        company_run.font.name = '宋体'
        company_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        company_run.font.size = Pt(12)  # 小四 = 12pt
        
        # 段前空一行
        self.doc.add_paragraph()
        
        # 报告等级 - 宋体小四靠左
        level_p = self.doc.add_paragraph('报告等级：商业伙伴标准报告')
        level_p.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
        level_run = level_p.runs[0]
        level_run.font.name = '宋体'
        level_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        level_run.font.size = Pt(12)  # 小四 = 12pt
        
        # 添加分页符
        self.doc.add_page_break()
    
    def _add_disclaimer(self):
        """
        添加免责声明（不使用heading，避免进入目录）
        根据修改意见V1：注意事项、保密性和声明、报告的基础用宋体四号加粗
        """
        # 注意事项标题 - 宋体四号加粗
        notice_title = self.doc.add_paragraph('注意事项')
        notice_run = notice_title.runs[0]
        notice_run.font.name = '宋体'
        notice_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        notice_run.font.size = Pt(14)  # 四号 = 14pt
        notice_run.font.bold = True
        
        # 保密性和声明标题 - 宋体四号加粗
        confidentiality_title = self.doc.add_paragraph('保密性和声明')
        conf_run = confidentiality_title.runs[0]
        conf_run.font.name = '宋体'
        conf_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        conf_run.font.size = Pt(14)  # 四号 = 14pt
        conf_run.font.bold = True
        
        # 免责声明正文 - 宋体小四
        disclaimer_text = """本报告具有绝密性，报告中的内容不得向任何第三方透露。报告中的信息只供中兴通讯股份有限公司公司在对报告中所涉及的目标实体或个人（"报告目标"）进行评估所用。

本报告仅可为合法的商业目的而使用，不得用作任何非法目的。本报告的使用不得违反任何中华人民共和国法律法规的要求，不得用于任何可能损害中华人民共和国国家安全、公共利益或者公民、组织合法权益的目的。"""
        self.doc.add_paragraph(disclaimer_text)
        
        # 报告的基础标题 - 宋体四号加粗
        basis_title = self.doc.add_paragraph('报告的基础')
        basis_run = basis_title.runs[0]
        basis_run.font.name = '宋体'
        basis_run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
        basis_run.font.size = Pt(14)  # 四号 = 14pt
        basis_run.font.bold = True
        
        # 报告基础正文 - 宋体小四
        basis_text = """本报告内容基于公共领域包括媒体报道所获信息，相关信息公示、公开信息数据整理分析所得和AI工具分析所得，中兴通讯无法保证本报告所提供信息的准确性、完整性和及时性。如果本报告包含有任何针对报告目标的负面信息，除非有相反迹象，一律被视为报告目标否认此类信息。

本报告已经尽力对来自于公共领域的信息进行准确摘要，鉴于只依赖于公共领域信息的局限性以及此类信息的动态性，请本报告的读者知悉：(i)报告所包含的信息有可能在被摘录之后有所变动；(ii)对公共领域信息的独立验证无法进行；(iii)报告并未找到所有与报告目标有关的公共领域信息；(iv)报告所基于的公共领域信息源可能并不全面、正确、完整及广泛。"""
        self.doc.add_paragraph(basis_text)
        
        self.doc.add_page_break()
    
    def _add_table_of_contents(self):
        """添加目录"""
        # 添加"目录"标题（不使用heading，避免目录本身进入目录）
        toc_title = self.doc.add_paragraph('目录')
        toc_title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        toc_title_run = toc_title.runs[0]
        toc_title_run.font.size = Pt(22)
        toc_title_run.font.bold = True
        
        # 添加目录域代码
        paragraph = self.doc.add_paragraph()
        run = paragraph.add_run()
        
        # 创建域代码元素
        fldChar1 = OxmlElement('w:fldChar')
        fldChar1.set(qn('w:fldCharType'), 'begin')
        
        instrText = OxmlElement('w:instrText')
        instrText.set(qn('xml:space'), 'preserve')
        instrText.text = 'TOC \\o "1-3" \\h \\z \\u'  # 显示1-3级标题
        
        fldChar2 = OxmlElement('w:fldChar')
        fldChar2.set(qn('w:fldCharType'), 'separate')
        
        fldChar3 = OxmlElement('w:fldChar')
        fldChar3.set(qn('w:fldCharType'), 'end')
        
        # 将域代码元素添加到run
        run._r.append(fldChar1)
        run._r.append(instrText)
        run._r.append(fldChar2)
        run._r.append(fldChar3)
        
        # 不在这里添加分页符，让后续的分节符来处理分页
    
    def _add_page_numbers(self):
        """添加页码到页脚（仅正文部分，居中显示）"""
        # 只为第二节及之后添加页码（跳过前置部分）
        for i, section in enumerate(self.doc.sections):
            if i == 0:
                # 第一节（前置部分）不添加页码
                continue
            
            # 获取页脚
            footer = section.footer
            # 清空现有内容
            footer.paragraphs[0].text = ""
            # 创建居中段落
            paragraph = footer.paragraphs[0]
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            
            # 添加页码域代码
            run = paragraph.add_run()
            
            # 创建PAGE域（显示当前页码）
            fldChar1 = OxmlElement('w:fldChar')
            fldChar1.set(qn('w:fldCharType'), 'begin')
            
            instrText = OxmlElement('w:instrText')
            instrText.set(qn('xml:space'), 'preserve')
            instrText.text = 'PAGE'
            
            fldChar2 = OxmlElement('w:fldChar')
            fldChar2.set(qn('w:fldCharType'), 'separate')
            
            fldChar3 = OxmlElement('w:fldChar')
            fldChar3.set(qn('w:fldCharType'), 'end')
            
            run._r.append(fldChar1)
            run._r.append(instrText)
            run._r.append(fldChar2)
            run._r.append(fldChar3)
    
    def _add_section_break_and_restart_page_numbers(self):
        """在当前位置添加分节符，并重新开始页码编号"""
        # 将"下一页分节符"直接附加在当前最后一个段落上，避免创建额外空段落/空白页
        last_paragraph = self.doc.paragraphs[-1]
        pPr = last_paragraph._element.get_or_add_pPr()
        sectPr = OxmlElement('w:sectPr')
        
        # 设置分节符类型为 nextPage（从下一页开始新节）
        sectType = OxmlElement('w:type')
        sectType.set(qn('w:val'), 'nextPage')
        sectPr.append(sectType)
        
        # 将分节设置附加到段落属性（这会创建新节）
        pPr.append(sectPr)
        
        # 添加一个空段落来"激活"新节的创建
        # 这样 self.doc.sections 才会包含新创建的节
        self.doc.add_paragraph()
        
        # 现在获取新创建的section并设置页码从1开始
        new_section = self.doc.sections[-1]
        new_sectPr = new_section._sectPr
        
        # 删除已有的pgNumType元素（如果存在）
        existing_pgNumType = new_sectPr.find(qn('w:pgNumType'))
        if existing_pgNumType is not None:
            new_sectPr.remove(existing_pgNumType)
        
        # 添加新的pgNumType元素，设置页码从1开始
        pgNumType = OxmlElement('w:pgNumType')
        pgNumType.set(qn('w:start'), '1')
        new_sectPr.append(pgNumType)
        
        # 断开新节与上一节的页眉/页脚链接，防止页码扩散到前置部分
        try:
            new_section.header.is_linked_to_previous = False
            new_section.footer.is_linked_to_previous = False
        except Exception:
            pass
    
    def _update_toc_fields(self, docx_path: str) -> bool:
        """
        自动更新Word文档中的目录域
        
        使用win32com调用Word应用程序更新所有域，使目录在首次打开时就是完整的
        
        Args:
            docx_path: Word文档路径
            
        Returns:
            True表示更新成功，False表示失败
        """
        try:
            import win32com.client
            import pythoncom
            
            print("🔄 正在更新Word文档目录...")
            
            # 初始化COM
            pythoncom.CoInitialize()
            
            word = None
            doc = None
            try:
                # 打开Word应用
                word = win32com.client.Dispatch("Word.Application")
                word.Visible = False  # 不显示Word窗口
                
                # 打开文档（使用绝对路径）
                abs_docx_path = os.path.abspath(docx_path)
                doc = word.Documents.Open(abs_docx_path)
                
                # 更新所有域（包括目录）
                print("  ⏳ 更新目录域...")
                for field in doc.Fields:
                    field.Update()
                
                # 特别更新目录
                if doc.TablesOfContents.Count > 0:
                    for toc in doc.TablesOfContents:
                        toc.Update()
                
                # 保存并关闭文档
                doc.Save()
                doc.Close()
                word.Quit()
                
                print("  ✅ 目录已自动更新，首次打开即可看到完整目录")
                return True
                
            except Exception as e:
                print(f"  ❌ Word操作失败: {e}")
                # 确保Word进程被关闭
                if doc:
                    try:
                        doc.Close(SaveChanges=False)
                    except:
                        pass
                if word:
                    try:
                        word.Quit()
                    except:
                        pass
                return False
            finally:
                # 清理COM对象
                if doc:
                    del doc
                if word:
                    del word
                # 释放COM
                try:
                    pythoncom.CoUninitialize()
                except:
                    pass
                
        except ImportError:
            print("\n⚠️  未安装pywin32，无法自动更新目录")
            print("💡 解决方案：")
            print("   conda install pywin32")
            print("   或")
            print("   pip install pywin32")
            print("\n   安装后，首次打开文档即可看到完整目录")
            print("   暂时需要手动操作：打开Word → 右键目录 → 更新域\n")
            return False
            
        except Exception as e:
            print(f"❌ 更新目录时出错: {e}")
            print("📝 请手动打开Word，右键目录 → 更新域\n")
            return False
    
    def _generate_risk_summary_table(self, report_data: Dict) -> str:
        """生成风险目录表格，返回风险级别汇总"""
        self._add_heading_with_font('1. 风险目录及风险解读', level=1)
        self._add_heading_with_font('1.1. 风险目录', level=2)
        
        # 风险级别颜色映射（RGB格式）
        risk_colors = {
            'green': (146, 208, 80),    # 绿色 - 未发现风险
            'yellow': (255, 255, 0),     # 黄色 - 需要警惕
            'red': (255, 0, 0)           # 红色 - 需要高度警惕
        }
        
        from docx.shared import Cm
        
        # === 第一个表格：图例说明 ===
        legend_table = self.doc.add_table(rows=4, cols=2)
        legend_table.style = 'Table Grid'
        
        # 第一行：标题行（合并单元格）
        title_cell = legend_table.cell(0, 0)
        title_cell.merge(legend_table.cell(0, 1))
        title_cell.text = '图例'
        
        # 填充图例内容（使用背景色代替emoji）
        legend_data = [
            ('未发现风险', 'green'),
            ('需要警惕\n\n风险类别：政治人物、行政监管（行政处罚信息、抽查检查信息等涉嫌违规行为）、诉讼（除刑事和刑事执行案件外）、负面媒体（除腐败、贿赂、洗钱、欺诈的其它负面新闻）、其他风险', 'yellow'),
            ('需要高度警惕\n\n风险类别：基本信息中的登记状态为注销/吊销等异常状态、行政监管（经营异常和严重违法信息）、负面媒体（腐败、贿赂、洗钱、欺诈）、黑名单/制裁管制名单、以及腐败与贿赂、洗钱、欺诈等涉嫌违法行为', 'red')
        ]
        
        for i, (desc, color) in enumerate(legend_data, 1):
            cell_0 = legend_table.cell(i, 0)
            cell_1 = legend_table.cell(i, 1)
            
            cell_0.text = ''  # 第一列为色块，不显示文字
            cell_1.text = desc
            
            # 为第一列设置背景色
            self._set_cell_background(cell_0, risk_colors[color])
        
        # 设置图例表格列宽
        legend_col_widths = [Cm(2.0), Cm(13.3)]  # 第一列2cm（色块），第二列13.3cm（说明）
        self._set_column_widths_strict(legend_table, legend_col_widths)
        
        # 添加段落分隔两个表格
        self.doc.add_paragraph()
        
        # === 第二个表格：风险因子概览 ===
        risk_table = self.doc.add_table(rows=7, cols=3)
        risk_table.style = 'Table Grid'
        
        # 第一行：标题行（合并三列）
        title_cell = risk_table.cell(0, 0)
        title_cell.merge(risk_table.cell(0, 1))
        title_cell.merge(risk_table.cell(0, 2))
        title_cell.text = '风险因子概览'
        
        # 风险项目和评估结果
        risk_items = [
            ('基本信息异常', self._assess_basic_info_risk(report_data)),
            ('政治人物', self._assess_political_risk(report_data)),
            ('ECSS扫描记录', self._assess_blacklist_risk(report_data)),
            ('行政监管', self._assess_admin_risk(report_data)),
            ('负面媒体', self._assess_media_risk(report_data)),
            ('诉讼', self._assess_litigation_risk(report_data))
        ]
        
        for i, (risk_name, risk_level) in enumerate(risk_items, 1):
            cell_0 = risk_table.cell(i, 0)
            cell_1 = risk_table.cell(i, 1)
            cell_2 = risk_table.cell(i, 2)
            
            cell_0.text = risk_name
            cell_1.text = ''  # 第二列为色块，不显示文字
            cell_2.text = risk_level['description']
            
            # 根据风险级别设置第二列背景色
            color_key = risk_level['color']
            self._set_cell_background(cell_1, risk_colors[color_key])
        
        # 设置风险因子概览表格列宽
        risk_col_widths = [Cm(4.0), Cm(1.5), Cm(9.8)]  # 第一列4cm（风险因素），第二列1.5cm（色块），第三列9.8cm（描述）
        self._set_column_widths_strict(risk_table, risk_col_widths)
        
        return "风险评估完成"
    
    def _assess_basic_info_risk(self, report_data: Dict) -> Dict:
        """评估基本信息风险"""
        basic_info = report_data.get('basic_info', {})
        
        if 'error' in basic_info:
            return {'color': 'green', 'description': '无法获取基本信息'}
            
        status = basic_info.get('status', '').lower()
        if any(word in status for word in ['注销', '吊销', '停业', '清算']):
            return {'color': 'red', 'description': '主体登记状态异常'}
        
        # 检查成立时间（12个月内新成立）
        start_date = basic_info.get('startDate', '')
        if start_date:
            try:
                from datetime import datetime, timedelta
                start_dt = datetime.strptime(start_date, '%Y-%m-%d')
                if datetime.now() - start_dt < timedelta(days=365):
                    return {'color': 'yellow', 'description': '12月内新成立企业'}
            except:
                pass
        
        return {'color': 'green', 'description': '未发现风险'}
    
    def _assess_political_risk(self, report_data: Dict) -> Dict:
        """评估政治人物风险"""
        risk_reasons = []  # 存储所有风险原因
        
        # 1. 检查ECSS扫描结果
        input_params = report_data.get('input_params', {})
        ecss_hit = False
        if input_params.get('ecss_hit') == 'yes':
            ecss_risk_type = input_params.get('ecss_risk_type', '')
            if '政治' in ecss_risk_type or '官员' in ecss_risk_type:
                ecss_hit = True
                risk_reasons.append(f'ECSS扫描发现政治人物风险：{ecss_risk_type}')
        
        # 2. 使用AI检查股东是否是公众人物
        ai_hit = False
        shareholders_data = report_data.get('shareholders', {}).get('items', [])
        
        if shareholders_data and len(shareholders_data) > 0:
            try:
                # 调用AI检测公众人物
                from ai_summarizer import JudgmentSummarizer
                summarizer = JudgmentSummarizer()
                ai_result = summarizer.check_public_figure(shareholders_data)
                
                if ai_result.get('has_public_figure'):
                    ai_hit = True
                    details = ai_result.get('details', [])
                    if details:
                        # 构建详细说明
                        public_figures = []
                        for detail in details:
                            name = detail.get('name', '未知')
                            fig_type = detail.get('type', '公众人物')
                            public_figures.append(f"{name}（{fig_type}）")
                        risk_reasons.append(f"AI检测发现股东中有公众人物：{', '.join(public_figures)}")
                    else:
                        risk_reasons.append(f"AI检测发现股东中有公众人物：{ai_result.get('reason', '未提供详情')}")
            except Exception as e:
                print(f"⚠️ AI公众人物检测异常: {e}")
                # AI检测失败不影响整体判断，继续使用ECSS结果
        
        # 3. 判断风险等级（任意一个命中就黄灯，都没有就绿灯）
        if ecss_hit or ai_hit:
            # 黄灯：发现风险
            description = '；'.join(risk_reasons)
            return {'color': 'yellow', 'description': description}
        else:
            # 绿灯：未发现风险
            return {'color': 'green', 'description': '未发现风险'}
    
    def _assess_blacklist_risk(self, report_data: Dict) -> Dict:
        """评估黑名单风险"""
        blacklist_info = report_data.get('blacklist_info', {})
        
        if 'error' not in blacklist_info and blacklist_info:
            return {'color': 'red', 'description': '发现黑名单记录'}
        
        # 检查ECSS扫描结果
        input_params = report_data.get('input_params', {})
        if input_params.get('ecss_hit') == 'yes':
            return {'color': 'red', 'description': 'ECSS扫描发现制裁名单匹配'}
            
        return {'color': 'green', 'description': '未发现风险'}
    
    def _assess_admin_risk(self, report_data: Dict) -> Dict:
        """评估行政监管风险"""
        admin_punishment = report_data.get('admin_punishment', {})
        business_abnormal = report_data.get('business_abnormal', {})
        inspection_info = report_data.get('inspection_info', {})
        
        # 🔴 红灯（高风险）条件
        red_flag_reasons = []
        
        # 1. 经营异常有匹配信息
        if 'error' not in business_abnormal and business_abnormal.get('items'):
            red_flag_reasons.append('经营异常')
        
        # 2. 行政处罚（处罚结果包含关键词：吊销、暂扣、降低、限制、责令）
        if 'error' not in admin_punishment and admin_punishment.get('items'):
            severe_keywords = ['吊销', '暂扣', '降低', '限制', '责令']
            for item in admin_punishment.get('items', []):
                punishment_result = str(item.get('punish_result', ''))
                if any(keyword in punishment_result for keyword in severe_keywords):
                    red_flag_reasons.append('严重行政处罚')
                    break
        
        if red_flag_reasons:
            return {'color': 'red', 'description': f'发现{"/".join(red_flag_reasons)}记录'}
        
        # 🟡 黄灯（中风险）条件
        yellow_flag_reasons = []
        
        # 1. 抽查检查中结果类型不通过
        if 'error' not in inspection_info and inspection_info.get('items'):
            for item in inspection_info.get('items', []):
                result_type = str(item.get('result_type', ''))
                if '不通过' in result_type or '不合格' in result_type:
                    yellow_flag_reasons.append('抽查检查不通过')
                    break
        
        # 2. 行政处罚（剔除严重处罚关键词的其他处罚）
        if 'error' not in admin_punishment and admin_punishment.get('items'):
            severe_keywords = ['吊销', '暂扣', '降低', '限制', '责令']
            has_general_punishment = False
            for item in admin_punishment.get('items', []):
                punishment_result = str(item.get('punish_result', ''))
                # 如果处罚结果不包含严重关键词，则为一般处罚
                if not any(keyword in punishment_result for keyword in severe_keywords):
                    has_general_punishment = True
                    break
            if has_general_punishment:
                yellow_flag_reasons.append('一般行政处罚')
        
        if yellow_flag_reasons:
            return {'color': 'yellow', 'description': f'发现{"/".join(yellow_flag_reasons)}记录'}
            
        return {'color': 'green', 'description': '未发现风险'}
    
    def _assess_media_risk(self, report_data: Dict) -> Dict:
        """评估负面媒体风险"""
        news_info = report_data.get('news_info', {})
        
        if 'error' in news_info or not news_info.get('items'):
            return {'color': 'green', 'description': '未发现风险'}
        
        all_news_items = news_info.get('items', [])
        if not all_news_items:
            return {'color': 'green', 'description': '未发现风险'}
        
        # 筛选company_sentiment为"负面"的新闻
        news_items = [item for item in all_news_items if item.get('company_sentiment') == '负面']
        if not news_items:
            return {'color': 'green', 'description': '未发现风险'}
        
        # 🔴 红灯关键词：贪污受贿、欺诈、洗钱
        high_risk_keywords = [
            '贪污', '受贿', '行贿', '贿赂', '欺诈', '诈骗', '洗钱', 
            '腐败', '贪腐', '挪用', '侵占', '职务犯罪'
        ]
        
        high_risk_count = 0
        total_count = len(news_items)
        
        # 检查每条新闻是否包含高风险关键词
        for item in news_items:
            title = str(item.get('title', ''))
            content = str(item.get('content', ''))
            tag = str(item.get('tag', ''))
            
            full_text = f"{title} {content} {tag}"
            if any(keyword in full_text for keyword in high_risk_keywords):
                high_risk_count += 1
        
        # 如果有高风险新闻，返回红灯
        if high_risk_count > 0:
            return {'color': 'red', 'description': f'发现{high_risk_count}条贪污受贿/欺诈/洗钱相关负面报道'}
        
        # 如果有其他负面新闻，返回黄灯
        if total_count > 0:
            return {'color': 'yellow', 'description': f'发现{total_count}条其他负面媒体报道'}
        
        return {'color': 'green', 'description': '未发现风险'}
    
    def _assess_litigation_risk(self, report_data: Dict) -> Dict:
        """评估诉讼风险"""
        # 获取裁判文书数据（使用lawsuit_data字段）
        lawsuit_data_result = report_data.get('lawsuit_data', {})
        restricted_consumption = report_data.get('restricted_consumption', {})
        
        # 从lawsuit_data结果中提取lawsuit_details数组
        if 'error' in lawsuit_data_result:
            # 如果获取失败，返回绿灯
            return {'color': 'green', 'description': '未发现风险'}
        
        lawsuit_details = lawsuit_data_result.get('lawsuit_details', [])
        
        # 统计总案件数和被告案件数
        total_cases = len(lawsuit_details)
        defendant_cases = []
        
        # 被告身份关键词
        defendant_roles = ['被告', '被申请人', '被上诉人', '被执行人']
        
        # 🔴 红灯关键词：贪污受贿、欺诈、洗钱案由
        high_risk_case_causes = [
            '贪污罪', '挪用公款罪', '受贿罪', '单位受贿罪', '行贿罪', '对单位行贿罪',
            '介绍贿赂罪', '单位行贿罪', '巨额财产来源不明罪', '隐瞒境外存款罪',
            '私分国有资产罪', '私分罚没财物罪', '利用影响力受贿罪', '对有影响力的人行贿罪',
            '非国家工作人员受贿罪', '对非国家工作人员行贿罪', '对外国公职人员、国际公共组织官员行贿罪',
            '串通投标罪', '公司、企业人员受贿罪', '诈骗罪', '合同诈骗罪', '集资诈骗罪',
            '贷款诈骗罪', '票据诈骗罪', '金融凭证诈骗罪', '信用证诈骗罪', '信用卡诈骗罪',
            '有价证券诈骗罪', '保险诈骗罪', '骗取出口退税罪', '洗钱罪'
        ]
        
        high_risk_defendant_cases = 0
        
        # 分析每个案件
        for case_item in lawsuit_details:
            detail = case_item.get('detail', {})
            list_item = case_item.get('list_item', {})
            
            # 获取当事人身份（优先使用list_item中的role）
            role = list_item.get('role', '')
            case_cause = detail.get('case_cause', '')
            
            # 检查是否为被告身份
            is_defendant = any(defendant_role in role for defendant_role in defendant_roles)
            
            if is_defendant:
                defendant_cases.append(case_item)
                
                # 检查是否为高风险案由
                if case_cause in high_risk_case_causes:
                    high_risk_defendant_cases += 1
        
        defendant_count = len(defendant_cases)
        
        # 检查是否有限制高消费记录
        has_restricted_consumption = ('error' not in restricted_consumption and 
                                    restricted_consumption.get('items'))
        
        # 🔴 红灯条件：作为被告有贪污受贿/欺诈/洗钱案由 + 有被限制高消费
        if high_risk_defendant_cases > 0 and has_restricted_consumption:
            return {
                'color': 'red', 
                'description': f'发现裁判文书{total_cases}起，作为被告/被申请人/被上诉人/被执行人的{defendant_count}起，其中{high_risk_defendant_cases}起涉及贪污受贿/欺诈/洗钱，且有限制高消费记录'
            }
        
        # 🟡 黄灯条件：有诉讼记录但不满足红灯条件
        if total_cases > 0:
            description_parts = [f'发现裁判文书{total_cases}起']
            if defendant_count > 0:
                description_parts.append(f'作为被告/被申请人/被上诉人/被执行人的{defendant_count}起')
            if high_risk_defendant_cases > 0:
                description_parts.append(f'其中{high_risk_defendant_cases}起涉及贪污受贿/欺诈/洗钱')
            if has_restricted_consumption:
                description_parts.append('有限制高消费记录')
            
            return {
                'color': 'yellow', 
                'description': '，'.join(description_parts)
            }
        
        return {'color': 'green', 'description': '未发现风险'}

    def generate_report(self, report_data: Dict, output_path: str = None, logo_path: str = None) -> str:
        """
        生成完整的尽职调查报告
        
        Args:
            report_data: 报告数据
            output_path: 输出路径（可选）
            logo_path: ZTE logo图片路径（可选）
        """
        company_name = report_data.get('input_params', {}).get('company_name', '未知企业')
        
        # 1. 添加标题页和免责声明
        self._add_title_page(company_name, logo_path=logo_path)
        self._add_disclaimer()
        
        # 2. 添加目录
        self._add_table_of_contents()
        
        # 3. 添加分节符，从这里开始重新编号页码（从1开始）
        self._add_section_break_and_restart_page_numbers()
        
        # 4. 风险目录及风险解读 (章节 1) - 这是第1页
        self._generate_risk_summary_table(report_data)
        self._add_risk_analysis_section(report_data)
        
        # 4. 公司基本信息 (章节 2)
        self._add_company_info_main_section(report_data)
        
        # 5. ECSS系统扫描 (章节 3)
        self._add_ecss_section(report_data)
        
        # 6. 添加页码
        self._add_page_numbers()
        
        # 生成输出路径
        if output_path is None:
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = f"尽调报告_{company_name}_{timestamp}.docx"
            output_path = os.path.join(tempfile.gettempdir(), filename)
        
        # 保存文档
        self.doc.save(output_path)
        print(f"✅ Word文档已生成: {output_path}")
        
        # 自动更新目录（使目录在首次打开时就是完整的）
        self._update_toc_fields(output_path)
        
        return output_path

    def _generate_lawsuit_summary(self, lawsuit_list: List[Dict], report_generator=None) -> str:
        """
        生成裁判文书阅读总结
        筛选出作为被告/被申请人/被上诉人/被执行人的案件并进行统计分析
        """
        from ai_summarizer import JudgmentSummarizer
        
        # 被告身份的关键词
        defendant_roles = ['被告', '被申请人', '被上诉人', '被执行人']
        
        # 筛选出作为被告等身份的案件
        defendant_cases = []
        print(f"🔍 开始筛选被告案件，总案件数：{len(lawsuit_list)}")
        for item in lawsuit_list:
            role = item.get('role', '')
            print(f"  案件角色：{role}")
            if any(defendant_role in role for defendant_role in defendant_roles):
                defendant_cases.append(item)
                print(f"  ✅ 匹配被告角色：{role}")
        
        print(f"📊 筛选出被告案件数：{len(defendant_cases)}")
        if not defendant_cases:
            print("❌ 没有找到被告角色的案件")
            return ""
        
        # 统计基本信息
        total_cases = len(defendant_cases)
        
        # 按案件类型分类统计
        criminal_count = 0
        civil_count = 0
        criminal_amount = 0.0
        civil_amount = 0.0
        
        # 用于记录最大判决金额的案件
        max_amount_case = None
        max_amount = 0.0
        
        # 遍历案件进行统计
        for case in defendant_cases:
            case_type = case.get('type', '')
            case_role = case.get('role', '')
            case_no = case.get('case_no', '')
            
            # 从列表数据中获取金额信息
            sub_amount = case.get('sub_amount', 0)
            amount = float(sub_amount) if isinstance(sub_amount, (int, float)) and sub_amount > 0 else 0.0
            
            print(f"  案件：{case_no}，类型：{case_type}，金额：{amount}")
            
            # 按案件类型分类
            if '刑事' in case_type:
                criminal_count += 1
                criminal_amount += amount
                print(f"    归类为刑事案件")
            elif '民事' in case_type:
                civil_count += 1
                civil_amount += amount
                print(f"    归类为民事案件")
            else:
                print(f"    未归类案件类型：{case_type}")
            
            # 记录最大金额案件
            if amount > max_amount:
                max_amount = amount
                max_amount_case = case
                print(f"    🏆 更新最大金额案件：{case_no}，金额：{amount}")
        
        print(f"📈 统计结果：刑事{criminal_count}件({criminal_amount}元)，民事{civil_count}件({civil_amount}元)")
        print(f"💰 最大金额案件：{max_amount_case.get('case_no', '') if max_amount_case else '无'}，金额：{max_amount}")
        
        # 总判决金额
        total_amount = criminal_amount + civil_amount
        
        # 构建总结文本
        summary_parts = []
        
        # 基本统计
        summary_parts.append(f"该公司作为被告/被申请人/被上诉人/被执行人，案件数量{total_cases}件")
        
        # 总是显示判决金额，即使为0
        summary_parts.append(f"，判决金额{total_amount:,.2f}元")
        
        # 分类统计
        type_stats = []
        if criminal_count > 0:
            type_stats.append(f"其中刑事案件{criminal_count}件，判决金额{criminal_amount:,.2f}元")
        
        if civil_count > 0:
            type_stats.append(f"民事案件{civil_count}件，判决金额{civil_amount:,.2f}元")
        
        # 如果有分类统计，添加分号连接
        if type_stats:
            summary_parts.append("，")
            summary_parts.append("；".join(type_stats))
        
        summary_parts.append("。")
        
        # 最大金额案件详情
        if max_amount_case and max_amount > 0:
            case_no = max_amount_case.get('case_no', '')
            case_role = max_amount_case.get('role', '')
            case_cause = max_amount_case.get('case_cause', '')
            
            summary_parts.append(f"其中判决金额最大的案件是{case_no}，")
            summary_parts.append(f"目标实体作为{case_role}因{case_cause}")
            
            # 只有在提供了report_generator时才尝试获取详细支付信息
            if report_generator:
                print(f"🔍 正在获取最大金额案件详情：{case_no}...")
                case_details = self._get_max_amount_case_details(max_amount_case, report_generator)
                
                if case_details:
                    summary_parts.append(f"被要求支付{case_details}")
                else:
                    summary_parts.append(f"被要求支付{max_amount:,.2f}元")
            else:
                summary_parts.append(f"被要求支付{max_amount:,.2f}元")
            
            summary_parts.append("。")
        
        final_summary = "".join(summary_parts)
        print(f"📝 生成的总结：{final_summary}")
        return final_summary

    def _get_max_amount_case_details(self, case_item: Dict, report_generator) -> str:
        """获取最大金额案件的具体支付详情"""
        case_id = case_item.get('id', '')
        if not case_id:
            return ""
        
        try:
            # 调用裁判文书详情API（使用已定义的函数）
            print(f"📄 正在获取案件详情：{case_id}")
            detail_result = report_generator.get_lawsuit_detail(case_id)
            
            if detail_result.get("status") == "200":
                detail_data = detail_result.get("data", {})
                content = detail_data.get("content", "")
                
                if content:
                    print("🤖 正在使用AI分析判决书内容...")
                    # 使用AI分析判决书内容
                    return self._extract_payment_details_with_ai(content)
            
        except Exception as e:
            print(f"❌ 获取案件详情失败：{e}")
        
        return ""

    def _extract_payment_details_with_ai(self, content: str) -> str:
        """使用AI从判决书内容中提取具体的支付详情"""
        from ai_summarizer import JudgmentSummarizer
        
        try:
            summarizer = JudgmentSummarizer()
            
            # 特定的提示词，专门用于提取支付详情
            payment_prompt = f"""
请从以下判决书内容中提取被告需要支付的具体费用项目和金额。

输出格式模板：目标实体作为XX身份（被告/被申请人身份）因XX（说明案由）被要求支付XX费用XX元

输出格式示例：因劳动争议被要求支付解除劳动合同经济补偿金 52429.17 元、2020 年 2 月工资差额 3379.2 元、2019 年未休年休假工资 7612.22 元

要求：
1. 提取所有被告需要支付的费用项目
2. 保持费用项目的完整名称
3. 精确提取金额数字
4. 用顿号（、）分隔多个费用项目
5. 严格按照输出格式模板，不要添加任何解释或前缀
6. 只输出支付内容部分，格式为：因XX被要求支付[费用项目名称] [具体金额] 元、[费用项目名称] [具体金额] 元

判决书内容：
{content}
"""
            
            # 调用AI分析
            result = summarizer.client.chat.completions.create(
                model=summarizer.model,
                messages=[
                    {"role": "user", "content": payment_prompt}
                ],
                max_tokens=500,
                temperature=0.1
            )
            
            payment_details = result.choices[0].message.content.strip()
            
            # 清理AI返回的内容，移除可能的前缀
            payment_details = payment_details.replace("被要求支付", "").replace("需要支付", "").strip()
            
            if payment_details and len(payment_details) > 10:  # 基本的内容检查
                print(f"✅ AI提取支付详情成功：{payment_details[:100]}...")
                return payment_details
                
        except Exception as e:
            print(f"❌ AI分析判决书内容失败：{e}")
        
        return ""

    def _add_risk_analysis_section(self, report_data: Dict):
        """添加风险总结及解读章节 (1.2)"""
        self._add_heading_with_font('1.2. 风险总结及解读', level=2)
        
        # --- AI风险提示 ---
        self._add_heading_with_font('AI风险提示：', level=3)
        risk_summary = self._generate_ai_risk_summary(report_data)
        self.doc.add_paragraph(risk_summary)
        
        # --- AI风险解读 ---
        self._add_heading_with_font('AI风险解读：', level=3)
        risk_interpretation = self._generate_ai_risk_interpretation(report_data)
        # 将AI返回的内容转换为Word格式
        self._add_ai_interpretation_to_doc(risk_interpretation)
    
    def _generate_ai_risk_summary(self, report_data: Dict) -> str:
        """根据报告数据生成AI风险提示"""
        print("🤖 正在生成AI风险提示...")
        
        # 1. 构建风险摘要
        risk_factors = []
        
        # 基本信息风险
        basic_info_risk = self._assess_basic_info_risk(report_data)
        if basic_info_risk['color'] != 'green':
            risk_factors.append(f"基本信息：{basic_info_risk['description']}")
            
        # 黑名单/制裁风险
        blacklist_risk = self._assess_blacklist_risk(report_data)
        if blacklist_risk['color'] != 'green':
            risk_factors.append(f"黑名单/制裁：{blacklist_risk['description']}")
        
        # 行政监管风险
        admin_risk = self._assess_admin_risk(report_data)
        if admin_risk['color'] != 'green':
            risk_factors.append(f"行政监管：{admin_risk['description']}")
            
        # 负面媒体风险
        media_risk = self._assess_media_risk(report_data)
        if media_risk['color'] != 'green':
            risk_factors.append(f"负面媒体：{media_risk['description']}")
            
        # 诉讼风险
        litigation_risk = self._assess_litigation_risk(report_data)
        if litigation_risk['color'] != 'green':
            risk_factors.append(f"诉讼：{litigation_risk['description']}")
            
        if not risk_factors:
            return "通过对各项风险因素的综合评估，未发现需要特别警示的风险点。"

        risk_summary_text = "\n".join(f"- {factor}" for factor in risk_factors)
        
        # 2. 设置AI提示词
        prompt = f"""
你是一位专业的尽职调查风险分析师。请根据以下风险摘要，生成一段不超过200字的【AI风险提示】，对所有已识别的风险进行概括性总结。

要求：
1. 语言专业、客观、精炼。
2. 从最重要的风险开始说起（例如：黑名单、严重行政处罚、高风险诉讼）。
3. 只总结摘要中存在的风险，不要进行任何推测。
4. 直接输出总结内容，不要添加任何前缀或标题。

【风险摘要】:
{risk_summary_text}
"""
        
        # 3. 调用AI
        try:
            from ai_summarizer import JudgmentSummarizer
            summarizer = JudgmentSummarizer()
            response = summarizer.client.chat.completions.create(
                model=summarizer.model,
                messages=[{"role": "user", "content": prompt}],
                max_tokens=500,
                temperature=0.2,
            )
            summary = response.choices[0].message.content.strip()
            print("✅ AI风险提示生成成功。")
            return summary
        except Exception as e:
            print(f"❌ 生成AI风险提示失败: {e}")
            return "AI风险提示生成失败，请检查API配置或网络连接。"

    def _generate_ai_risk_interpretation(self, report_data: Dict) -> str:
        """根据报告数据生成AI风险解读（通用企业风险分析）"""
        print("🤖 正在生成AI风险解读...")
        
        # 1. 构建报告摘要数据
        report_summary = self._build_report_summary_for_ai(report_data)
        
        # 2. 设置AI提示词（根据修改意见V1第七条）
        prompt = f"""### 一、角色与核心目标定位
你是具备通用企业合规风险分析能力的专业顾问，需基于任意一份"企业合规尽职调查报告"全文开展风险识别。核心目标是从报告公开信息中，客观提取可能影响合作决策、合规经营、资产安全、欺诈洗钱受贿的风险点，不允许添加报告外主观信息，也不遗漏报告内关键风险线索。

**【严格禁止】：绝对不允许对未来进行任何预测、假设或推断性表述，如"若后续...则可能..."、"如果...将会..."、"未来可能..."等。所有分析必须基于报告中已存在的事实数据。**

### 二、通用风险识别维度与分析要求
需覆盖但不限于以下6大通用维度，每个维度分析需严格对应报告原文内容，不得主观臆断，不得对未来做任何预测：

1. **基本信息风险**：核查报告中"公司基本信息"模块，重点关注企业登记状态（如是否为注销/吊销/存续异常）、实缴资本为0或低于1万以下、员工人数或参保人数为0的情形。**只描述报告中已存在的事实状态，不对未来可能的情况进行推测。**

2. **诉讼与执行风险**：梳理"诉讼信息"模块，区分已结案/未结案案件，统计企业作为被告/被执行人的案件数量、案由（如金融借款纠纷、侵权纠纷）、涉及金额、判决结果及限制高消费记录，判断是否存在持续性法律纠纷风险；**重点关注企业是否存在行贿的案由，若有，高亮标注出来；若企业立案信息中借贷合同纠纷、金融借款合同纠纷多，其作为被执行人的金额高（超过100万人民币），判断是否存在经营不善的风险。**

3. **行政监管风险**：查看"行政监管及黑名单信息"模块，识别是否有行政处罚、经营异常、严重违法失信记录，以及是否被列入行业黑名单或制裁管制名单，明确违规类型与处理结果。

4. **负面舆情风险**：分析"负面报道信息"模块，筛选涉及企业信誉、经营问题的报道（如股权质押、股份冻结、票据逾期、产品质量问题等），统计相关事件的发生频率、涉及金额及影响范围，判断是否形成负面舆情链条；重点关注涉及贪污腐败贿赂的新闻报道，特别是近期的报告，若有标注出来。

### 三、输出格式通用标准
无论报告涉及哪家企业，均需按以下结构输出，确保条理统一、重点清晰：

1. **风险总览**：简要说明从报告中识别出的风险总数、核心风险类别（如"共识别3类核心风险，分别为诉讼执行风险、负面舆情风险"），及整体风险等级判断（如"整体风险等级为中等，需重点关注未结案诉讼与高比例股权质押"）。

2. **分维度风险详情**：每个风险维度单独成节，每类风险需包含"风险表现-报告原文依据-潜在影响"三部分：
   - 风险表现：简明描述风险的具体情况（如"企业存在2起未结案金融借款纠纷，涉及金额合计5000万元"）；
   - 报告原文依据：精准引用报告章节、表格或原文表述（如"报告2.5.2立案信息显示，（2025）XX民初XX号为金融借款合同纠纷，立案时间2025-XX-XX，案件状态为审理"）；
   - 潜在影响：**基于报告中已存在的事实**，分析该风险对企业经营、合作或合规的具体影响。**严禁使用"若后续..."、"如果...将..."、"未来可能..."等假设性表述。**正确示例："报告显示企业存在未结案借款纠纷，表明企业当前面临债务偿还压力。"错误示例："若后续诉讼败诉，则可能导致..."

3. **通用核查建议**：针对识别出的风险，提出可落地的后续核查方向（如"建议进一步获取企业近3年完整财务报表，核实未结案诉讼的最新进展及预计负债"）。**核查建议可以涉及未来行动，但风险分析部分不得预测未来。**

### 四、报告数据摘要
以下是需要分析的企业尽职调查报告摘要数据：

{report_summary}

### 五、请开始分析
请严格按照上述要求，对报告进行全面风险分析，输出风险总览、分维度风险详情和通用核查建议。

**再次强调：所有风险分析必须基于报告中已存在的客观事实，绝对禁止使用任何假设性、预测性语言，如"若...则..."、"如果...将..."、"未来可能..."、"后续可能..."等表述。**
"""
        
        # 3. 调用AI
        try:
            from ai_summarizer import JudgmentSummarizer
            summarizer = JudgmentSummarizer()
            
            if not summarizer.client:
                print("⚠️  未配置AI，跳过风险解读生成")
                return "未配置AI，无法生成风险解读。建议在.env文件中配置QIANWEN_API_KEY。"
            
            response = summarizer.client.chat.completions.create(
                model=summarizer.model,
                messages=[
                    {"role": "system", "content": "你是具备通用企业合规风险分析能力的专业顾问。"},
                    {"role": "user", "content": prompt}
                ],
                max_tokens=4000,
                temperature=0.3,
            )
            interpretation = response.choices[0].message.content.strip()
            print("✅ AI风险解读生成成功。")
            return interpretation
        except Exception as e:
            print(f"❌ 生成AI风险解读失败: {e}")
            return f"AI风险解读生成失败：{str(e)}\n建议检查API配置或网络连接。"
    
    def _build_report_summary_for_ai(self, report_data: Dict) -> str:
        """
        构建用于AI分析的报告摘要
        
        核心原则：发送给AI的数据必须与Word文档中实际显示的数据完全同步
        这样AI才能准确引用"报告原文依据"
        """
        summary_parts = []
        
        # 1. 基本信息（完整发送，数据量小）
        basic_info = report_data.get('basic_info', {})
        if basic_info:
            summary_parts.append("## 1. 公司基本信息")
            summary_parts.append(f"- 企业名称: {basic_info.get('name', 'N/A')}")
            summary_parts.append(f"- 登记状态: {basic_info.get('status', 'N/A')}")
            summary_parts.append(f"- 注册资本: {basic_info.get('registCapi', 'N/A')}")
            summary_parts.append(f"- 实缴资本: {basic_info.get('actualCapi', 'N/A')}")
            summary_parts.append(f"- 成立日期: {basic_info.get('startDate', 'N/A')}")
            summary_parts.append(f"- 统一社会信用代码: {basic_info.get('creditNo', 'N/A')}")
            summary_parts.append(f"- 法定代表人: {basic_info.get('operName', 'N/A')}")
        
        # 2. 诉讼信息（与Word文档完全同步）
        summary_parts.append("\n## 2. 诉讼与执行信息")
        
        # 2.1 裁判文书（只发送Word文档中实际显示的被告身份案件）
        lawsuit_details = report_data.get('lawsuit_data', {}).get('lawsuit_details', [])
        if lawsuit_details:
            # 使用与Word文档完全相同的筛选和排序逻辑
            filtered_criminal, filtered_civil = self._get_filtered_lawsuit_cases_for_ai(lawsuit_details)
            
            total_filtered = len(filtered_criminal) + len(filtered_civil)
            summary_parts.append(f"### 2.5.2 详细裁判文书信息（Word文档实际显示：被告身份）")
            summary_parts.append(f"- 总数: {total_filtered}条")
            summary_parts.append(f"  - 刑事案件: {len(filtered_criminal)}条")
            summary_parts.append(f"  - 民事案件: {len(filtered_civil)}条")
            
            # 只发送Word文档中实际显示的案件摘要（案号+案由，不发送判决内容以节省Token）
            if filtered_criminal:
                summary_parts.append(f"\n  刑事案件列表（与Word文档显示完全一致）：")
                for i, case in enumerate(filtered_criminal, 1):
                    detail = case.get('detail', {})
                    case_no = detail.get('case_no', 'N/A')
                    cause = detail.get('case_cause', 'N/A')
                    date = detail.get('date', 'N/A')
                    summary_parts.append(f"    {i}. [{date}] {cause}（{case_no}）")
            
            if filtered_civil:
                summary_parts.append(f"\n  民事案件列表（与Word文档显示完全一致）：")
                for i, case in enumerate(filtered_civil, 1):
                    detail = case.get('detail', {})
                    case_no = detail.get('case_no', 'N/A')
                    cause = detail.get('case_cause', 'N/A')
                    date = detail.get('date', 'N/A')
                    summary_parts.append(f"    {i}. [{date}] {cause}（{case_no}）")
        else:
            summary_parts.append("### 2.5.2 详细裁判文书信息")
            summary_parts.append("- 未获取到裁判文书详情")
        
        # 2.2 被执行信息（只发送Word文档中实际显示的status='0'执行中案件）
        executed_person = report_data.get('executed_person', {}).get('items', [])
        active_executed = [e for e in executed_person if e.get('status') == '0']
        if active_executed:
            # 按立案日期排序（与Word文档一致）
            active_executed.sort(key=lambda x: x.get('case_date', '1900-01-01'), reverse=True)
            
            summary_parts.append(f"\n### 2.5.3 被执行信息（Word文档实际显示：执行中）")
            summary_parts.append(f"- 执行中案件数: {len(active_executed)}条")
            total_amount = sum([float(e.get('amount', 0) or 0) for e in active_executed])
            if total_amount > 0:
                summary_parts.append(f"- 执行总金额: {total_amount:.2f}元")
            
            # 发送所有执行中案件的详细信息（通常不多，<50条）
            summary_parts.append(f"- 详细列表（与Word文档显示完全一致）：")
            for i, item in enumerate(active_executed, 1):
                case_no = item.get('case_number', 'N/A')
                amount = item.get('amount', 0)
                court = item.get('court', 'N/A')
                date = item.get('case_date', 'N/A')
                summary_parts.append(f"  {i}. [{date}] {case_no}，执行金额{amount}元，{court}")
        
        # 2.3 立案信息（只发送Word文档中实际显示的未结案案件）
        case_info = report_data.get('case_info', {}).get('items', [])
        active_cases = [c for c in case_info if c.get('case_status') != '已结案']
        if active_cases:
            summary_parts.append(f"\n### 2.5.4 立案信息（Word文档实际显示：未结案）")
            summary_parts.append(f"- 未结案件数: {len(active_cases)}条")
            
            # 统计案由分布（Word文档有图表统计）
            case_causes = {}
            for case in active_cases:
                cause = case.get('case_cause', 'N/A')
                case_causes[cause] = case_causes.get(cause, 0) + 1
            
            # 列出TOP10案由（与Word文档图表对应）
            top_causes = sorted(case_causes.items(), key=lambda x: x[1], reverse=True)[:10]
            if top_causes:
                summary_parts.append(f"- 主要案由TOP10（与Word文档图表对应）：")
                for cause, count in top_causes:
                    summary_parts.append(f"  - {cause}: {count}条")
        
        # 3. 行政监管信息（Word文档显示全部，但我们只发送前50条以控制Token）
        summary_parts.append("\n## 3. 行政监管信息")
        
        admin_penalty = report_data.get('admin_punishment', {}).get('items', [])
        if admin_penalty:
            summary_parts.append(f"### 2.6.1 行政处罚信息（Word文档实际显示）")
            summary_parts.append(f"- 总数: {len(admin_penalty)}条")
            
            # 只发送前50条（控制Token，但注明总数）
            display_count = min(50, len(admin_penalty))
            if display_count > 0:
                summary_parts.append(f"- 详细列表（前{display_count}条，共{len(admin_penalty)}条）：")
                for i, penalty in enumerate(admin_penalty[:display_count], 1):
                    reason = penalty.get('reason', 'N/A')
                    amount = penalty.get('punish_amnt', 'N/A')
                    date = penalty.get('date', 'N/A')
                    summary_parts.append(f"  {i}. [{date}] {reason}，罚款{amount}")
        
        business_abnormal = report_data.get('business_abnormal', {}).get('items', [])
        if business_abnormal:
            active_abnormal = [b for b in business_abnormal if str(b.get('disabled', '0')) != '1']
            summary_parts.append(f"\n### 2.6.2 经营异常信息")
            summary_parts.append(f"- 总数: {len(business_abnormal)}条（当前有效: {len(active_abnormal)}条）")
        
        serious_illegal = report_data.get('serious_illegal', {}).get('execution', [])
        if serious_illegal:
            active_illegal = [s for s in serious_illegal if s.get('is_history') != 1]
            summary_parts.append(f"\n### 2.6.3 严重违法失信企业信息")
            summary_parts.append(f"- 总数: {len(serious_illegal)}条（当前有效: {len(active_illegal)}条）")
        
        # 4. 负面报道信息（筛选company_sentiment为负面，已AI去重，按优先级显示）
        all_news_info = report_data.get('news_info', {}).get('items', [])
        if all_news_info:
            # 筛选company_sentiment为"负面"的新闻
            news_info = [item for item in all_news_info if item.get('company_sentiment') == '负面']
            
            if news_info:
                summary_parts.append("\n## 4. 负面报道信息")
                summary_parts.append(f"### 2.7 负面报道信息（Word文档实际显示，已AI去重，company_sentiment=负面）")
                
                # 定义高风险关键词
                high_risk_keywords = ['贪污', '受贿', '行贿', '贿赂', '欺诈', '诈骗', '洗钱', '腐败', '贪腐', '挪用', '侵占', '职务犯罪']
                
                # 分类新闻
                high_risk_news = []
                other_news = []
                for item in news_info:
                    text = f"{item.get('title', '')} {item.get('content', '')} {item.get('tag', '')}"
                    if any(kw in text for kw in high_risk_keywords):
                        high_risk_news.append(item)
                    else:
                        other_news.append(item)
                
                # 按发布日期排序
                high_risk_news.sort(key=lambda x: x.get('time', '1900-01-01'), reverse=True)
                other_news.sort(key=lambda x: x.get('time', '1900-01-01'), reverse=True)
                
                # 按优先级组合新闻（与Word文档逻辑一致）
                if len(high_risk_news) >= 20:
                    news_display = high_risk_news
                elif len(high_risk_news) > 0:
                    need_count = 20 - len(high_risk_news)
                    news_display = high_risk_news + other_news[:need_count]
                else:
                    news_display = other_news[:20]
                
                summary_parts.append(f"- 总数: {len(news_info)}条（company_sentiment=负面，已AI去重）")
                summary_parts.append(f"  - 贿赂/欺诈/洗钱相关: {len(high_risk_news)}条")
                summary_parts.append(f"  - 其他负面: {len(other_news)}条")
                summary_parts.append(f"- Word文档显示: {len(news_display)}条（优先显示高风险）")
                
                # 发送Word文档中实际显示的新闻
                summary_parts.append(f"- 详细列表（与Word文档显示完全一致）：")
                for i, news in enumerate(news_display, 1):
                    title = news.get('title', 'N/A')
                    time = news.get('time', 'N/A')
                    tag = news.get('tag', 'N/A')
                    # 标注是否为高风险新闻
                    risk_mark = "【高风险】" if news in high_risk_news else ""
                    summary_parts.append(f"  {i}. [{time}] {tag}：{risk_mark}{title}")
        
        result = "\n".join(summary_parts)
        
        # 输出摘要统计（用于监控Token消耗）
        char_count = len(result)
        estimated_tokens = char_count // 2  # 中文约2字符=1token
        print(f"📊 AI分析摘要生成完成")
        print(f"   - 字符数: {char_count}")
        print(f"   - 预估Tokens: {estimated_tokens}")
        
        return result
    
    def _get_filtered_lawsuit_cases_for_ai(self, lawsuit_details: list) -> tuple:
        """
        获取Word文档中实际显示的裁判文书案件（被告身份）
        使用与Word文档完全相同的筛选和排序逻辑
        
        Returns:
            (filtered_criminal_cases, filtered_civil_cases)
        """
        # 定义高风险案由（与Word文档一致）
        corruption_causes = {
            '贪污罪', '挪用公款罪', '受贿罪', '单位受贿罪', '行贿罪', '对单位行贿罪', 
            '介绍贿赂罪', '单位行贿罪', '巨额财产来源不明罪', '隐瞒境外存款罪', 
            '私分国有资产罪', '私分罚没财物罪', '利用影响力受贿罪', '对有影响力的人行贿罪', 
            '非国家工作人员受贿罪', '对非国家工作人员行贿罪', '对外国公职人员、国际公共组织官员行贿罪', 
            '串通投标罪', '公司、企业人员受贿罪', '商业贿赂不正当竞争纠纷', '串通投标不正当竞争纠纷'
        }
        fraud_keywords = ['诈骗罪', '合同诈骗罪', '集资诈骗罪', '贷款诈骗罪', '票据诈骗罪', 
                         '金融凭证诈骗罪', '信用证诈骗罪', '信用卡诈骗罪', '有价证券诈骗罪', 
                         '保险诈骗罪', '骗取出口退税罪', '欺诈责任纠纷', '欺诈纠纷']
        money_laundering_causes = {'洗钱罪'}
        
        def is_high_risk_case(case_cause, case_type=''):
            if not case_cause: return False
            if '刑事' in case_type:
                if case_cause in corruption_causes or case_cause in money_laundering_causes:
                    return True
                return any(keyword in case_cause for keyword in fraud_keywords)
            elif '民事' in case_type:
                civil_high_risk_causes = {'商业贿赂不正当竞争纠纷', '串通投标不正当竞争纠纷'}
                civil_fraud_keywords = ['欺诈责任纠纷', '欺诈纠纷']
                if case_cause in civil_high_risk_causes:
                    return True
                return any(keyword in case_cause for keyword in civil_fraud_keywords)
            if case_cause in corruption_causes or case_cause in money_laundering_causes:
                return True
            return any(keyword in case_cause for keyword in fraud_keywords)
        
        def filter_and_sort_cases_by_priority(cases, case_type=''):
            tier1_cases = []
            tier2_cases = []
            defendant_roles = ['被告', '被申请人', '被上诉人', '被执行人']
            
            for case_detail in cases:
                detail = case_detail.get('detail', {})
                list_item = case_detail.get('list_item', {})
                target_role = list_item.get('role', '')
                
                if not target_role:
                    relation = detail.get('relation', [])
                    for rel in relation:
                        if rel.get('name'):
                            target_role = rel.get('role', '')
                            break
                
                title = detail.get('title', '')
                is_defendant = any(defendant_role in target_role for defendant_role in defendant_roles)
                
                if is_defendant:
                    if '判决书' in title:
                        tier1_cases.append(case_detail)
                    elif '裁定书' in title or '决定书' in title:
                        tier2_cases.append(case_detail)
                    else:
                        tier1_cases.append(case_detail)
            
            def get_sort_key(case_detail):
                detail = case_detail.get('detail', {})
                case_cause = detail.get('case_cause', '')
                is_high_risk = is_high_risk_case(case_cause, case_type)
                judge_date = detail.get('date', '1900-01-01')
                try:
                    from datetime import datetime
                    date_obj = datetime.strptime(judge_date, '%Y-%m-%d')
                except:
                    from datetime import datetime
                    date_obj = datetime(1900, 1, 1)
                return (0 if is_high_risk else 1, -date_obj.timestamp())
            
            tier1_sorted = sorted(tier1_cases, key=get_sort_key)
            tier2_sorted = sorted(tier2_cases, key=get_sort_key)
            
            return tier1_sorted + tier2_sorted
        
        # 分类并筛选排序（与Word文档一致）
        criminal_cases = []
        civil_cases = []
        
        for item in lawsuit_details:
            detail = item.get('detail', {})
            list_item = item.get('list_item', {})
            case_type = detail.get('type', '') or list_item.get('type', '')
            
            if '刑事' in case_type:
                criminal_cases.append(item)
            elif '民事' in case_type:
                civil_cases.append(item)
        
        filtered_criminal = filter_and_sort_cases_by_priority(criminal_cases, '刑事')
        filtered_civil = filter_and_sort_cases_by_priority(civil_cases, '民事')
        
        return filtered_criminal, filtered_civil
    
    def _add_ai_interpretation_to_doc(self, interpretation_text: str):
        """
        将AI风险解读文本添加到Word文档
        处理简单的Markdown格式（标题、列表、加粗）
        
        Args:
            interpretation_text: AI返回的风险解读文本
        """
        import re
        
        if not interpretation_text or interpretation_text.strip() in ['N/A', '', '未配置AI，无法生成风险解读。建议在.env文件中配置QIANWEN_API_KEY。']:
            self.doc.add_paragraph(interpretation_text)
            return
        
        lines = interpretation_text.split('\n')
        
        for line in lines:
            line = line.strip()
            if not line:
                continue
            
            # 处理Markdown标题（#、##、###）- 都使用正文格式，加粗显示
            if line.startswith('#'):
                # 完全去除所有#号和空格
                heading_text = re.sub(r'^#{1,6}\s*', '', line).strip()
                # 去除**加粗标记
                heading_text = heading_text.replace('**', '')
                # 去除开头的数字编号（如 "1. "）
                heading_text = re.sub(r'^\d+\.\s*', '', heading_text)
                
                # 创建加粗的正文段落（宋体小四加粗）
                from docx.shared import Pt
                from docx.oxml.ns import qn
                p = self.doc.add_paragraph()
                run = p.add_run(heading_text)
                run.bold = True
                run.font.name = 'Songti SC'  # 宋体
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                run.font.size = Pt(12)  # 小四
                
            # 处理列表项（- 或 * 开头）
            elif line.startswith('-') or line.startswith('*'):
                list_text = line[1:].strip()
                # 创建列表段落，并处理**加粗标记
                p = self.doc.add_paragraph(style='List Bullet')
                self._add_text_with_bold(p, list_text)
                
            # 处理普通段落
            else:
                # 创建普通段落，并处理**加粗标记
                p = self.doc.add_paragraph()
                self._add_text_with_bold(p, line)
    
    def _add_text_with_bold(self, paragraph, text: str):
        """
        向段落中添加文本，处理**加粗标记
        
        Args:
            paragraph: python-docx段落对象
            text: 包含**标记的文本
        """
        import re
        from docx.shared import Pt
        from docx.oxml.ns import qn
        
        # 分割文本：普通文本和加粗文本交替
        # 使用正则表达式匹配 **文本**
        parts = re.split(r'(\*\*.*?\*\*)', text)
        
        for part in parts:
            if not part:
                continue
            
            if part.startswith('**') and part.endswith('**'):
                # 加粗文本
                bold_text = part[2:-2]  # 去除**标记
                run = paragraph.add_run(bold_text)
                run.bold = True
                run.font.name = 'Songti SC'  # 宋体
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                run.font.size = Pt(12)  # 小四
            else:
                # 普通文本
                run = paragraph.add_run(part)
                run.font.name = 'Songti SC'  # 宋体
                run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                run.font.size = Pt(12)  # 小四
    
    def _process_bold_text(self, text: str) -> str:
        """
        处理文本中的**加粗标记（简化版本，直接去除标记）
        此函数保留用于向后兼容，推荐使用_add_text_with_bold
        
        Args:
            text: 包含**标记的文本
        
        Returns:
            处理后的文本
        """
        return text.replace('**', '')
    
    def _add_company_info_main_section(self, report_data: Dict):
        """添加公司基本信息主章节 (2) 及其所有子章节"""
        self._add_heading_with_font('2. 公司基本信息', level=1)
        self._add_basic_info_section(report_data)
        self._add_shareholder_section(report_data)
        self._add_personnel_section(report_data)
        self._add_financial_section(report_data)
        self._add_litigation_section_with_subsections(report_data)
        self._add_admin_section_with_subsections(report_data)
        self._add_media_section(report_data)

    def _add_basic_info_section(self, report_data: Dict):
        """添加工商信息章节 (2.1)"""
        self._add_heading_with_font('2.1. 工商信息', level=2)
        
        # 获取各数据源
        basic_info = report_data.get('basic_info', {})
        if 'error' in basic_info:
            self.doc.add_paragraph(f"获取工商信息失败：{basic_info['error']}")
            return
        
        # 获取工商年报数据（最新一年）
        annual_reports = report_data.get('annual_reports', {}).get('items', [])
        latest_report = None
        if annual_reports:
            # 按年份降序排序，获取最新一年
            sorted_reports = sorted([r for r in annual_reports if r.get('report_year')], 
                                   key=lambda x: x.get('report_year', ''), reverse=True)
            if sorted_reports:
                latest_report = sorted_reports[0]
        
        # 获取社保信息数据（最新一年）
        social_security_items = report_data.get('social_security', {}).get('items', [])
        latest_social = None
        if social_security_items:
            sorted_social = sorted([s for s in social_security_items if s.get('report_year')],
                                  key=lambda x: x.get('report_year', ''), reverse=True)
            if sorted_social:
                latest_social = sorted_social[0]
        
        # 构建营业期限
        term_start = basic_info.get('termStart', 'N/A')
        term_end = basic_info.get('termEnd', 'N/A')
        if term_end == '-' or not term_end:
            term_end = '长期'
        business_term = f"{term_start} 至 {term_end}"
        
        # 获取官网网址
        website_url = 'N/A'
        if latest_report and latest_report.get('websites'):
            websites = latest_report.get('websites', [])
            if websites and len(websites) > 0:
                website_url = websites[0].get('web_url', 'N/A')
        
        # 获取参保人数
        insurance_num = 'N/A'
        if latest_social:
            social_sec = latest_social.get('social_security', {})
            insurance_num = social_sec.get('basic_endownment_num', 'N/A')
            if insurance_num == 'N/A':
                insurance_num = social_sec.get('insurance_num', 'N/A')
        
        # 获取国标行业信息
        industry_code = basic_info.get('domain', 'N/A')
        sector_info = self._get_sector_info(industry_code)
        national_standard_industry = sector_info['板块名称'] if sector_info else 'N/A'
        
        # === 第一个表格：公司注册信息 ===
        company_info = [
            ("公司注册信息", ""),
            ("名称", basic_info.get('name', 'N/A')),
            ("曾用名", ', '.join(basic_info.get('historyNames', [])) or '无'),
            ("注册地址", basic_info.get('address', 'N/A')),
            ("成立日期", basic_info.get('startDate', 'N/A')),
            ("统一社会信用代码", basic_info.get('creditNo', 'N/A')),
            ("组织机构代码", basic_info.get('orgNo', 'N/A')),
            ("工商注册号", basic_info.get('regNo', 'N/A')),
            ("法定代表人", basic_info.get('operName', 'N/A')),
            ("登记状态", basic_info.get('status', 'N/A')),
            ("注册资本", basic_info.get('registCapi', 'N/A')),
            ("实缴资本", basic_info.get('actualCapi', 'N/A')),
            ("登记机关", basic_info.get('belongOrg', 'N/A')),
            ("核准日期", basic_info.get('checkDate', 'N/A')),
            ("企业类型", basic_info.get('econKind', 'N/A')),
            ("营业期限", business_term),
            ("行业代码", basic_info.get('domain', 'N/A')),
            ("国标行业", national_standard_industry),
            ("经营范围", basic_info.get('scope', 'N/A'))
        ]
        
        # 创建公司注册信息表格
        table1 = self.doc.add_table(rows=len(company_info), cols=2)
        table1.style = 'Table Grid'
        
        from docx.shared import Cm
        # 使用严格的列宽设置方法（WPS兼容）
        col_widths_1 = [Cm(3.9), Cm(11.4)]
        self._set_column_widths_strict(table1, col_widths_1)
        
        for i, (label, value) in enumerate(company_info):
            if i == 0:  # 第一行标题，合并两列
                cell = table1.cell(i, 0)
                cell.merge(table1.cell(i, 1))
                cell.text = label
            else:
                table1.cell(i, 0).text = label
                table1.cell(i, 1).text = str(value)
        
        # 添加空行分隔两个表格
        self.doc.add_paragraph()
        
        # === 第二个表格：其他公司信息 ===
        other_info = [
            ("其他公司信息", ""),
            ("员工人数", latest_report.get('collegues_num', 'N/A') if latest_report else 'N/A'),
            ("参保人数", insurance_num),
            ("企业联系电话", latest_report.get('telephone', 'N/A') if latest_report else 'N/A'),
            ("企业联系邮箱", latest_report.get('email', 'N/A') if latest_report else 'N/A'),
            ("官网网址", website_url)
        ]
        
        # 创建其他公司信息表格
        table2 = self.doc.add_table(rows=len(other_info), cols=2)
        table2.style = 'Table Grid'
        
        # 使用严格的列宽设置方法（WPS兼容）
        col_widths_2 = [Cm(3.9), Cm(11.4)]
        self._set_column_widths_strict(table2, col_widths_2)
        
        for i, (label, value) in enumerate(other_info):
            if i == 0:  # 第一行标题，合并两列
                cell = table2.cell(i, 0)
                cell.merge(table2.cell(i, 1))
                cell.text = label
            else:
                table2.cell(i, 0).text = label
                table2.cell(i, 1).text = str(value)
        
        # 添加数据来源脚注
        footnote_parts = []
        if latest_report:
            footnote_parts.append(f"注：员工人数、企业联系电话、企业联系邮箱、官网网址等信息来自{latest_report.get('report_year', '')}年度工商年报")
        if latest_social:
            footnote_parts.append(f"参保人数来自{latest_social.get('report_year', '')}年度社保信息")
        
        if footnote_parts:
            self.doc.add_paragraph()  # 空行
            footnote = self.doc.add_paragraph("；".join(footnote_parts) + "。")
            footnote.runs[0].font.size = Pt(10)  # 脚注用小字号

    def _add_shareholder_section(self, report_data: Dict):
        """添加股东信息章节 (2.2)"""
        self._add_heading_with_font('2.2. 股东信息', level=2)
        
        # --- 获取股东数据和年报数据 ---
        shareholders_data = report_data.get('shareholders', {}).get('items', [])
        # 注意：_call_qixin_api 已经返回了 data 字段，所以直接访问 items
        annual_reports = report_data.get('annual_reports', {}).get('items', [])
        
        # --- 1. 当前股东（前10名）---
        # 过滤：isHistory == 0 且持股比例 > 0
        current_shareholders = []
        for s in shareholders_data:
            if s.get('isHistory') != 0:
                continue
            
            stock_percent = s.get('stockPercent', '0')
            # 处理持股比例：可能是字符串（如"0.1286586289955921"）或数字
            try:
                if isinstance(stock_percent, str):
                    percent_value = float(stock_percent.replace('%', '').strip())
                else:
                    percent_value = float(stock_percent)
                
                if percent_value > 0:
                    current_shareholders.append((s, percent_value))
            except (ValueError, AttributeError):
                continue
        
        # 按持股比例降序排列，取前10名
        current_shareholders.sort(key=lambda x: x[1], reverse=True)
        top_10_shareholders = [s[0] for s in current_shareholders[:10]]
        
        if not top_10_shareholders:
            self.doc.add_paragraph("未获取到当前股东信息。")
        else:
            self.doc.add_paragraph("现持股股东信息（前10名，来自工商年报披露信息）:")
            table = self.doc.add_table(rows=1, cols=4)
            table.style = 'Table Grid'
            headers = ['序号', '股东名称', '持股比例', '股东类型']
            for i, header in enumerate(headers):
                table.cell(0, i).text = header
            
            # 填充表格
            for i, shareholder in enumerate(top_10_shareholders, 1):
                row_cells = table.add_row().cells
                row_cells[0].text = str(i)
                row_cells[1].text = shareholder.get('name', 'N/A')
                
                # 格式化持股比例（保留原始值或转换为百分比格式）
                stock_percent = shareholder.get('stockPercent', 'N/A')
                if stock_percent != 'N/A':
                    try:
                        if isinstance(stock_percent, str) and '%' not in stock_percent:
                            # 如果是小数形式（如0.1286），转换为百分比
                            percent_val = float(stock_percent)
                            if percent_val < 1:  # 小于1说明是小数形式
                                stock_percent = f"{percent_val * 100:.2f}%"
                            else:  # 大于1说明已经是百分比数值
                                stock_percent = f"{percent_val:.2f}%"
                        elif isinstance(stock_percent, (int, float)):
                            stock_percent = f"{stock_percent:.2f}%"
                    except:
                        pass
                row_cells[2].text = str(stock_percent)
                row_cells[3].text = shareholder.get('stockType', 'N/A')
        
        # --- 2. 历史股东（最近3年年报，股权变更大于1%） ---
        # 根据修改意见V1：使用年报的stock_changes字段，筛选变更幅度>1%的记录
        # 获取最近3年的年报
        recent_reports = []
        if annual_reports:
            sorted_reports = sorted(
                [r for r in annual_reports if r.get('report_year')],
                key=lambda x: x['report_year'],
                reverse=True
            )[:3]
            recent_reports = sorted_reports
        
        if recent_reports:
            # 从年报的stock_changes中提取股权变更记录
            stock_changes_list = []
            for report in recent_reports:
                report_year = report.get('report_year', '')
                stock_changes = report.get('stock_changes', [])
                
                for change in stock_changes:
                    name = change.get('name', '')
                    before_percent = change.get('before_percent', '0%')
                    after_percent = change.get('after_percent', '0%')
                    change_date = change.get('change_date', '-')
                    
                    # 解析百分比，计算变更幅度
                    try:
                        before_val = float(before_percent.replace('%', '').strip())
                        after_val = float(after_percent.replace('%', '').strip())
                        change_magnitude = abs(before_val - after_val)
                        
                        # 筛选条件：
                        # 1. 变更幅度大于1%
                        # 2. 变更后股权为0%（已退出的股东）
                        if change_magnitude > 1.0 and after_val == 0:
                            stock_changes_list.append({
                                'name': name,
                                'before_percent': before_percent,
                                'after_percent': after_percent,
                                'change_date': change_date,
                                'change_magnitude': change_magnitude,
                                'report_year': report_year
                            })
                    except (ValueError, AttributeError):
                        continue
            
            # 按变更幅度降序排列
            stock_changes_list.sort(key=lambda x: x['change_magnitude'], reverse=True)
            
            if stock_changes_list:
                # 获取年份范围
                years = [r.get('report_year') for r in recent_reports if r.get('report_year')]
                if years:
                    year_range = f"{min(years)}-{max(years)}"
                else:
                    year_range = "近3年"
                
                self.doc.add_paragraph(f"\n历史股东（源自{year_range}年报，股权变更大于1%进行呈现）:")
                
                # 创建表格：序号、股东名称、变更前股权比例、变更后股权比例、股权变更日期、股东类型
                table = self.doc.add_table(rows=1, cols=6)
                table.style = 'Table Grid'
                headers = ['序号', '股东名称', '变更前股权比例', '变更后股权比例', '股权变更日期', '股东类型']
                for i, header in enumerate(headers):
                    table.cell(0, i).text = header
                
                # 填充历史股东表格
                for i, change_record in enumerate(stock_changes_list, 1):
                    row_cells = table.add_row().cells
                    row_cells[0].text = str(i)
                    row_cells[1].text = change_record.get('name', 'N/A')
                    row_cells[2].text = change_record.get('before_percent', '-')
                    row_cells[3].text = change_record.get('after_percent', '-')
                    row_cells[4].text = change_record.get('change_date', '-')
                    row_cells[5].text = '历史股东'
            else:
                # 没有符合条件的历史股东时显示提示信息
                years = [r.get('report_year') for r in recent_reports if r.get('report_year')]
                if years:
                    year_range = f"{min(years)}-{max(years)}"
                else:
                    year_range = "近3年"
                self.doc.add_paragraph(f"\n{year_range}未发现股权变更大于1%的历史股东。")

        # --- 实际控制人信息表格 ---
        equity_data = report_data.get('equity_structure', {})
        controller = equity_data.get('actual_controller')
        if not controller:
            self.doc.add_paragraph("\n未获取到实际控制人信息。")
        else:
            self.doc.add_paragraph("\n实际控制人信息:")
            table = self.doc.add_table(rows=1, cols=2)
            table.style = 'Table Grid'
            headers = ['姓名', '持股比例']
            for i, header in enumerate(headers):
                table.cell(0, i).text = header
            row_cells = table.add_row().cells
            row_cells[0].text = controller.get('name', 'N/A')
            row_cells[1].text = controller.get('percent', 'N/A')

        # --- 股权穿透信息表格 ---
        equity_structure = equity_data.get('equity_structure', {})
        if not equity_structure:
            self.doc.add_paragraph("\n未获取到股权穿透信息。")
        else:
            self.doc.add_paragraph("\n股权穿透信息（三层）:")
            table = self.doc.add_table(rows=1, cols=5)
            table.style = 'Table Grid'
            headers = ['序号', '股东名称', '股权比例', '股东类型', '层级']
            for i, header in enumerate(headers):
                table.cell(0, i).text = header
            
            # 递归函数来扁平化股权结构
            # 注意：根节点（level=0）是目标公司本身，不需要显示
            # 只显示股东信息（从children开始，level=1,2,3）
            def flatten_equity(node, flat_list=None):
                if flat_list is None:
                    flat_list = []
                
                # 获取当前节点的层级（使用API返回的level字段）
                current_level = int(node.get('level', 0))
                
                # 只处理level 1-3的节点（股东），跳过level 0（目标公司）
                if current_level >= 1 and current_level <= 3:
                    flat_list.append({
                        'name': node.get('name', 'N/A'),
                        'percent': node.get('percent', 'N/A'),
                        'sh_type': node.get('sh_type', 'N/A'),
                        'level': current_level
                    })
                
                # 递归处理子节点（只处理到level 3）
                if current_level < 3:
                    children = node.get('children', [])
                    for child in children:
                        flatten_equity(child, flat_list)
                
                return flat_list

            # equity_structure 是根节点，从它的children开始遍历
            flat_equity_list = []
            children = equity_structure.get('children', [])
            for child in children:
                flatten_equity(child, flat_equity_list)
            
            for i, item in enumerate(flat_equity_list, 1):
                row_cells = table.add_row().cells
                row_cells[0].text = str(i)
                row_cells[1].text = item['name']
                row_cells[2].text = item['percent']
                row_cells[3].text = item['sh_type']
                row_cells[4].text = str(item['level'])

    def _add_personnel_section(self, report_data: Dict):
        """添加主要人员及高管信息章节 (2.3)"""
        self._add_heading_with_font('2.3. 主要人员及高管信息', level=2)
        
        key_personnel = report_data.get('key_personnel', {}).get('items', [])
        if not key_personnel:
            self.doc.add_paragraph("未获取到主要人员信息。")
            return

        table = self.doc.add_table(rows=1, cols=3)
        table.style = 'Table Grid'
        headers = ['姓名', '职位', '是否历史信息']
        for i, header in enumerate(headers):
            table.cell(0, i).text = header
        
        for person in key_personnel:
            row_cells = table.add_row().cells
            row_cells[0].text = person.get('name', 'N/A')
            row_cells[1].text = person.get('title', 'N/A')
            is_history = '是' if person.get('is_history') == '1' else '否'
            row_cells[2].text = is_history

    def _add_financial_section(self, report_data: Dict):
        """添加财务数据信息章节 (2.4)"""
        self._add_heading_with_font('2.4. 财务数据信息', level=2)
        
        annual_reports = report_data.get('annual_reports', {}).get('items', [])
        if not annual_reports:
            self.doc.add_paragraph("未获取到有效的工商年报数据。")
            return
            
        self.doc.add_paragraph("根据近三年工商年报获取财务数据信息如下：")
        
        # 筛选近三年的年报
        recent_reports = sorted(
            [r for r in annual_reports if r.get('report_year')],
            key=lambda x: x['report_year'],
            reverse=True
        )[:3]
        
        if not recent_reports:
            self.doc.add_paragraph("未找到包含年份的年报数据。")
            return

        # 创建财务数据表格
        table = self.doc.add_table(rows=8, cols=len(recent_reports) + 1)
        table.style = 'Table Grid'
        
        # 填充表头
        headers = ['财务数据信息'] + [f"{r.get('report_year', 'N/A')}年年报" for r in recent_reports]
        for i, header in enumerate(headers):
            table.cell(0, i).text = header
        
        # 财务指标映射
        financial_mapping = [
            ('营业总收入', 'sale_income'),
            ('主营业务收入', 'serv_fare_income'),
            ('利润总额', 'profit_total'),
            ('净利润', 'net_amount'),
            ('资产总额', 'total_equity'),
            ('负债总额', 'debit_amount'),
            ('纳税总额', 'tax_total')
        ]
        
        # 填充数据
        for row_idx, (label, key) in enumerate(financial_mapping, 1):
            table.cell(row_idx, 0).text = label
            for col_idx, report in enumerate(recent_reports, 1):
                value = report.get(key, 'N/A')
                table.cell(row_idx, col_idx).text = str(value)

    def _add_litigation_section_with_subsections(self, report_data: Dict):
        """添加诉讼信息章节 (2.5) 及所有子章节"""
        self._add_heading_with_font('2.5. 诉讼信息', level=2)

        # --- 2.5.1 裁判文书数据统计表 ---
        self._add_heading_with_font('2.5.1. 裁判文书数据统计表', level=3)
        
        # 从裁判文书列表数据中获取 (用于图表统计，更经济高效)
        lawsuit_list_data = report_data.get('lawsuit_list', {})
        lawsuit_list = lawsuit_list_data.get('data', [])
        
        # 从裁判文书详情数据中获取 (用于表格显示)
        lawsuit_data = report_data.get('lawsuit_data', {})
        lawsuit_details = lawsuit_data.get('lawsuit_details', [])
        
        if not lawsuit_list:
            self.doc.add_paragraph("未获取到裁判文书列表信息。")
        else:
            # 第一部分：生成统计图表 (使用裁判文书列表数据，更经济高效)
            self.doc.add_paragraph("以下是基于裁判文书数据的统计分析：")
            
            try:
                chart_files = self._generate_lawsuit_charts(lawsuit_list)
                
                # 插入图表到文档
                for chart_file in chart_files:
                    if os.path.exists(chart_file):
                        # 添加图片
                        paragraph = self.doc.add_paragraph()
                        run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
                        run.add_picture(chart_file, width=Inches(6))
                        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                        
                        # 清理临时文件
                        try:
                            os.remove(chart_file)
                        except:
                            pass
                        
                self.doc.add_paragraph()  # 添加空行分隔
                
            except Exception as e:
                print(f"生成统计图表时出错: {e}")
                self.doc.add_paragraph("统计图表生成失败，将显示详细数据表格。")
            
            # 第二部分：阅读总结
            if lawsuit_list:
                print("📊 正在生成裁判文书阅读总结...")
                # 导入报告生成器模块
                import report_generator
                
                summary_text = self._generate_lawsuit_summary(lawsuit_list, report_generator)
                if summary_text:
                    self.doc.add_paragraph("阅读总结：")
                    summary_para = self.doc.add_paragraph(summary_text)
                    summary_para.paragraph_format.first_line_indent = Inches(0.5)
                    self.doc.add_paragraph()  # 添加空行分隔
        
        # --- 2.5.2 详细裁判文书信息 ---
        self._add_heading_with_font('2.5.2. 详细裁判文书信息', level=3)
        
        if not lawsuit_details:
            self.doc.add_paragraph("未获取到裁判文书详情信息。")
        else:
            # 定义高风险案由
            corruption_causes = {
                '贪污罪', '挪用公款罪', '受贿罪', '单位受贿罪', '行贿罪', '对单位行贿罪', 
                '介绍贿赂罪', '单位行贿罪', '巨额财产来源不明罪', '隐瞒境外存款罪', 
                '私分国有资产罪', '私分罚没财物罪', '利用影响力受贿罪', '对有影响力的人行贿罪', 
                '非国家工作人员受贿罪', '对非国家工作人员行贿罪', '对外国公职人员、国际公共组织官员行贿罪', 
                '串通投标罪', '公司、企业人员受贿罪', '商业贿赂不正当竞争纠纷', '串通投标不正当竞争纠纷'
            }
            fraud_keywords = ['诈骗罪', '合同诈骗罪', '集资诈骗罪', '贷款诈骗罪', '票据诈骗罪', 
                             '金融凭证诈骗罪', '信用证诈骗罪', '信用卡诈骗罪', '有价证券诈骗罪', 
                             '保险诈骗罪', '骗取出口退税罪', '欺诈责任纠纷', '欺诈纠纷']
            money_laundering_causes = {'洗钱罪'}

            def is_high_risk_case(case_cause, case_type=''):
                """判断是否为高风险案由，刑事和民事的高风险案由不同"""
                if not case_cause: return False
                
                # 刑事案件的高风险案由
                if '刑事' in case_type:
                    if case_cause in corruption_causes or case_cause in money_laundering_causes:
                        return True
                    return any(keyword in case_cause for keyword in fraud_keywords)
                
                # 民事案件的高风险案由
                elif '民事' in case_type:
                    civil_high_risk_causes = {
                        '商业贿赂不正当竞争纠纷', '串通投标不正当竞争纠纷'
                    }
                    civil_fraud_keywords = ['欺诈责任纠纷', '欺诈纠纷']
                    
                    if case_cause in civil_high_risk_causes:
                        return True
                    return any(keyword in case_cause for keyword in civil_fraud_keywords)
                
                # 默认使用刑事标准
                if case_cause in corruption_causes or case_cause in money_laundering_causes:
                    return True
                return any(keyword in case_cause for keyword in fraud_keywords)

            def filter_and_sort_cases_by_priority(cases, case_type=''):
                """根据模板要求的梯队规则筛选和排序案件"""
                # 第一梯队：被告身份 + 判决书（优先级最高）
                tier1_cases = []
                # 第二梯队：被告身份 + 裁定书/决定书
                tier2_cases = []
                
                defendant_roles = ['被告', '被申请人', '被上诉人', '被执行人']
                
                for case_detail in cases:
                    detail = case_detail.get('detail', {})
                    list_item = case_detail.get('list_item', {})
                    case_no = detail.get('case_no', '') or list_item.get('case_no', '')
                    
                    # 获取当事人身份（优先使用list_item中的role，因为它与阅读总结一致）
                    target_role = list_item.get('role', '')
                    
                    # 如果list_item中没有role，再从relation中查找
                    if not target_role:
                        relation = detail.get('relation', [])
                        for rel in relation:
                            if rel.get('name'):  # 如果有企业名称，可以进一步匹配
                                target_role = rel.get('role', '')
                                break
                    
                    title = detail.get('title', '')
                    
                    print(f"  梯队筛选 - 案号：{case_no}，角色：'{target_role}', 标题：{title[:50]}...")
                    
                    # 检查是否为被告身份
                    is_defendant = any(defendant_role in target_role for defendant_role in defendant_roles)
                    
                    if is_defendant:
                        # 判断文书类型
                        if '判决书' in title:
                            tier1_cases.append(case_detail)
                            print(f"    ✅ 归入第一梯队（被告+判决书）")
                        elif '裁定书' in title or '决定书' in title:
                            tier2_cases.append(case_detail)
                            print(f"    ✅ 归入第二梯队（被告+裁定书/决定书）")
                        else:
                            # 默认归入第一梯队（如果无法判断文书类型）
                            tier1_cases.append(case_detail)
                            print(f"    ✅ 归入第一梯队（被告+未知文书类型）")
                    else:
                        print(f"    ❌ 不是被告身份，跳过")
                
                def get_sort_key(case_detail):
                    detail = case_detail.get('detail', {})
                    case_cause = detail.get('case_cause', '')
                    is_high_risk = is_high_risk_case(case_cause, case_type)
                    judge_date = detail.get('date', '1900-01-01')  # API返回的是date字段
                    try:
                        date_obj = datetime.strptime(judge_date, '%Y-%m-%d')
                    except:
                        date_obj = datetime(1900, 1, 1)
                    # 高风险案由优先，然后按日期倒序（最新在前）
                    return (0 if is_high_risk else 1, -date_obj.timestamp())
                
                # 分别排序两个梯队
                tier1_sorted = sorted(tier1_cases, key=get_sort_key)
                tier2_sorted = sorted(tier2_cases, key=get_sort_key)
                
                print(f"📊 梯队筛选结果：第一梯队 {len(tier1_sorted)} 个，第二梯队 {len(tier2_sorted)} 个")
                
                # 第一梯队在前，第二梯队在后
                return tier1_sorted + tier2_sorted

            # 根据实际API返回的type字段分类
            criminal_cases = []
            civil_cases = []
            other_cases = []  # 用于收集未分类的案件
            
            for i, item in enumerate(lawsuit_details):
                detail = item.get('detail', {})
                list_item = item.get('list_item', {})
                case_type = detail.get('type', '') or list_item.get('type', '')
                case_no = detail.get('case_no', '') or list_item.get('case_no', '')
                
                print(f"案件 {i+1} 类型分析：type='{case_type}', 案号={case_no}")
                
                # 判断案件类型（API返回的是"民事案件"、"刑事案件"等）
                if '刑事' in case_type:
                    criminal_cases.append(item)
                    print(f"  -> 归类为：刑事案件")
                elif '民事' in case_type:
                    civil_cases.append(item)
                    print(f"  -> 归类为：民事案件")
                else:
                    other_cases.append(item)
                    print(f"  -> 归类为：其他案件（未分类）")

            def create_case_table(title, cases):
                self.doc.add_paragraph(f"\n{title}:")
                table = self.doc.add_table(rows=1, cols=8)
                table.style = 'Table Grid'

                headers = ['序号', '标题', '案由', '案号', '当事人', '判决金额（元）', '判决结果', '裁决日期']
                for i, h in enumerate(headers): table.cell(0, i).text = h
                
                # 设置列宽（根据修改意见V1）- 使用严格的列宽设置方法（WPS兼容）
                from docx.shared import Cm
                col_widths = [
                    Cm(0.68),  # 1.序号 0.68cm
                    Cm(2.6),   # 2.标题 2.6cm
                    Cm(1.3),   # 3.案由 1.3cm
                    Cm(1.3),   # 4.案号 1.3cm
                    Cm(2.85),  # 5.当事人 2.85cm
                    Cm(1.3),   # 6.判决金额 1.3cm
                    Cm(3.7),   # 7.判决结果 3.7cm
                    Cm(1.3)    # 8.裁决日期 1.3cm
                ]
                self._set_column_widths_strict(table, col_widths)
                
                print(f"正在生成 {title} 表格，共 {len(cases)} 条数据...")
                
                # 从标题判断案件类型
                table_case_type = '刑事' if '刑事' in title else '民事' if '民事' in title else ''
                
                for idx, case_item in enumerate(cases, 1):
                    detail = case_item.get('detail', {})
                    new_row = table.add_row()
                    row = new_row.cells
                    
                    case_cause = detail.get('case_cause', 'N/A')
                    
                    row[0].text = str(idx)
                    row[1].text = detail.get('title', 'N/A')
                    row[2].text = f"【高风险】{case_cause}" if is_high_risk_case(case_cause, table_case_type) else case_cause
                    row[3].text = detail.get('case_no', 'N/A')
                    
                    # 处理当事人信息（API返回的是relation数组）
                    relation = detail.get('relation', [])
                    parties = []
                    for p in relation:
                        role = p.get('role', '')
                        name = p.get('name', '')
                        if role and name:
                            parties.append(f"{role}：{name}")
                    row[4].text = '\n'.join(parties) if parties else 'N/A'
                    
                    # 判决金额（API返回的是sub_amount）
                    sub_amount = detail.get('sub_amount', 0)
                    if sub_amount and sub_amount != 0:
                        row[5].text = str(sub_amount)
                    else:
                        row[5].text = 'N/A'
                    
                    # 判决结果 - 根据文书类型使用不同的处理方式
                    # 使用judgeresult字段（纯文本判决结果），而非content字段（完整HTML内容）
                    result = detail.get('judgeresult', 'N/A')
                    title = detail.get('title', '')
                    case_type = detail.get('type', '') or list_item.get('type', '')
                    
                    if result and result != 'N/A' and str(result).strip():
                        # 判断文书类型（裁定书/决定书 vs 判决书）
                        if '裁定书' in title or '决定书' in title:
                            # 裁定书和决定书直接使用API全文，不需要AI处理
                            # 但需要清理HTML标签和多余空白
                            print(f"第 {idx} 个案件是裁定书/决定书，直接输出全文（案号：{detail.get('case_no', 'N/A')}）")
                            from ai_summarizer import judgment_summarizer
                            cleaned_result = judgment_summarizer._clean_judgment_text(str(result))
                            row[6].text = cleaned_result
                        elif '判决书' in title:
                            # 判决书需要进一步区分：民事/刑事、一审/二审
                            is_criminal = '刑事' in case_type
                            is_civil = '民事' in case_type
                            is_second_instance = '二审' in title or '终审' in title or '上诉' in title
                            is_first_instance = '一审' in title or (not is_second_instance)
                            
                            if is_criminal and is_first_instance:
                                # 一审刑事判决书
                                print(f"正在提炼第 {idx} 个案件的判决结果【一审刑事判决书】（案号：{detail.get('case_no', 'N/A')}）...")
                                summarized_result = summarize_first_instance_criminal_judgment_result(str(result))
                                row[6].text = summarized_result
                            elif is_criminal and is_second_instance:
                                # 二审刑事判决书
                                print(f"正在提炼第 {idx} 个案件的判决结果【二审刑事判决书】（案号：{detail.get('case_no', 'N/A')}）...")
                                summarized_result = summarize_second_instance_criminal_judgment_result(str(result))
                                row[6].text = summarized_result
                            elif is_civil and is_first_instance:
                                # 一审民事判决书
                                print(f"正在提炼第 {idx} 个案件的判决结果【一审民事判决书】（案号：{detail.get('case_no', 'N/A')}）...")
                                summarized_result = summarize_first_instance_judgment_result(str(result))
                                row[6].text = summarized_result
                            elif is_civil and is_second_instance:
                                # 二审民事判决书
                                print(f"正在提炼第 {idx} 个案件的判决结果【二审民事判决书】（案号：{detail.get('case_no', 'N/A')}）...")
                                summarized_result = summarize_second_instance_judgment_result(str(result))
                                row[6].text = summarized_result
                            else:
                                # 无法明确判断类型，使用通用提炼
                                print(f"正在提炼第 {idx} 个案件的判决结果【通用】（案号：{detail.get('case_no', 'N/A')}，类型：{case_type}）...")
                                summarized_result = summarize_judgment_result(str(result), 500)
                                row[6].text = summarized_result
                        else:
                            # 非判决书、裁定书、决定书的其他文书，使用通用提炼
                            print(f"正在提炼第 {idx} 个案件的判决结果【其他文书】（案号：{detail.get('case_no', 'N/A')}）...")
                            summarized_result = summarize_judgment_result(str(result), 500)
                            row[6].text = summarized_result
                    else:
                        print(f"第 {idx} 个案件无判决结果内容，跳过AI提炼（案号：{detail.get('case_no', 'N/A')}）")
                        row[6].text = 'N/A'
                    
                    # 裁决日期（API返回的是date字段）
                    row[7].text = detail.get('date', 'N/A')
            
            # 调试信息：显示案件分类统计
            print(f"案件分类统计：刑事案件 {len(criminal_cases)} 个，民事案件 {len(civil_cases)} 个，其他案件 {len(other_cases)} 个")
            
            if other_cases:
                print("未分类的案件类型：")
                for i, item in enumerate(other_cases):
                    detail = item.get('detail', {})
                    list_item = item.get('list_item', {})
                    case_type = detail.get('type', '') or list_item.get('type', '')
                    case_no = detail.get('case_no', '') or list_item.get('case_no', '')
                    print(f"  案件 {i+1}: type='{case_type}', 案号={case_no}")
            
            if criminal_cases:
                create_case_table("刑事案件裁判文书根据案由分类呈现", filter_and_sort_cases_by_priority(criminal_cases, '刑事'))
            if civil_cases:
                create_case_table("民事案件裁判文书根据案由分类呈现", filter_and_sort_cases_by_priority(civil_cases, '民事'))
            # 不展示其他类型案件
            
            if not criminal_cases and not civil_cases and not other_cases:
                self.doc.add_paragraph("未发现相关的裁判文书。")

        # --- 2.5.3 被执行信息 ---
        self._add_heading_with_font('2.5.3. 被执行信息', level=3)
        executed_person_data = report_data.get('executed_person', {}).get('items', [])
        # 筛选status=0（执行中）的记录
        active_executed = [item for item in executed_person_data if item.get('status') == '0']
        
        if not active_executed:
            self.doc.add_paragraph("未发现当前有效的被执行信息。")
        else:
            # 按立案日期排序（最新在前）
            active_executed.sort(key=lambda x: x.get('case_date', '1900-01-01'), reverse=True)
            
            table = self.doc.add_table(rows=1, cols=7)
            table.style = 'Table Grid'
            from docx.shared import Cm
            table.autofit = False
            
            headers = ['序号', '案号', '被执行人', '执行金额（人民币元）', '执行法院', '立案日期', '案件状态']
            for i, h in enumerate(headers):
                table.cell(0, i).text = h
            
            # 获取公司名称
            company_name = report_data.get('input_params', {}).get('company_name', 'N/A')
            
            for idx, item in enumerate(active_executed, 1):
                row = table.add_row().cells
                row[0].text = str(idx)
                row[1].text = item.get('case_number', 'N/A')
                row[2].text = company_name  # 填入尽调主体名称
                
                # 执行金额
                amount = item.get('amount', 0)
                if amount and amount != 0:
                    row[3].text = str(amount)
                else:
                    row[3].text = 'N/A'
                
                row[4].text = item.get('court', 'N/A')
                row[5].text = item.get('case_date', 'N/A')
                
                # 案件状态：由于已筛选status=0，这里直接显示"执行中"
                row[6].text = '执行中'

        # --- 2.5.4 立案信息（排除已结案案件） ---
        self._add_heading_with_font('2.5.4. 立案信息（排除已结案案件）', level=3)
        # 从立案信息API获取数据
        case_info = report_data.get('case_info', {}).get('items', [])
        # 排除已结案的案件（状态为"已结案"、"结案"或只有一个"结"字）
        active_cases = [c for c in case_info if c.get('case_status') not in ['已结案', '结案', '结']]
        if not active_cases:
            self.doc.add_paragraph("未发现当前有效的立案信息。")
        else:
            active_cases.sort(key=lambda x: x.get('start_date', '1900-01-01'), reverse=True)
            table = self.doc.add_table(rows=1, cols=7)
            table.style = 'Table Grid'
            
            # 设置列宽（根据修改意见V1）- 使用严格的列宽设置方法（WPS兼容）
            from docx.shared import Cm
            col_widths = [
                Cm(1.3),   # 1.序号 1.3cm
                Cm(2.3),   # 2.案号 2.3cm
                Cm(4.7),   # 3.当事人 4.7cm
                Cm(1.9),   # 4.案由 1.9cm
                Cm(2.3),   # 5.立案时间 2.3cm
                Cm(1.37),  # 6.开庭时间 1.37cm
                Cm(1.24)   # 7.案件状态 1.24cm
            ]
            
            headers = ['序号', '案号', '当事人', '案由', '立案时间', '开庭时间', '案件状态']
            for i, h in enumerate(headers): 
                table.cell(0, i).text = h
            
            self._set_column_widths_strict(table, col_widths)
            
            for idx, case in enumerate(active_cases, 1):
                row = table.add_row().cells
                
                row[0].text = str(idx)
                row[1].text = case.get('case_no', 'N/A')
                
                # 处理立案信息的 related_items 结构
                parties = []
                related_items = case.get('related_items', [])
                for role_group in related_items:
                    role = role_group.get('role', '')
                    # 将同一角色下的多个当事人姓名用逗号连接
                    names = ', '.join([item.get('name', '') for item in role_group.get('items', []) if item.get('name')])
                    if role and names:
                        parties.append(f"{role}：{names}")
                # 不同角色之间用换行符分隔
                row[2].text = '\n'.join(parties) if parties else 'N/A'
                
                row[3].text = case.get('case_cause', 'N/A')
                row[4].text = case.get('start_date', 'N/A') 
                row[5].text = case.get('hearing_date', 'N/A')
                
                # 处理案件状态显示：如果状态只有一个"归"字或"档"字，都显示为"归档"
                case_status = case.get('case_status', 'N/A')
                if case_status in ['归', '档']:
                    case_status = '归档'
                row[6].text = case_status

        # --- 2.5.5 被限制高消费 ---
        self._add_heading_with_font('2.5.5. 被限制高消费', level=3)
        restricted_data = [item for item in report_data.get('restricted_consumption', {}).get('items', []) if item.get('tag') == '0']
        if not restricted_data:
            self.doc.add_paragraph("未发现当前有效的限制高消费记录。")
        else:
            restricted_data.sort(key=lambda x: x.get('releaseDate', '1900-01-01'), reverse=True)
            table = self.doc.add_table(rows=1, cols=8)
            table.style = 'Table Grid'
            headers = ['序号', '案号', '限消人企业', '限制高消费人', '申请人', '执行法院', '案由', '限制令发布日期']
            for i, h in enumerate(headers): table.cell(0, i).text = h
            for idx, item in enumerate(restricted_data, 1):
                row = table.add_row().cells
                row[0].text = str(idx)
                row[1].text = item.get('caseNo', 'N/A')
                row[2].text = item.get('companyName', 'N/A')
                row[3].text = item.get('name', 'N/A')
                applicants = [c.get('name', '') for c in item.get('relatedCompanies', []) if c.get('cleanRole') == '申请人']
                row[4].text = ', '.join(applicants) if applicants else 'N/A'
                row[5].text = item.get('court', 'N/A')
                row[6].text = item.get('caseReason', 'N/A')
                row[7].text = item.get('releaseDate', 'N/A')

    def _add_admin_section_with_subsections(self, report_data: Dict):
        """添加行政监管章节 (2.6) 及所有子章节"""
        self._add_heading_with_font('2.6. 行政监管及黑名单信息', level=2)

        # --- 2.6.1 行政处罚信息 ---
        self._add_heading_with_font('2.6.1. 行政处罚信息', level=3)
        admin_punishment_data = report_data.get('admin_punishment', {}).get('items', [])
        if not admin_punishment_data:
            self.doc.add_paragraph("未发现行政处罚记录。")
        else:
            # 按处罚决定日期排序（最新在前）
            admin_punishment_data.sort(key=lambda x: x.get('date', '1900-01-01'), reverse=True)
            table = self.doc.add_table(rows=1, cols=9)
            table.style = 'Table Grid'
            headers = ['来源', '行政处罚内容', '决定机关名称', '处罚决定日期', '决定书文号', '罚款金额（万元）', '处罚依据', '处罚事由', '详情']
            for i, h in enumerate(headers): table.cell(0, i).text = h
            for item in admin_punishment_data:
                row = table.add_row().cells
                row[0].text = str(item.get('source', 'N/A'))
                row[1].text = str(item.get('content', 'N/A'))
                row[2].text = str(item.get('department', 'N/A'))
                row[3].text = str(item.get('date', 'N/A'))
                row[4].text = str(item.get('number', 'N/A'))
                # 特别处理数值类型的罚款金额
                punish_amnt = item.get('punish_amnt', 'N/A')
                row[5].text = str(punish_amnt) if punish_amnt is not None else 'N/A'
                row[6].text = str(item.get('based_on', 'N/A'))
                row[7].text = str(item.get('reason', 'N/A'))
                description = item.get('description', 'N/A')
                description_str = str(description) if description is not None else 'N/A'
                row[8].text = description_str[:100] + "..." if len(description_str) > 100 else description_str

        # --- 2.6.2 经营异常信息 ---
        self._add_heading_with_font('2.6.2. 经营异常信息', level=3)
        business_abnormal_data = report_data.get('business_abnormal', {}).get('items', [])
        if not business_abnormal_data:
            self.doc.add_paragraph("未发现经营异常记录。")
        else:
            # 按列入时间排序（最新在前）
            business_abnormal_data.sort(key=lambda x: x.get('inDate', '1900-01-01'), reverse=True)
            table = self.doc.add_table(rows=1, cols=7)
            table.style = 'Table Grid'
            headers = ['序号', '做出决定机关', '列入原因', '列入时间', '是否历史', '移出时间', '移出原因']
            for i, h in enumerate(headers): table.cell(0, i).text = h
            for idx, item in enumerate(business_abnormal_data, 1):
                row = table.add_row().cells
                row[0].text = str(idx)
                row[1].text = str(item.get('department', 'N/A'))
                row[2].text = str(item.get('inReason', 'N/A'))
                row[3].text = str(item.get('inDate', 'N/A'))
                is_history = '是' if str(item.get('disabled', '0')) == '1' else '否'
                row[4].text = is_history
                row[5].text = str(item.get('outDate', 'N/A'))
                row[6].text = str(item.get('outReason', 'N/A'))

        # --- 2.6.3 严重违法失信企业信息 ---
        self._add_heading_with_font('2.6.3. 严重违法失信企业信息', level=3)
        # 根据官方API响应示例，数据在 execution 字段中
        serious_illegal_data = report_data.get('serious_illegal', {}).get('execution', [])
        if not serious_illegal_data:
            self.doc.add_paragraph("未发现严重违法失信企业记录。")
        else:
            # 按列入时间排序（最新在前）
            serious_illegal_data.sort(key=lambda x: x.get('in_date', '1900-01-01'), reverse=True)
            table = self.doc.add_table(rows=1, cols=7)
            table.style = 'Table Grid'
            headers = ['序号', '做出决定机关', '列入严重违法失信企业名单（黑名单）原因', '列入时间', '是否历史', '移出时间', '移出原因']
            for i, h in enumerate(headers): table.cell(0, i).text = h
            for idx, item in enumerate(serious_illegal_data, 1):
                row = table.add_row().cells
                row[0].text = str(idx)
                row[1].text = str(item.get('in_department', 'N/A'))
                row[2].text = str(item.get('in_reason', 'N/A'))
                row[3].text = str(item.get('in_date', 'N/A'))
                # is_history 是数字类型：0 非历史，1 历史
                is_history = '是' if item.get('is_history') == 1 else '否'
                row[4].text = is_history
                row[5].text = str(item.get('out_date', 'N/A'))
                row[6].text = str(item.get('out_reason', 'N/A'))

        # --- 2.6.4 抽查检查信息 ---
        self._add_heading_with_font('2.6.4. 抽查检查信息', level=3)
        inspection_data = report_data.get('inspection_info', {}).get('items', [])
        if not inspection_data:
            self.doc.add_paragraph("未发现抽查检查记录。")
        else:
            # 按日期排序（最新在前）
            inspection_data.sort(key=lambda x: x.get('date', '1900-01-01'), reverse=True)
            table = self.doc.add_table(rows=1, cols=7)
            table.style = 'Table Grid'
            headers = ['序号', '抽查机关', '日期', '结果', '结果类型', '类型', '是否历史']
            for i, h in enumerate(headers): table.cell(0, i).text = h
            for idx, item in enumerate(inspection_data, 1):
                row = table.add_row().cells
                row[0].text = str(idx)
                row[1].text = str(item.get('department', 'N/A'))
                row[2].text = str(item.get('date', 'N/A'))
                row[3].text = str(item.get('result', 'N/A'))
                row[4].text = str(item.get('result_type', 'N/A'))
                row[5].text = str(item.get('type', 'N/A'))
                # 根据真实响应数据，使用disabled字段判断是否为历史
                is_history = '是' if str(item.get('disabled', '0')) == '1' else '否'
                row[6].text = is_history

        # --- 2.6.5 黑名单信息 ---
        self._add_heading_with_font('2.6.5. 黑名单信息', level=3)
        # 注意：这里使用的是外部黑名单数据，不是失信被执行人
        external_blacklist_data = report_data.get('blacklist_info', {}).get('items', [])
        if not external_blacklist_data:
            self.doc.add_paragraph("未发现外部黑名单记录。")
        else:
            # 按列入黑名单日期排序（最新在前）
            external_blacklist_data.sort(key=lambda x: x.get('in_lists_date', '1900-01-01'), reverse=True)
            table = self.doc.add_table(rows=1, cols=11)
            table.style = 'Table Grid'
            headers = ['序号', '企业名称', '认定部门等级', '黑名单类型', '黑名单认定依据', '认定部门', '列入黑名单日期', '移出黑名单日期', '处罚结果', '具体描述', '是否历史']
            for i, h in enumerate(headers): table.cell(0, i).text = h
            for idx, item in enumerate(external_blacklist_data, 1):
                row = table.add_row().cells
                row[0].text = str(idx)
                row[1].text = str(item.get('name', 'N/A'))
                row[2].text = str(item.get('department_level', 'N/A'))
                row[3].text = str(item.get('lists_type', 'N/A'))
                row[4].text = str(item.get('black_basis', 'N/A'))
                row[5].text = str(item.get('maintain_department', 'N/A'))
                row[6].text = str(item.get('in_lists_date', 'N/A'))
                row[7].text = str(item.get('out_lists_date', 'N/A'))
                row[8].text = str(item.get('punishment_result', 'N/A'))
                details = item.get('details', 'N/A')
                details_str = str(details) if details is not None else 'N/A'
                row[9].text = details_str[:100] + "..." if len(details_str) > 100 else details_str
                is_history = '是' if str(item.get('is_history', '0')) == '1' else '否'
                row[10].text = is_history

    def _convert_event_tags_to_text(self, tag_codes: List[str]) -> str:
        """将事件分类编码列表转换为中文标签文本"""
        if not tag_codes:
            return 'N/A'
        
        # 将编码列表转换为中文标签列表
        labels = []
        for code in tag_codes:
            label = self.EVENT_TAG_MAPPING.get(str(code), code)  # 如果找不到映射，使用原编码
            labels.append(label)
        
        # 用 + 号连接多个标签
        return '+'.join(labels) if labels else 'N/A'
    
    def _add_media_section(self, report_data: Dict):
        """添加负面报道章节 (2.7)"""
        self._add_heading_with_font('2.7. 负面报道信息', level=2)
        
        news_info = report_data.get('news_info', {})
        if 'error' in news_info:
            self.doc.add_paragraph(f"获取负面报道信息失败：{news_info['error']}")
            return
        
        all_news_data = news_info.get('items', [])
        if not all_news_data:
            self.doc.add_paragraph("未发现相关负面报道信息。")
            return

        # 筛选company_sentiment为"负面"的新闻
        news_data = [item for item in all_news_data if item.get('company_sentiment') == '负面']
        print(f"负面报道筛选：总数{len(all_news_data)}条，company_sentiment为负面的{len(news_data)}条")
        
        if not news_data:
            self.doc.add_paragraph("未发现企业相关的负面报道信息。")
            return

        # AI去重：对内容重复的新闻进行去重
        from ai_summarizer import deduplicate_news_list
        print(f"负面报道去重前数量：{len(news_data)}")
        news_data = deduplicate_news_list(news_data)
        print(f"AI去重后数量：{len(news_data)}")
        
        if not news_data:
            self.doc.add_paragraph("未发现相关负面报道信息（去重后无数据）。")
            return

        # 定义贿赂、欺诈、洗钱的关键词
        high_risk_keywords = [
            '贪污', '受贿', '行贿', '贿赂', '欺诈', '诈骗', '洗钱', 
            '腐败', '贪腐', '挪用', '侵占', '职务犯罪'
        ]
        
        # 判断是否为高风险新闻（贿赂、欺诈、洗钱）
        def is_high_risk_news(news_item):
            title = news_item.get('title', '')
            content = news_item.get('content', '')
            tag = news_item.get('tag', '')
            text = f"{title} {content} {tag}"
            return any(keyword in text for keyword in high_risk_keywords)
        
        # 分类新闻：高风险和其他
        high_risk_news = []
        other_news = []
        for item in news_data:
            if is_high_risk_news(item):
                high_risk_news.append(item)
            else:
                other_news.append(item)
        
        print(f"新闻分类：贿赂/欺诈/洗钱相关{len(high_risk_news)}条，其他负面新闻{len(other_news)}条")
        
        # 按发布日期排序（最新在前）
        high_risk_news.sort(key=lambda x: x.get('time', '1900-01-01'), reverse=True)
        other_news.sort(key=lambda x: x.get('time', '1900-01-01'), reverse=True)
        
        # 按优先级逻辑组合新闻
        if len(high_risk_news) >= 20:
            # 高风险新闻>=20条，全部呈现
            news_data = high_risk_news
            print(f"高风险新闻>=20条，全部呈现{len(news_data)}条")
        elif len(high_risk_news) > 0:
            # 高风险新闻<20条，先呈现高风险，再补充其他至20条
            need_count = 20 - len(high_risk_news)
            news_data = high_risk_news + other_news[:need_count]
            print(f"高风险新闻{len(high_risk_news)}条，补充其他{need_count}条，共{len(news_data)}条")
        else:
            # 没有高风险新闻，呈现其他负面新闻20条
            news_data = other_news[:20]
            print(f"无高风险新闻，呈现其他负面新闻{len(news_data)}条")
        
        table = self.doc.add_table(rows=1, cols=7)
        table.style = 'Table Grid'
        
        headers = ['序号', '类别', '舆情标签', '标题', '内容', '发布日期', '原文链接']
        for i, h in enumerate(headers): 
            table.cell(0, i).text = h
        
        # 设置列宽（根据修改意见V1）- 使用严格的列宽设置方法（WPS兼容）
        from docx.shared import Cm
        col_widths = [
            Cm(1.4),   # 1.序号 1.4cm
            Cm(1.5),   # 2.类别 1.5cm
            Cm(2.2),   # 3.舆情标签 2.2cm
            Cm(1.9),   # 4.标题 1.9cm
            Cm(3.9),   # 5.内容 3.9cm
            Cm(2.2),   # 6.发布日期 2.2cm
            Cm(2.2)    # 7.原文链接 2.2cm
        ]
        
        self._set_column_widths_strict(table, col_widths)
        
        for idx, item in enumerate(news_data, 1):
            new_row = table.add_row()
            row = new_row.cells
            
            row[0].text = str(idx)
            
            # 类别：组合企业新闻标签和事件分类（需要转换编码为中文）
            company_tag_codes = item.get('company_new_tag', [])
            event_tag_codes = item.get('new_tag_list', [])
            
            # 确保是列表类型
            if not isinstance(company_tag_codes, list):
                company_tag_codes = [company_tag_codes] if company_tag_codes else []
            if not isinstance(event_tag_codes, list):
                event_tag_codes = [event_tag_codes] if event_tag_codes else []
            
            # 合并两个标签列表并去重
            all_tags = list(set(company_tag_codes + event_tag_codes))
            
            # 转换编码为中文标签
            category = self._convert_event_tags_to_text(all_tags)
            row[1].text = category
            
            # 舆情标签
            row[2].text = str(item.get('tag', 'N/A'))
            
            # 标题（清理HTML标签）
            title = str(item.get('title', 'N/A'))
            row[3].text = self._clean_html_tags(title)
            
            # 内容（简介，限制长度，清理HTML标签）
            content = item.get('content', 'N/A')
            content_str = str(content) if content is not None else 'N/A'
            content_cleaned = self._clean_html_tags(content_str)
            row[4].text = content_cleaned[:200] + "..." if len(content_cleaned) > 200 else content_cleaned
            
            # 发布日期
            row[5].text = str(item.get('time', 'N/A'))
            
            # 原文链接
            row[6].text = str(item.get('url', 'N/A'))
            
    def _add_ecss_section(self, report_data: Dict):
        """添加ECSS系统扫描章节 (3)"""
        self._add_heading_with_font('3. ECSS系统扫描（人工扫描）', level=1)
        input_params = report_data.get('input_params', {})
        if input_params.get('ecss_hit') == 'yes':
            self.doc.add_paragraph("ECSS系统数据库查询发现存在风险。")
            
            # 获取用户输入的详细信息
            ecss_reason = input_params.get('ecss_reason', '').strip()
            ecss_risk_type = input_params.get('ecss_risk_type', '').strip()
            
            # 如果有命中原因或风险类型，显示详细信息
            if ecss_reason or ecss_risk_type:
                self.doc.add_paragraph()  # 空行
                
                # 创建表格展示ECSS扫描详情
                table = self.doc.add_table(rows=0, cols=2)
                table.style = 'Light Grid Accent 1'
                
                # 添加风险类型行
                if ecss_risk_type:
                    row = table.add_row()
                    row.cells[0].text = "风险类型"
                    row.cells[1].text = ecss_risk_type
                    # 设置字体格式（第一列加粗）
                    for paragraph in row.cells[0].paragraphs:
                        for run in paragraph.runs:
                            run.bold = True
                            run.font.name = 'Times New Roman'
                            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                            run.font.size = Pt(12)
                    # 设置第二列字体
                    for paragraph in row.cells[1].paragraphs:
                        for run in paragraph.runs:
                            run.font.name = 'Times New Roman'
                            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                            run.font.size = Pt(12)
                
                # 添加命中原因行
                if ecss_reason:
                    row = table.add_row()
                    row.cells[0].text = "命中原因"
                    row.cells[1].text = ecss_reason
                    # 设置字体格式（第一列加粗）
                    for paragraph in row.cells[0].paragraphs:
                        for run in paragraph.runs:
                            run.bold = True
                            run.font.name = 'Times New Roman'
                            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                            run.font.size = Pt(12)
                    # 设置第二列字体
                    for paragraph in row.cells[1].paragraphs:
                        for run in paragraph.runs:
                            run.font.name = 'Times New Roman'
                            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
                            run.font.size = Pt(12)
                
                # 设置表格列宽（WPS兼容）
                from docx.shared import Inches
                col_widths_ecss = [Inches(1.5), Inches(5.0)]
                self._set_column_widths_strict(table, col_widths_ecss)
        else:
            self.doc.add_paragraph("ECSS系统数据库查询未发现相关风险记录。")
