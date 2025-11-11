import requests
import os
import time
import hashlib
from typing import Dict, Optional

# 确保环境变量被加载（适用于独立运行）
try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass  # 如果没有安装python-dotenv，忽略

# 建议将API密钥存储在环境变量中
QIXIN_API_KEY = os.environ.get('QIXIN_API_KEY')
QIXIN_SECRET_KEY = os.environ.get('QIXIN_SECRET_KEY')
BASE_URL = "https://api.qixin.com"

# ====== 全局开发模式配置 ======
# 开发模式：True时限制数据获取数量以节省API费用，False时获取全部数据
DEV_MODE = False  # 修改此处即可切换全局开发/生产模式
DEV_MODE_LIMIT = 5  # 开发模式下的数据获取限制（条数）

def _call_qixin_api(endpoint: str, params: Dict[str, str]) -> Dict:
    """
    通用的启信宝API调用函数
    
    Args:
        endpoint: API端点（如："/APIService/enterprise/getBasicInfo"）
        params: 查询参数字典
    
    Returns:
        dict: API响应数据或错误信息
    """
    if not QIXIN_API_KEY:
        return {"error": "未配置启信宝API密钥 (QIXIN_API_KEY)"}
    
    if not QIXIN_SECRET_KEY:
        return {"error": "未配置启信宝SECRET密钥 (QIXIN_SECRET_KEY)"}

    # 生成时间戳（毫秒）
    timestamp = str(int(time.time() * 1000))
    
    # 生成签名：appkey + timestamp + secret_key 的 MD5
    sign_string = f"{QIXIN_API_KEY}{timestamp}{QIXIN_SECRET_KEY}"
    sign = hashlib.md5(sign_string.encode('utf-8')).hexdigest().lower()

    url = f"{BASE_URL}{endpoint}"
    
    # 设置Headers
    headers = {
        "Auth-Version": "2.0",
        "appkey": QIXIN_API_KEY,
        "timestamp": timestamp,
        "sign": sign
    }

    try:
        response = requests.get(url, headers=headers, params=params, timeout=15)
        response.raise_for_status()
        data = response.json()
        
        print(f"API调用: {endpoint}")
        print(f"响应状态: {response.status_code}")
        print(f"响应结果: {data.get('status', 'unknown')} - {data.get('message', '')}")
        
        if data.get('status') == '200':
            return data.get('data', {})
        else:
            return {"error": f"API返回错误: {data.get('message', 'Unknown error')}"}
    except requests.exceptions.RequestException as e:
        return {"error": f"请求API时发生网络错误: {e}"}
    except Exception as e:
        return {"error": f"处理API响应时发生未知错误: {e}"}

# ====== 企业基本信息相关API ======

def get_company_basic_info(company_name: str) -> Dict:
    """获取企业工商照面信息"""
    return _call_qixin_api("/APIService/enterprise/getBasicInfo", {"keyword": company_name})

def get_annual_reports(company_name: str) -> Dict:
    """获取工商年报信息"""
    return _call_qixin_api("/APIService/reports/getReportListByName", {"keyword": company_name})

def get_social_security(company_name: str) -> Dict:
    """获取社保信息"""
    return _call_qixin_api("/APIService/reports/getSocialSecurityByName", {"keyword": company_name})

# ====== 股东及人员信息相关API ======

def get_shareholders(company_name: str, skip: int = 0) -> Dict:
    """获取工商股东信息（单页，最多20条）"""
    params = {"keyword": company_name}
    if skip > 0:
        params["skip"] = skip
    return _call_qixin_api("/APIService/enterprise/getEntPartners", params)


def get_shareholders_all(company_name: str, max_count: int = None, dev_mode: bool = None) -> Dict:
    """
    获取企业股东信息（全部或指定数量）
    
    Args:
        company_name: 公司名称
        max_count: 最大获取数量，None表示获取全部
        dev_mode: 开发模式，True时限制最多10条（默认关闭，因为股东数据量通常不大）
    
    Returns:
        包含所有数据的字典，格式：
        {
            "total": 总数量,
            "items": [所有股东列表],
            "has_more": 是否还有更多数据
        }
    """
    # 使用全局配置（如果未指定）
    if dev_mode is None:
        dev_mode = DEV_MODE
    
    # 开发模式限制
    if dev_mode and (max_count is None or max_count > DEV_MODE_LIMIT):
        max_count = DEV_MODE_LIMIT
        print(f"🧪 开发模式：限制获取最多{DEV_MODE_LIMIT}条股东信息以节省费用")
    
    all_data = []
    skip = 0
    page_size = 20  # API每页最多返回20条
    total_count = 0
    
    print(f"开始获取 {company_name} 的股东信息...")
    
    while True:
        # 获取当前页数据
        print(f"  正在获取第 {skip//page_size + 1} 页（跳过 {skip} 条）...")
        result = get_shareholders(company_name, skip)
        
        if "error" in result:
            print(f"  ❌ 获取失败: {result['error']}")
            return {
                "error": result["error"],
                "total": total_count,
                "items": all_data,
                "has_more": False
            }
        
        # 提取当前页数据
        # 注意：_call_qixin_api 已经返回了 data 字段，所以 result 直接包含 total 和 items
        current_data = result.get("items", [])
        total_count = result.get("total", 0)
        current_num = len(current_data)
        
        print(f"  ✅ 本页获取到 {current_num} 条，总共 {total_count} 条")
        
        # 添加到总列表
        all_data.extend(current_data)
        
        # 检查是否需要继续获取
        if current_num < page_size:
            # 当前页数据不足20条，说明已经是最后一页
            print("  📄 已到达最后一页")
            break
            
        if max_count and len(all_data) >= max_count:
            # 已达到指定数量限制
            all_data = all_data[:max_count]
            print(f"  🎯 已达到指定数量限制 {max_count} 条")
            break
            
        if len(all_data) >= total_count:
            # 已获取全部数据
            print("  🎉 已获取全部数据")
            break
        
        # 准备下一页
        skip += page_size
        
        # 安全检查：避免无限循环
        if skip > total_count + page_size:
            print("  ⚠️ 安全退出：跳过数量超过总数")
            break
    
    final_count = len(all_data)
    has_more = final_count < total_count
    
    print(f"🎯 股东信息获取完成：{final_count}/{total_count} 条")
    
    return {
        "total": total_count,
        "items": all_data,
        "has_more": has_more
    }


def get_equity_structure(company_name: str) -> Dict:
    """获取股权穿透信息（三层股东）"""
    return _call_qixin_api("/APIService/relation/getEquityStructureByName", {"name": company_name})

def get_key_personnel(company_name: str) -> Dict:
    """获取主要人员信息"""
    return _call_qixin_api("/APIService/enterprise/getEmployees", {"keyword": company_name})

# ====== 诉讼风险相关API ======

def get_case_info(company_name: str, skip: int = 0) -> Dict:
    """
    获取立案信息（单页，最多20条）
    
    Args:
        company_name: 公司名称
        skip: 跳过的记录数（用于分页）
    """
    params = {"keyword": company_name}
    if skip > 0:
        params["skip"] = skip
    return _call_qixin_api("/APIService/case/getCaseDetailListByName", params)

def get_case_info_all(company_name: str, max_count: int = None, dev_mode: bool = None) -> Dict:
    """
    获取立案信息（全部或指定数量）
    
    Args:
        company_name: 公司名称
        max_count: 最大获取数量，None表示获取全部
        dev_mode: 开发模式，None时使用全局配置DEV_MODE
    
    Returns:
        包含所有数据的字典，格式：
        {
            "total": 总数量,
            "num": 实际获取数量,
            "items": [所有立案信息],
            "has_more": 是否还有更多数据
        }
    """
    # 使用全局配置（如果未指定）
    if dev_mode is None:
        dev_mode = DEV_MODE
    
    # 开发模式限制
    if dev_mode and (max_count is None or max_count > DEV_MODE_LIMIT):
        max_count = DEV_MODE_LIMIT
        print(f"🧪 开发模式：限制获取最多{DEV_MODE_LIMIT}条立案信息以节省费用")
    
    all_data = []
    skip = 0
    page_size = 20  # API每页最多返回20条
    total_count = 0
    
    print(f"开始获取 {company_name} 的立案信息...")
    
    while True:
        # 获取当前页数据
        print(f"  正在获取第 {skip//page_size + 1} 页（跳过 {skip} 条）...")
        result = get_case_info(company_name, skip)
        
        if 'error' in result:
            print(f"  ❌ 获取失败: {result['error']}")
            break
        
        # 获取总数
        if skip == 0:
            total_count = result.get('total', 0)
            print(f"  📊 总共有 {total_count} 条立案信息")
            
            # 如果指定了max_count，调整total_count
            if max_count is not None and max_count < total_count:
                total_count = max_count
                print(f"  ⚠️  限制获取数量为 {max_count} 条")
        
        # 获取当前页数据
        items = result.get('items', [])
        if not items:
            print(f"  ⚠️  当前页无数据，停止获取")
            break
        
        print(f"  ✅ 获取到 {len(items)} 条数据")
        all_data.extend(items)
        
        # 检查是否达到目标数量
        if max_count is not None and len(all_data) >= max_count:
            all_data = all_data[:max_count]
            print(f"  🎯 已达到目标数量 {max_count} 条，停止获取")
            break
        
        # 检查是否还有更多数据
        if len(all_data) >= total_count:
            print(f"  🎉 已获取全部 {len(all_data)} 条数据")
            break
        
        # 准备获取下一页
        skip += page_size
    
    print(f"✅ 立案信息获取完成：总数 {total_count}，实际获取 {len(all_data)} 条")
    
    return {
        "total": total_count,
        "num": len(all_data),
        "items": all_data,
        "has_more": len(all_data) < total_count
    }

def get_lawsuit_list(company_name: str, skip: int = 0) -> Dict:
    """获取企业裁判文书列表（单页，最多20条）"""
    params = {"name": company_name}
    if skip > 0:
        params["skip"] = skip
    return _call_qixin_api("/APIService/lawsuit/getLawsuitListByName", params)


def get_lawsuit_list_all(company_name: str, max_count: int = None, dev_mode: bool = None) -> Dict:
    """
    获取企业裁判文书列表（全部或指定数量）
    
    Args:
        company_name: 公司名称
        max_count: 最大获取数量，None表示获取全部
        dev_mode: 开发模式，None时使用全局配置DEV_MODE
    
    Returns:
        包含所有数据的字典，格式：
        {
            "total": 总数量,
            "num": 实际获取数量,
            "data": [所有裁判文书列表],
            "has_more": 是否还有更多数据
        }
    """
    # 使用全局配置（如果未指定）
    if dev_mode is None:
        dev_mode = DEV_MODE
    
    # 开发模式限制
    if dev_mode and (max_count is None or max_count > DEV_MODE_LIMIT):
        max_count = DEV_MODE_LIMIT
        print(f"🧪 开发模式：限制获取最多{DEV_MODE_LIMIT}条裁判文书以节省费用")
    
    all_data = []
    skip = 0
    page_size = 20  # API每页最多返回20条
    total_count = 0
    
    print(f"开始获取 {company_name} 的裁判文书列表...")
    
    while True:
        # 获取当前页数据
        print(f"  正在获取第 {skip//page_size + 1} 页（跳过 {skip} 条）...")
        result = get_lawsuit_list(company_name, skip)
        
        if "error" in result:
            print(f"  ❌ 获取失败: {result['error']}")
            return {
                "error": result["error"],
                "total": total_count,
                "num": len(all_data),
                "data": all_data,
                "has_more": False
            }
        
        # 提取当前页数据
        current_data = result.get("items", [])  # API返回的是items字段，不是data
        current_num = result.get("num", 0)
        total_count = result.get("total", 0)
        
        print(f"  ✅ 本页获取到 {current_num} 条，总共 {total_count} 条")
        
        # 添加到总列表
        all_data.extend(current_data)
        
        # 检查是否需要继续获取
        if current_num < page_size:
            # 当前页数据不足20条，说明已经是最后一页
            print("  📄 已到达最后一页")
            break
            
        if max_count and len(all_data) >= max_count:
            # 已达到指定数量限制
            all_data = all_data[:max_count]
            print(f"  🎯 已达到指定数量限制 {max_count} 条")
            break
            
        if len(all_data) >= total_count:
            # 已获取全部数据
            print("  🎉 已获取全部数据")
            break
        
        # 准备下一页
        skip += page_size
        
        # 安全检查：避免无限循环
        if skip > total_count + page_size:
            print("  ⚠️ 安全退出：跳过数量超过总数")
            break
    
    final_count = len(all_data)
    has_more = final_count < total_count
    
    print(f"🎯 裁判文书列表获取完成：{final_count}/{total_count} 条")
    
    return {
        "total": total_count,
        "num": final_count,
        "data": all_data,
        "has_more": has_more
    }

def get_lawsuit_detail(lawsuit_id: str) -> Dict:
    """获取指定裁判文书详情"""
    return _call_qixin_api("/APIService/lawsuit/getLawsuitDetail", {"id": lawsuit_id})

def get_lawsuit_details_batch(company_name: str, max_details: int = None) -> Dict:
    """
    批量获取企业裁判文书详情
    先获取全部或指定数量的裁判文书列表，然后批量获取文书的详情
    
    Args:
        company_name: 企业名称
        max_details: 最多获取详情的文书数量，None表示获取全部
    
    Returns:
        包含列表和详情的完整数据
    """
    # 使用新的get_lawsuit_list_all函数获取裁判文书列表
    lawsuit_list_result = get_lawsuit_list_all(company_name, max_details)
    
    if "error" in lawsuit_list_result:
        return {"error": f"获取裁判文书列表失败: {lawsuit_list_result['error']}"}
    
    # 提取文书列表
    lawsuit_items = lawsuit_list_result.get('data', [])
    total_count = lawsuit_list_result.get('total', 0)
    has_more = lawsuit_list_result.get('has_more', False)
    
    if not lawsuit_items:
        return {
            "total": total_count,
            "num": 0,
            "lawsuit_details": [],
            "message": "未找到裁判文书",
            "has_more": has_more
        }
    
    print(f"已获取 {len(lawsuit_items)} 个裁判文书，开始获取详情...")
    
    # 批量获取详情
    lawsuit_details = []
    success_count = 0
    error_count = 0
    
    for i, item in enumerate(lawsuit_items, 1):
        lawsuit_id = item.get('id')
        if lawsuit_id:
            print(f"  正在获取第 {i}/{len(lawsuit_items)} 个文书详情 (ID: {lawsuit_id})")
            detail = get_lawsuit_detail(lawsuit_id)
            if "error" not in detail:
                lawsuit_details.append({
                    "list_item": item,  # 保留列表中的基本信息
                    "detail": detail    # 详细信息
                })
                success_count += 1
                print(f"    ✅ 获取成功")
            else:
                print(f"    ❌ 获取详情失败: {detail['error']}")
                error_count += 1
        else:
            print(f"    ⚠️ 第 {i} 个文书缺少ID，跳过")
            error_count += 1
    
    print(f"裁判文书详情获取完成！成功: {success_count}, 失败: {error_count}")
    
    return {
        "total": total_count,
        "num": len(lawsuit_details),
        "lawsuit_details": lawsuit_details,
        "success_count": success_count,
        "error_count": error_count,
        "has_more": has_more
    }

def get_restricted_consumption(company_name: str) -> Dict:
    """获取限制高消费信息"""
    return _call_qixin_api("/APIService/risk/getRestrictedConsumer", {"ename": company_name})

def get_executed_person(company_name: str, skip: int = 0) -> Dict:
    """
    获取被执行企业信息（API 17.5，单页）
    
    Args:
        company_name: 公司名称
        skip: 跳过的记录数（用于分页）
    """
    return _call_qixin_api("/APIService/execution/getExecutedpersonListByName", {"name": company_name, "skip": skip})

def get_executed_person_all(company_name: str, max_count: int = None, dev_mode: bool = None) -> Dict:
    """
    获取被执行企业信息（全部或指定数量）
    
    Args:
        company_name: 公司名称
        max_count: 最大获取数量，None表示获取全部
        dev_mode: 开发模式，None时使用全局配置DEV_MODE
    
    Returns:
        包含所有数据的字典，格式：
        {
            "total": 总数量,
            "num": 实际获取数量,
            "items": [所有被执行记录],
            "has_more": 是否还有更多数据
        }
    """
    # 使用全局配置（如果未指定）
    if dev_mode is None:
        dev_mode = DEV_MODE
    
    # 开发模式限制
    if dev_mode and (max_count is None or max_count > DEV_MODE_LIMIT):
        max_count = DEV_MODE_LIMIT
        print(f"🧪 开发模式：限制获取最多{DEV_MODE_LIMIT}条被执行记录以节省费用")
    
    all_data = []
    skip = 0
    page_size = 20  # API每页最多返回20条
    total_count = 0
    
    print(f"开始获取 {company_name} 的被执行企业信息...")
    
    while True:
        # 获取当前页数据
        print(f"  正在获取第 {skip//page_size + 1} 页（跳过 {skip} 条）...")
        result = get_executed_person(company_name, skip)
        
        if "error" in result:
            print(f"  ❌ 获取失败: {result['error']}")
            return {
                "error": result["error"],
                "total": total_count,
                "num": len(all_data),
                "items": all_data,
                "has_more": False
            }
        
        # 提取当前页数据
        current_data = result.get("items", [])
        total_count = result.get("total", 0)
        current_num = result.get("num", 0)
        
        print(f"  ✅ 获取成功：本页 {current_num} 条，总计 {total_count} 条")
        
        # 添加到总数据
        all_data.extend(current_data)
        
        # 检查是否达到获取上限
        if max_count and len(all_data) >= max_count:
            all_data = all_data[:max_count]
            print(f"  已达到获取上限 {max_count} 条，停止获取")
            break
        
        # 检查是否还有更多数据
        if len(all_data) >= total_count or current_num < page_size:
            print(f"  已获取所有数据，共 {len(all_data)} 条")
            break
        
        # 准备获取下一页
        skip += page_size
    
    has_more = len(all_data) < total_count
    
    return {
        "total": total_count,
        "num": len(all_data),
        "items": all_data,
        "has_more": has_more
    }

# ====== 黑名单及违法信息相关API ======

def get_blacklist_info(company_name: str) -> Dict:
    """获取外部黑名单信息"""
    return _call_qixin_api("/APIService/enterprise/getEntBlacklistByKeyword", {"keyword": company_name})

def get_bribery_lawsuit(company_name: str) -> Dict:
    """获取行贿违法信息"""
    return _call_qixin_api("/APIService/lawsuit/getBriberyLawsuitByName", {"name": company_name})

def get_admin_punishment(company_name: str) -> Dict:
    """获取行政处罚信息"""
    return _call_qixin_api("/APIService/v2/adminPunish/getAdminPunishByName", {"keyword": company_name})

def get_business_abnormal(company_name: str) -> Dict:
    """获取经营异常信息"""
    return _call_qixin_api("/APIService/enterprise/getAbnormals", {"keyword": company_name})

def get_serious_illegal(company_name: str) -> Dict:
    """获取严重违法信息"""
    return _call_qixin_api("/APIService/enterprise/getSeriousIllegalByName", {"name": company_name})

def get_inspection_info(company_name: str) -> Dict:
    """获取抽查检查信息"""
    return _call_qixin_api("/APIService/checkup/getCheckupListByName", {"name": company_name})

# ====== 舆情信息相关API ======

def get_news_info(company_name: str, skip: int = 0) -> Dict:
    """获取新闻列表信息（单页，最多20条）"""
    # 只要以下负面舆情标签：高管违法、破产暂停、侵权抄袭、偷税漏税、违法违规、造假欺诈、信誉情况、招标采购、安全事故、产品不合格、重大事件、虚假宣传
    tag_list = '["103","104","107","108","111","112","113","117","128","129","133","136"]'
    
    params = {
        "name": company_name,
        "tag_list": tag_list,
        "sentiment": '["neg"]',  # 只要负面新闻
    }
    if skip > 0:
        params["skip"] = skip
    return _call_qixin_api("/APIService/v2/news/getNewsListByName", params)


def get_news_info_all(company_name: str, max_count: int = None, dev_mode: bool = None) -> Dict:
    """
    获取企业负面新闻列表（全部或指定数量）
    
    Args:
        company_name: 公司名称
        max_count: 最大获取数量，None表示获取全部
        dev_mode: 开发模式，None时使用全局配置DEV_MODE
    
    Returns:
        包含所有数据的字典，格式：
        {
            "total": 总数量,
            "items": [所有新闻列表],
            "has_more": 是否还有更多
        }
    """
    # 使用全局配置（如果未指定）
    if dev_mode is None:
        dev_mode = DEV_MODE
    
    # 开发模式限制
    if dev_mode and (max_count is None or max_count > DEV_MODE_LIMIT):
        max_count = DEV_MODE_LIMIT
        print(f"🧪 开发模式：限制获取最多{DEV_MODE_LIMIT}条负面新闻以节省费用")
    
    all_data = []
    skip = 0
    page_size = 20  # API每页最多返回20条
    total_count = 0
    
    print(f"开始获取 {company_name} 的负面新闻列表...")
    
    while True:
        # 获取当前页数据
        print(f"  正在获取第 {skip//page_size + 1} 页（跳过 {skip} 条）...")
        result = get_news_info(company_name, skip)
        
        if "error" in result:
            print(f"  ❌ 获取失败: {result['error']}")
            return {
                "error": result["error"],
                "total": total_count,
                "items": all_data,
                "has_more": False
            }
        
        # 提取当前页数据
        current_data = result.get("items", [])
        total_count = result.get("total", 0)
        current_num = len(current_data)
        
        print(f"  ✅ 本页获取到 {current_num} 条，总共 {total_count} 条")
        
        # 添加到总列表
        all_data.extend(current_data)
        
        # 检查是否需要继续获取
        if current_num < page_size:
            # 当前页数据不足20条，说明已经是最后一页
            print("  📄 已到达最后一页")
            break
            
        if max_count and len(all_data) >= max_count:
            # 已达到指定数量限制
            all_data = all_data[:max_count]
            print(f"  🎯 已达到指定数量限制 {max_count} 条")
            break
            
        if len(all_data) >= total_count:
            # 已获取全部数据
            print("  🎉 已获取全部数据")
            break
        
        # 准备下一页
        skip += page_size
        
        # 安全检查：避免无限循环
        if skip > total_count + page_size:
            print("  ⚠️ 安全退出：跳过数量超过总数")
            break
    
    final_count = len(all_data)
    has_more = final_count < total_count
    
    print(f"🎯 负面新闻列表获取完成：{final_count}/{total_count} 条")
    
    return {
        "total": total_count,
        "items": all_data,
        "has_more": has_more
    }


def generate_report_data(company_name: str, is_listed: str, ecss_hit: str, ecss_reason: str, ecss_risk_type: str) -> Dict:
    """
    报告生成的数据处理主函数。
    调用所有相关API获取完整的企业信息。
    """
    print(f"开始生成 '{company_name}' 的尽调报告数据...")
    
    # 存储所有API调用结果
    report_data = {
        "input_params": {
            "company_name": company_name,
            "is_listed": is_listed,
            "ecss_hit": ecss_hit,
            "ecss_reason": ecss_reason,
            "ecss_risk_type": ecss_risk_type
        }
    }
    
    # 定义所有需要调用的API及其对应函数
    api_calls = [
        ("basic_info", "企业基本信息", get_company_basic_info),
        ("annual_reports", "工商年报", get_annual_reports),
        ("social_security", "社保信息", get_social_security),
        ("shareholders", "股东信息", get_shareholders_all),
        ("equity_structure", "股权穿透", get_equity_structure),
        ("key_personnel", "主要人员", get_key_personnel),
        ("case_info", "立案信息", get_case_info_all),
        ("lawsuit_list", "裁判文书列表", get_lawsuit_list_all),
        ("lawsuit_data", "裁判文书(列表+详情)", get_lawsuit_details_batch),
        ("executed_person", "被执行企业", get_executed_person_all),
        ("restricted_consumption", "限制高消费", get_restricted_consumption),
        ("blacklist_info", "外部黑名单", get_blacklist_info),
        ("bribery_lawsuit", "行贿违法", get_bribery_lawsuit),
        ("admin_punishment", "行政处罚", get_admin_punishment),
        ("business_abnormal", "经营异常", get_business_abnormal),
        ("serious_illegal", "严重违法", get_serious_illegal),
        ("inspection_info", "抽查检查", get_inspection_info),
        ("news_info", "舆情信息", get_news_info_all)
    ]
    
    # 执行所有API调用
    success_count = 0
    error_count = 0
    
    for data_key, description, api_function in api_calls:
        print(f"正在获取 {description}...")
        try:
            result = api_function(company_name)
            report_data[data_key] = result
            
            if "error" in result:
                print(f"  ❌ {description} 获取失败: {result['error']}")
                error_count += 1
            else:
                print(f"  ✅ {description} 获取成功")
                success_count += 1
                
        except Exception as e:
            print(f"  ❌ {description} 调用异常: {e}")
            report_data[data_key] = {"error": f"调用异常: {e}"}
            error_count += 1
    
    print(f"\n数据获取完成！成功: {success_count}, 失败: {error_count}")
    return report_data


if __name__ == "__main__":
    """
    测试API调用的主函数
    可以单独测试某个API或完整的报告数据生成
    """
    import json
    
    # 测试公司名称
    # test_company = "深圳市腾讯计算机系统有限公司"
    # test_company = "小米科技有限责任公司"
    # test_company = "武汉得到科技有限公司"  # 31条裁判文书
    # test_company = "红豆集团有限公司"
    test_company = "青岛鼎信通讯股份有限公司"
    
    print("=== 启信宝API测试工具 ===")
    print(f"测试公司: {test_company}")
    print()
    
    # 可选择的测试模式
    test_mode = input("请选择测试模式:\n1. 完整报告数据生成\n2. 单个API测试\n请输入选项 (1 或 2): ").strip()
    
    if test_mode == "1":
        # 完整报告数据生成测试
        print("\n开始完整报告数据生成测试...")
        result = generate_report_data(
            company_name=test_company,
            is_listed="否",
            ecss_hit="否", 
            ecss_reason="",
            ecss_risk_type=""
        )
        print("\n=== 完整数据获取结果 ===")
        print(json.dumps(result, ensure_ascii=False, indent=2))
        
    elif test_mode == "2":
        # 单个API测试
        api_options = {
            "1": ("企业基本信息", get_company_basic_info),
            "2": ("工商年报", get_annual_reports),
            "3": ("社保信息", get_social_security),
            "4": ("股东信息(单页)", get_shareholders),
            "5": ("股东信息(全部)", get_shareholders_all),
            "6": ("股权穿透", get_equity_structure),
            "7": ("主要人员", get_key_personnel),
            "8": ("立案信息(单页)", get_case_info),
            "9": ("立案信息(全部)", get_case_info_all),
            "10": ("裁判文书列表(单页)", get_lawsuit_list),
            "11": ("裁判文书列表(全部)", get_lawsuit_list_all),
            "12": ("裁判文书(列表+详情)", get_lawsuit_details_batch),
            "13": ("被执行企业(单页)", get_executed_person),
            "14": ("被执行企业(全部)", get_executed_person_all),
            "15": ("限制高消费", get_restricted_consumption),
            "16": ("外部黑名单", get_blacklist_info),
            "17": ("行贿违法", get_bribery_lawsuit),
            "18": ("行政处罚", get_admin_punishment),
            "19": ("经营异常", get_business_abnormal),
            "20": ("严重违法", get_serious_illegal),
            "21": ("抽查检查", get_inspection_info),
            "22": ("舆情信息(单页)", get_news_info),
            "23": ("舆情信息(全部)", get_news_info_all)
        }
        
        print("\n=== 可测试的API列表 ===")
        for key, (name, _) in api_options.items():
            print(f"{key}. {name}")
        print("24. 裁判文书详情（需要文书ID）")
        
        choice = input("\n请输入要测试的API编号: ").strip()
        
        if choice in api_options:
            api_name, api_function = api_options[choice]
            print(f"\n正在测试: {api_name}")
            print("-" * 50)
            
            try:
                # 特殊处理：序号4的股东信息(单页)可以指定skip参数
                if choice == "4":
                    skip_input = input("请输入跳过条目数（默认为0，直接回车跳过）: ").strip()
                    if skip_input.isdigit():
                        skip = int(skip_input)
                        print(f"将跳过前 {skip} 条记录...")
                        result = api_function(test_company, skip)
                    else:
                        print("使用默认参数（不跳过任何记录）...")
                        result = api_function(test_company)
                
                # 特殊处理：序号5的股东信息(全部)可以指定最大数量
                elif choice == "5":
                    max_input = input("请输入最大获取数量（默认获取全部，直接回车跳过）: ").strip()
                    if max_input.isdigit():
                        max_count = int(max_input)
                        print(f"将最多获取 {max_count} 条记录...")
                        result = api_function(test_company, max_count)
                    else:
                        print("将获取全部记录...")
                        result = api_function(test_company)
                
                # 特殊处理：序号8的立案信息(单页)可以指定skip参数
                elif choice == "8":
                    skip_input = input("请输入跳过条目数（默认为0，直接回车跳过）: ").strip()
                    if skip_input.isdigit():
                        skip = int(skip_input)
                        print(f"将跳过前 {skip} 条记录...")
                        result = api_function(test_company, skip)
                    else:
                        print("使用默认参数（不跳过任何记录）...")
                        result = api_function(test_company)
                
                # 特殊处理：序号9的立案信息(全部)可以指定最大数量
                elif choice == "9":
                    max_input = input("请输入最大获取数量（默认获取全部，直接回车跳过）: ").strip()
                    if max_input.isdigit():
                        max_count = int(max_input)
                        print(f"将最多获取 {max_count} 条记录...")
                        result = api_function(test_company, max_count)
                    else:
                        print("将获取全部记录...")
                        result = api_function(test_company)
                
                # 特殊处理：序号10的裁判文书列表(单页)可以指定skip参数
                elif choice == "10":
                    skip_input = input("请输入跳过条目数（默认为0，直接回车跳过）: ").strip()
                    if skip_input.isdigit():
                        skip = int(skip_input)
                        print(f"将跳过前 {skip} 条记录...")
                        result = api_function(test_company, skip)
                    else:
                        print("使用默认参数（不跳过任何记录）...")
                        result = api_function(test_company)
                
                # 特殊处理：序号11的裁判文书列表(全部)可以指定最大数量
                elif choice == "11":
                    max_input = input("请输入最大获取数量（默认获取全部，直接回车跳过）: ").strip()
                    if max_input.isdigit():
                        max_count = int(max_input)
                        print(f"将最多获取 {max_count} 条记录...")
                        result = api_function(test_company, max_count)
                    else:
                        print("将获取全部记录...")
                        result = api_function(test_company)
                
                # 特殊处理：序号12的裁判文书(列表+详情)可以指定最大详情数量
                elif choice == "12":
                    max_input = input("请输入最大获取详情数量（默认获取全部，直接回车跳过）: ").strip()
                    if max_input.isdigit():
                        max_details = int(max_input)
                        print(f"将最多获取 {max_details} 个文书的详情...")
                        result = api_function(test_company, max_details)
                    else:
                        print("将获取全部文书的详情...")
                        result = api_function(test_company)
                
                # 特殊处理：序号22的舆情信息(单页)可以指定skip参数
                elif choice == "22":
                    skip_input = input("请输入跳过条目数（默认为0，直接回车跳过）: ").strip()
                    if skip_input.isdigit():
                        skip = int(skip_input)
                        print(f"将跳过前 {skip} 条记录...")
                        result = api_function(test_company, skip)
                    else:
                        print("使用默认参数（不跳过任何记录）...")
                        result = api_function(test_company)
                
                # 特殊处理：序号23的舆情信息(全部)可以指定最大数量
                elif choice == "23":
                    max_input = input("请输入最大获取数量（默认获取全部，直接回车跳过）: ").strip()
                    if max_input.isdigit():
                        max_count = int(max_input)
                        print(f"将最多获取 {max_count} 条记录...")
                        result = api_function(test_company, max_count)
                    else:
                        print("将获取全部记录...")
                        result = api_function(test_company)
                
                # 其他API使用默认参数
                else:
                    result = api_function(test_company)
                
                print(f"✅ {api_name} 调用成功")
                print(f"响应数据:")
                print(json.dumps(result, ensure_ascii=False, indent=2))
            except Exception as e:
                print(f"❌ {api_name} 调用失败: {e}")
        elif choice == "24":
            # 裁判文书详情需要特殊处理
            print(f"\n正在测试: 裁判文书详情")
            print("-" * 50)
            lawsuit_id = input("请输入裁判文书ID（例如：55503be4f7d76478492abf00）: ").strip()
            
            if lawsuit_id:
                try:
                    result = get_lawsuit_detail(lawsuit_id)
                    print(f"✅ 裁判文书详情 调用成功")
                    print(f"响应数据:")
                    print(json.dumps(result, ensure_ascii=False, indent=2))
                except Exception as e:
                    print(f"❌ 裁判文书详情 调用失败: {e}")
            else:
                print("❌ 请提供有效的裁判文书ID")
        else:
            print("❌ 无效的API编号")
    else:
        print("❌ 无效的测试模式选择")
