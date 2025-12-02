import requests
import json
import pandas as pd
import math
import time

# 请登录：http://ecard.m.hust.edu.cn/wechat-web/QueryController/Queryurl.html

# ==========================================================
# 🛑 必填项：请替换以下两个变量 🛑
# ==========================================================

# 1. 【核心】请替换为您当前浏览器中获取到的有效 JSESSIONID
CURRENT_JSESSIONID = "17050A33C0D26A19453AB7CF2DE8A851" 

# 2. 您的学号/卡号 (来自请求中的 account 参数)
ACCOUNT_ID = "276851"

# ==========================================================
# ⚙️ 配置项：调整爬取范围 ⚙️
# ==========================================================

# 设定要爬取的年份
TARGET_YEAR = 2025 # 根据您的日志，使用 2025 年测试
# 设定要爬取的月份范围
START_MONTH = 9
END_MONTH = 11

# ==========================================================
# 基础配置，通常无需修改
# ==========================================================

BASE_URL = "http://ecard.m.hust.edu.cn/wechat-web/QueryController/select.html"
HEADERS = {
    "Accept": "text/javascript, application/javascript, application/ecmascript, application/x-ecmascript, */*; q=0.01",
    "Referer": "http://ecard.m.hust.edu.cn/wechat-web/QueryController/Queryurl.html",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/142.0.0.0 Safari/537.36",
    "X-Requested-With": "XMLHttpRequest"
}

# 更新请求头中的 Cookie
HEADERS["Cookie"] = f"JSESSIONID={CURRENT_JSESSIONID}"

all_transactions = []
session = requests.Session()
session.headers.update(HEADERS)

print(f"--- HUST 校园卡流水爬虫启动 ---")
print(f"目标年份: {TARGET_YEAR} | 查询范围: {START_MONTH} 月到 {END_MONTH} 月")

# ==========================================================
# 核心爬取循环
# ==========================================================

for month in range(START_MONTH, END_MONTH + 1):
    month_str = f"{TARGET_YEAR}-{month:02d}-01"
    total_pages = 1
    current_page = 1
    month_transactions_count = 0

    print(f"\n[开始查询] {month_str[:7]}...")

    while current_page <= total_pages:
        
        params = {
            "jsoncallback": "callJson", # 使用实际的 JSONP 函数名
            "account": ACCOUNT_ID,
            "curpage": current_page,
            "dateStatus": month_str, 
            "typeStatus": 1,         # 交易类型: 1
            "_": int(time.time() * 1000)
        }

        try:
            response = session.get(BASE_URL, params=params)
            response.raise_for_status()
            text = response.text
            
            # --- 处理 JSONP 响应 ---
            # 找到第一个 '{' 和最后一个 '}' 之间的纯 JSON 字符串
            # 兼容 callJson(...) 格式
            json_str = text[text.find("{"):text.rfind("}")+1]
            data = json.loads(json_str)
            
            # --- 数据提取与分页逻辑 ---
            transactions = data.get('total', []) # 修正：使用 'total' 字段
            row_count = int(data.get('rowcount', 0)) # 获取总记录数
            page_size = int(data.get('pagesize', 10)) # 获取每页大小
            
            # 在第一次请求时计算总页数
            if current_page == 1:
                # 向上取整计算总页数: total_pages = ceil(row_count / page_size)
                if row_count > 0 and page_size > 0:
                    total_pages = math.ceil(row_count / page_size)
                else:
                    total_pages = 1
                
                print(f"  - 总记录数: {row_count} | 总页数: {total_pages} (每页 {page_size} 条)")
            
            if transactions:
                all_transactions.extend(transactions)
                month_transactions_count += len(transactions)
                print(f"  > 成功获取第 {current_page}/{total_pages} 页，新增 {len(transactions)} 条。")
            else:
                # 如果总记录数大于0，但当前页返回空，可能说明爬取完成或参数有误
                if current_page == 1 and row_count > 0:
                     print(f"  > 警告: 第 1 页返回空数据，但总记录数 > 0。可能 'total' 字段不正确。")
                break
            
            current_page += 1
            time.sleep(1.5) # 增加延迟

        except requests.exceptions.HTTPError as e:
            print(f"  > HTTP 请求失败 ({e.response.status_code})。Cookie可能已过期，请检查！")
            break
        except json.JSONDecodeError:
            print(f"  > 响应内容不是有效 JSON。检查 Cookie 或 JSONP 处理逻辑。响应截取: {text[:50]}")
            break
        except Exception as e:
            print(f"  > 发生未知错误: {e}")
            break
            
    print(f"[查询完成] {month_str[:7]} 共计 {month_transactions_count} 条流水。")
    time.sleep(2) # 月份间休息

# ==========================================================
# 数据整合与保存
# ==========================================================

if all_transactions:
    print(f"\n\n=============================================")
    print(f"✅ 爬取完成！共获取 {len(all_transactions)} 条流水记录。")
    
    df = pd.DataFrame(all_transactions)
    output_filename = f"HUST_Ecard_Flow_Data_{TARGET_YEAR}.xlsx"
    
    # 尝试将金额字段从分转换为元 (例如 tranamt)
    try:
        df['交易金额(元)'] = df['tranamt'].astype(int) / 100
        df['卡余额(元)'] = df['cardbal'].astype(int) / 100
        df['时间'] = pd.to_datetime(df['occtime'], format='%Y%m%d%H%M%S')
        df = df.sort_values(by='时间', ascending=False)
    except:
        print("警告: 金额/时间转换失败，请检查原始数据字段类型。")
        
    df.to_excel(output_filename, index=False)
    print(f"数据已保存到文件: {output_filename}")
    print("=============================================")
else:
    print("\n❌ 未获取到任何流水数据。请再次检查 Cookie (JSESSIONID) 是否有效或TARGET_YEAR是否正确！")