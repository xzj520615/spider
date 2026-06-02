import asyncio
import aiohttp
import json
import os
import openpyxl
import time
import random
from datetime import datetime, timedelta
from urllib3.exceptions import InsecureRequestWarning
from pypinyin import lazy_pinyin  # 用于中文转拼音，实现字母排序

# 屏蔽SSL警告
import requests

requests.packages.urllib3.disable_warnings(InsecureRequestWarning)

# -------------------------- 核心配置（更新城市、公里数、新增GDP映射）--------------------------
DEPART_CITY = "北京"  # 固定出发地
ARR_CITY_LIST = [  # 更新后的城市列表
    "太原", "郑州", "沈阳", "青岛", "南京", "合肥",
    "西安", "银川", "上海", "武汉", "长春", "哈尔滨",
    "兰州", "长沙", "南昌", "杭州", "福州", "重庆",
    "成都", "西宁", "广州", "深圳", "贵阳", "海口", "乌鲁木齐"
]
# 城市对应北京的粗略公里数
CITY_TO_KM = {
    "太原": 519,
    "郑州": 657,
    "沈阳": 695,
    "青岛": 687,
    "南京": 1000,
    "合肥": 955,
    "西安": 992,
    "银川": 1093,
    "上海": 1083,
    "武汉": 1112,
    "长春": 971,
    "哈尔滨": 1235,
    "兰州": 1200,
    "长沙": 1280,
    "南昌": 1360,
    "杭州": 1300,
    "福州": 1651,
    "重庆": 1628,
    "成都": 1660,
    "西宁": 1539,
    "广州": 1890,
    "深圳": 1948,
    "贵阳": 1782,
    "海口": 2635,
    "乌鲁木齐": 2840
}
# 新增：城市GDP数据映射
CITY_TO_GDP = {
    "太原": "5800 亿元",
    "郑州": "13500 亿元",
    "沈阳": "8600 亿元",
    "青岛": "17800 亿元",
    "南京": "14059.49 亿元",
    "合肥": "12000 亿元",
    "西安": "11500 亿元",
    "银川": "2500 亿元",
    "上海": "56708.71 亿元",
    "武汉": "22107 亿元",
    "长春": "7800 亿元",
    "哈尔滨": "6500 亿元",
    "兰州": "3800 亿元",
    "长沙": "14500 亿元",
    "南昌": "8000 亿元",
    "杭州": "16900 亿元",
    "福州": "15048.58 亿元",
    "重庆": "33000 亿元",
    "成都": "24981.35 亿元",
    "西宁": "1700 亿元",
    "广州": "29800 亿元",
    "深圳": "38500 亿元",
    "贵阳": "5800 亿元",
    "海口": "2300 亿元",
    "乌鲁木齐": "4800 亿元"
}

FLIGHT_DAY_COUNT = 7  # 一周7天数据
MAX_CONCURRENCY = 3  # 3个并发（未改动）
MAX_RETRIES = 3  # 失败自动重试机制保留（未改动）
REQUEST_INTERVAL = 5 # 固定8秒请求间隔（未改动）

# User-Agent池（随机选取，防封必备，未改动）
USER_AGENTS = [
    # Windows PC 微信
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36 MicroMessenger/7.0.20.1781(0x6700143B) NetType/WIFI MiniProgramEnv/Windows",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/119.0.0.0 Safari/537.36 MicroMessenger/7.0.19.1720(0x6700133B) NetType/ETHERNET MiniProgramEnv/Windows",
    # iPhone 微信
    "Mozilla/5.0 (iPhone; CPU iPhone OS 16_6 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Mobile/15E148 MicroMessenger/8.0.37(0x18002529) NetType/WIFI MiniProgramEnv/iPhone",
    "Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Mobile/15E148 MicroMessenger/8.0.40(0x18002829) NetType/4G MiniProgramEnv/iPhone",
    # Android 手机 微信
    "Mozilla/5.0 (Linux; Android 13; SM-G998B) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/119.0.0.0 Mobile Safari/537.36 MicroMessenger/8.0.40(0x28002a37) NetType/WIFI MiniProgramEnv/Android",
    "Mozilla/5.0 (Linux; Android 12; Redmi K50 Pro) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/118.0.0.0 Mobile Safari/537.36 MicroMessenger/8.0.35(0x28002337) NetType/5G MiniProgramEnv/Android",
    "Mozilla/5.0 (Linux; Android 11; Honor 50) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/117.0.0.0 Mobile Safari/537.36 MicroMessenger/8.0.30(0x28001e37) NetType/WIFI MiniProgramEnv/Android",
    # 平板设备 微信
    "Mozilla/5.0 (iPad; CPU OS 16_6 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Mobile/15E148 MicroMessenger/8.0.38(0x18002629) NetType/WIFI MiniProgramEnv/iPad"
]


# -------------------------- 原有核心函数（完全未改动）--------------------------
def get_desktop_path():
    try:
        desktop = os.path.join(os.path.expanduser("~"), "Desktop")
        if not os.path.exists(desktop):
            os.makedirs(desktop)
        return desktop
    except Exception as e:
        print(f"获取桌面路径失败，保存到当前目录：{e}")
        return os.getcwd()


def get_week_date_list():
    today = datetime.now()
    weekday = today.weekday()
    if weekday < 5:
        days_to_saturday = 5 - weekday
    else:
        days_to_saturday = 5 - weekday + 7
    start_date = today + timedelta(days=days_to_saturday)
    date_list = [(start_date + timedelta(days=i)).strftime("%Y-%m-%d") for i in range(FLIGHT_DAY_COUNT)]
    print(f"✅ 日期范围确定：从最近周六[{date_list[0]}]开始，共7天：{date_list}")
    return date_list


def extract_single_flight_info(flight, is_share=False, main_flight_key="", arr_city="", flight_date=""):
    binfo = flight.get("binfo", {})
    flight_add_info_int = flight.get("flightAddInfoIntegration", {})
    addition_infos = flight_add_info_int.get("flightAdditionInfos", [])
    actual_carrier_desc = flight.get("actualCarrierDesc", {})
    flight_mark = flight.get("flightMark", {})
    list_label = flight.get("listLabel", {})

    left_bottom_labels = list_label.get("leftBottomLabel", [])
    refund_policy = ""
    for label in left_bottom_labels:
        policy_title = label.get("title", "")
        policy_content = label.get("value", "")
        if policy_title and policy_content:
            refund_policy = f"{policy_title}: {policy_content[:200]}..."

    service_rights = [info.get("name", "").strip() for info in addition_infos if info.get("name")]
    service_rights_str = " | ".join(service_rights) if service_rights else "无"

    flight_names = binfo.get("names", [])
    if not flight_names and binfo.get("name"):
        flight_names = binfo.get("name", [])
        if isinstance(flight_names, str):
            flight_names = [flight_names]

    flight_detail = {
        "到达城市": arr_city, "航班日期": flight_date,
        "航班类型": "共享航班" if is_share else "主航班",
        "关联主航班号": main_flight_key, "显示航班号": flight.get("flightKey", ""),
        "总价": flight.get("totalPrice", ""), "原始价格": flight.get("originShowPrice", ""),
        "最低舱位折扣": flight.get("listLowestCabinDiscount", ""),
        "最低套餐立减": flight.get("listLowestPackageCutPrice", ""),
        "出发城市": DEPART_CITY, "出发机场": binfo.get("depAirport", ""),
        "出发机场名称": binfo.get("depPlaceDesc", ""), "起飞时间": binfo.get("depTime", ""),
        "出发航站楼": binfo.get("depTerminal", ""), "到达机场": binfo.get("arrAirport", ""),
        "到达机场名称": binfo.get("arrPlaceDesc", ""), "降落时间": binfo.get("arrTime", ""),
        "到达航站楼": binfo.get("arrTerminal", ""),
        "飞行时长": binfo.get("totalDuration_v2", binfo.get("totalDuration", "")),
        "飞行总分钟数": binfo.get("totalMinute", ""),
        "是否代码共享": "是" if binfo.get("codeShare", 0) == 1 else "否",
        "实际承运航班号": binfo.get("mainCarrier", ""),
        "实际承运航班名称": binfo.get("mainCarrierSimpleNameAndNo", ""),
        "航空公司简称": binfo.get("carrierSimpleName", ""),
        "舱位等级": binfo.get("cabinDegree", ""),
        "机型": flight_names[1] if len(flight_names) >= 2 else flight_names[0] if flight_names else "",
        "服务权益": service_rights_str,
        "是否免费托运": "是" if flight_mark.get("freeLuggage", False) else "否",
        "飞机类型": flight_mark.get("planeType", ""),
        "实际承运提示": actual_carrier_desc.get("text", ""),
        "退票政策": refund_policy,
        "余票提示": flight.get("fewTicketStr", ""),
        "售票状态": flight.get("sellStatus", ""),
        "舱位类型描述": flight.get("otaFlightTypeDesc", "")
    }

    for key, value in flight_detail.items():
        if isinstance(value, dict):
            flight_detail[key] = "; ".join([f"{k}:{v}" for k, v in value.items()]) if value else ""
        elif isinstance(value, list):
            flight_detail[key] = ", ".join([str(item) for item in value]) if value else ""
        elif isinstance(value, bool):
            flight_detail[key] = "是" if value else "否"
        elif value is None:
            flight_detail[key] = ""
        else:
            flight_detail[key] = str(value).strip() if value != "" else ""

    return flight_detail


# -------------------------- 异步爬取函数（仅新增过滤含/航班号逻辑）--------------------------
async def crawl_flight_async(session, sem, arr_city, flight_date):
    async with sem:
        # 固定8秒间隔，打印提示
        print(f"⏱️  等待{REQUEST_INTERVAL}秒后发起请求：{DEPART_CITY}→{arr_city} {flight_date}")
        await asyncio.sleep(REQUEST_INTERVAL)

        url = "https://m.flight.qunar.com/flight/api/touchInnerList?wxScene=1145&wxQuery=&wx_q=U.sldlkio0502&wx_s=s_7UGHUUXHUGJWP3KS5WPOOC5IOI&wx_t=29696412&wx_v=hHQh19dDDxVgXDZzLZYA6uNIeS882_9rhbtNBeAllf-9HmzOxB2RhkzUmhkv-W4S8hs8Yw6xt_KG_6qrcu0QziWSA7xP_208GuDKqbniTJkMWVBd0W33iN7OGYHzNWi0j3uVWbgaeLtdmhcjqcvas0Z-LRhatyFsrvxh8IOS_Lxc&unionId=ovaMOwC0RG9c9kmoqccz61tIgryo&openId=oIjYJ0bHGVVgSfScbNiWSdsvxsp8&bd_source=wx&bd_origin=scene_1145"

        # UA 随机选取
        current_ua = random.choice(USER_AGENTS)
        # 可选：取消注释以下行，验证UA随机性
        # print(f"🔍 当前使用UA：{current_ua}")
        headers = {
            "User-Agent": current_ua,
            "Cookie": "wxScene=1145; wxQuery=; _q=U.sldlkio0502; csrfToken=nOAvphfHWjvPphsaJAGoMmavXROmcJcx; _s=s_7UGHUUXHUGJWP3KS5WPOOC5IOI; QunarGlobal=_Hm3_RZPsY2F72wvkULlls_1RZv-; _t=29696412; _v=hHQh19dDDxVgXDZzLZYA6uNIeS882_9rhbtNBeAllf-9HmzOxB2RhkzUmhkv-W4S8hs8Yw6xt_KG_6qrcu0QziWSA7xP_208GuDKqbniTJkMWVBd0W33iN7OGYHzNWi0j3uVWbgaeLtdmhcjqcvas0Z-LRhatyFsrvxh8IOS_Lxc; _i=_Hm3_RZPsY2F72R-kULllIYhN0w-; unionId=ovaMOwC0RG9c9kmoqccz61tIgryo; openId=oIjYJ0bHGVVgSfScbNiWSdsvxsp8; bd_source=wx; _dangerDivide=true; QN1=000151002f1078675638e6c4; Expires=Fri,01-Jan-2712:12:56GMT; Max-Age=630720000; Domain=qunar.com; Path=/; QN48=000151002f1078675640f0b6; QN300=wx",
            "xweb_xhr": "1",
            "Content-Type": "application/json",
            "Accept": "*/*",
            "sec-fetch-site": "cross-site",
            "sec-fetch-mode": "cors",
            "sec-fetch-dest": "empty",
            "Referer": "https://servicewechat.com/wx799d4d93a341b368/2793/page-frame.html",
            "Accept-Encoding": "gzip, deflate, br",
            "Accept-Language": "zh-CN,zh;q=0.9",
            "Priority": "u=1, i"
        }

        payload = {
            "page": "homeEntrance",
            "r": int(time.time() * 1000),
            "bd_source": "wx_app",
            "mpQpVersion": "3.24.33",
            "count": 8,
            "child": 0,
            "baby": 0,
            "cat": "flight_home",
            "more": "1",
            "sort": 5,
            "mpVersion": "4.1.6.14",
            "from": "wx",
            "mptoken": "oIjYJ0bHGVVgSfScbNiWSdsvxsp8",
            "flightOpenId": "oIjYJ0bHGVVgSfScbNiWSdsvxsp8",
            "depAirport": "",
            "arrAirport": "",
            "depCity": DEPART_CITY,
            "arrCity": arr_city,
            "goDate": flight_date,
            "hitType": 1
        }

        # 指数退避重试（仅失败后触发）
        for retry in range(MAX_RETRIES):
            try:
                async with session.post(
                        url=url,
                        headers=headers,
                        json=payload,
                        ssl=False,
                        timeout=aiohttp.ClientTimeout(total=60)
                ) as response:
                    if response.status == 200:
                        full_flight_json = await response.json()

                        # 提取航班列表（逻辑不变）
                        raw_flight_list = []
                        if isinstance(full_flight_json, list):
                            raw_flight_list = full_flight_json
                        elif "flightList" in full_flight_json and isinstance(full_flight_json["flightList"], list):
                            raw_flight_list = full_flight_json["flightList"]
                        elif "data" in full_flight_json and isinstance(full_flight_json["data"], list):
                            raw_flight_list = full_flight_json["data"]
                        else:
                            def find_flight_list(obj):
                                if isinstance(obj, list):
                                    for item in obj:
                                        if isinstance(item, dict) and ("flightKey" in item or "binfo" in item):
                                            return obj
                                    for item in obj:
                                        res = find_flight_list(item)
                                        if res:
                                            return res
                                elif isinstance(obj, dict):
                                    for v in obj.values():
                                        res = find_flight_list(v)
                                        if res:
                                            return res
                                return None

                            raw_flight_list = find_flight_list(full_flight_json) or []

                        flight_info_list = []
                        for main_flight in raw_flight_list:
                            main_flight_key = main_flight.get("flightKey", "")
                            # 过滤：航班号包含/（转机）则跳过
                            if "/" in main_flight_key:
                                continue
                            main_detail = extract_single_flight_info(
                                main_flight, is_share=False, main_flight_key="",
                                arr_city=arr_city, flight_date=flight_date
                            )
                            flight_info_list.append(main_detail)
                            share_flights = main_flight.get("shareFlights", [])
                            for share_flight in share_flights:
                                share_flight_key = share_flight.get("flightKey", "")
                                # 过滤：航班号包含/（转机）则跳过
                                if "/" in share_flight_key:
                                    continue
                                share_detail = extract_single_flight_info(
                                    share_flight, is_share=True, main_flight_key=main_flight_key,
                                    arr_city=arr_city, flight_date=flight_date
                                )
                                flight_info_list.append(share_detail)

                        print(
                            f"✅ 爬取成功（重试{retry}次）：{DEPART_CITY}→{arr_city} {flight_date}，共{len(flight_info_list)}条")
                        return flight_info_list
                    else:
                        error_msg = f"状态码{response.status}"
                        if retry < MAX_RETRIES - 1:
                            wait_time = 2 ** retry
                            print(f"❌ 失败{retry + 1}/{MAX_RETRIES}：{error_msg}，等待{wait_time}秒重试")
                            await asyncio.sleep(wait_time)
            except Exception as e:
                error_msg = str(e)
                if retry < MAX_RETRIES - 1:
                    wait_time = 2 ** retry
                    print(f"❌ 失败{retry + 1}/{MAX_RETRIES}：{error_msg}，等待{wait_time}秒重试")
                    await asyncio.sleep(wait_time)
                else:
                    print(f"❌ 最终失败（{MAX_RETRIES}次重试）：{DEPART_CITY}→{arr_city} {flight_date}，错误：{e}")
        return []


# -------------------------- 异步主函数（完全未改动，3个并发保留）--------------------------
async def main_async():
    date_list = get_week_date_list()
    sem = asyncio.Semaphore(MAX_CONCURRENCY)  # 启用3个并发
    tasks = []

    async with aiohttp.ClientSession() as session:
        for arr_city in ARR_CITY_LIST:
            for flight_date in date_list:
                task = asyncio.create_task(crawl_flight_async(session, sem, arr_city, flight_date))
                tasks.append(task)

        all_flight_results = await asyncio.gather(*tasks, return_exceptions=False)
        all_flight_info = []
        for result in all_flight_results:
            if result and isinstance(result, list):
                all_flight_info.extend(result)

    print(f"\n✅ 所有异步任务执行完毕，共获取{len(all_flight_info)}条航班数据")
    return all_flight_info


# -------------------------- 排序函数（完全未改动）--------------------------
def sort_flight_data(flight_info_list):
    if not flight_info_list:
        return []

    def sort_key(flight):
        arr_city_pinyin = "".join(lazy_pinyin(flight.get("到达城市", "")))
        flight_date = flight.get("航班日期", "")
        return (arr_city_pinyin, flight_date)

    sorted_flight_list = sorted(flight_info_list, key=sort_key)
    print(f"✅ 航班数据排序完成：按到达地拼音字母顺序 + 航班日期")
    return sorted_flight_list


# -------------------------- 保存Excel函数（新增公里数+GDP列）--------------------------
def save_flight_to_excel(flight_info_list):
    if not flight_info_list:
        print("❌ 无有效航班数据可保存")
        return

    desktop_path = get_desktop_path()
    excel_file_name = f"北京出发_多城市_一周航班数据（{ARR_CITY_LIST[0]}-{ARR_CITY_LIST[-1]}）.xlsx"
    excel_file_path = os.path.join(desktop_path, excel_file_name)

    try:
        # 1. 创建工作簿
        wb = openpyxl.Workbook()
        # 2. 删除默认的Sheet
        default_sheet = wb.active
        wb.remove(default_sheet)

        # 3. 按城市分组数据（自动适配新城市列表）
        city_flight_dict = {}
        for city in ARR_CITY_LIST:
            city_flight_dict[city] = []
        for flight in flight_info_list:
            arr_city = flight.get("到达城市", "")
            if arr_city in city_flight_dict:
                city_flight_dict[arr_city].append(flight)

        # 4. 创建每个城市的工作表，并添加距北京公里数+GDP列
        for city, city_flights in city_flight_dict.items():
            ws = wb.create_sheet(title=city)
            # 获取当前城市对应北京的粗略公里数和GDP
            city_km = CITY_TO_KM.get(city, "未知")
            city_gdp = CITY_TO_GDP.get(city, "未知")
            if city_flights:
                # 给每条航班数据添加「距北京粗略公里数」和「城市GDP数据」字段
                for flight_info in city_flights:
                    flight_info["距北京粗略公里数"] = f"{city_km} 公里"
                    flight_info["城市GDP数据"] = city_gdp
                # 获取表头（包含新增的公里数和GDP字段）
                headers = list(city_flights[0].keys())
                ws.append(headers)
                # 写入该城市的所有航班数据
                for flight_info in city_flights:
                    row_data = [flight_info.get(header, "") for header in headers]
                    ws.append(row_data)
                # 自动调整列宽
                for col_idx, header in enumerate(headers, 1):
                    col_letter = openpyxl.utils.get_column_letter(col_idx)
                    max_col_width = len(str(header))
                    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=col_idx, max_col=col_idx):
                        for cell in row:
                            cell_value_len = len(str(cell.value)) if cell.value else 0
                            if cell_value_len > max_col_width:
                                max_col_width = cell_value_len
                    ws.column_dimensions[col_letter].width = min(max_col_width + 3, 40)
            else:
                # 无数据时，提示信息中添加公里数和GDP
                ws.append([f"该城市暂无航班数据（距北京粗略{city_km}公里 | GDP：{city_gdp}）"])
                print(f"ℹ️  城市[{city}]暂无航班数据（距北京粗略{city_km}公里 | GDP：{city_gdp}），已创建空工作表")

        # 5. 保存工作簿
        wb.save(excel_file_path)
        wb.close()
        print(f"✅ Excel保存成功！")
        print(f"📁 文件路径：{excel_file_path}")
        print(f"📊 包含工作表数：{len(wb.sheetnames)}个（对应{len(ARR_CITY_LIST)}个城市）")
        print(f"📈 总航班数据条数：{len(flight_info_list)}条")
    except Exception as e:
        print(f"❌ Excel保存失败：{e}")
        import traceback
        traceback.print_exc()


if __name__ == "__main__":
    all_flight_data = asyncio.run(main_async())
    sorted_flight_data = sort_flight_data(all_flight_data)
    save_flight_to_excel(sorted_flight_data)
    print("\n=== 全部流程执行完毕 ===")