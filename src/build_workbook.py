#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
把 13 个城市 × 2005–2021 年的 24 列指标填入上传工作簿的「模板」表。

数据来源分三类：
  1) 原簿「数据」表已有列（直接取或按公式计算）；
  2) 外部官方年鉴抓取值（data/external/external_values.csv，附原始链接）；
  3) 公开官方来源确实不可得的，留空并在「缺失说明」中逐格列明原因，绝不编造。

用法:
  python3 src/build_workbook.py --source 豆包.xlsx --external data/external/external_values.csv --output 豆包_已填充.xlsx
"""
import argparse
import csv
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

PROVINCE_DEFAULT = "河北省"
MUNICIPALITIES = ("北京市", "天津市")
HEBEI_ORDER = ["石家庄市", "唐山市", "秦皇岛市", "邯郸市", "邢台市", "保定市",
               "张家口市", "承德市", "沧州市", "廊坊市", "衡水市"]

# 模板列 -> (字段, 数字格式, 小数位)
COLS = {
    "D": ("人均GDP", "#,##0", 0),
    "E": ("GDP增长率", "0.0", 1),
    "F": ("三产占比", "0.00", 2),
    "G": ("社零", "#,##0", 0),
    "H": ("科研人员", "0.00", 2),
    "I": ("科技支出占比", "0.00", 2),
    "J": ("全社会用电量", "#,##0", 0),
    "K": ("天然气供给量", "#,##0", 0),
    "L": ("二产占比", "0.00", 2),
    "M": ("万元GDP能耗", "0.0000", 4),
    "N": ("能源消耗弹性系数", "0.00", 2),
    "O": ("污水处理率", "0.00", 2),
    "P": ("绿化覆盖率", "0.00", 2),
    "Q": ("人均公园绿地面积", "0.00", 2),
    "R": ("工业SO2", "0.0", 1),
    "S": ("PM2.5", "0.0", 1),
    "T": ("城镇化率", "0.00", 2),
    "U": ("人口密度", "0.0", 1),
    "V": ("发明专利授权量", "#,##0", 0),
    "W": ("互联网宽带用户数", "0.0", 1),
    "X": ("每万人大学生数", "0.0", 1),
}

# 每列口径与来源说明（写入「数据来源」表）
SOURCE_DOC = {
    "D": ("原表「数据」列 J：人均地区生产总值（元/全市）",
          "2017 年原表整列缺失：北京、天津取原表 col K（市辖区，两市不设县，辖区即全市）；河北 11 市取《河北统计年鉴 2018》各市地区生产总值表（表 2207）人均值。",
          "2017 年北京/天津为市辖区口径，其余年份均为全市口径（京、津全域即市区，口径实质一致）。"),
    "E": ("原表「数据」列 H：地区生产总值增长率-全市(%)",
          "2017 年原表整列缺失：北京取原表 col I（市辖区）6.7、天津取 col I 3.6；河北 11 市取《河北统计年鉴 2018》表 2207 增速。石家庄、保定 2009 年原表缺失，公开年鉴未取到全市口径，留空。",
          "增长率按不变价/可比价计算。"),
    "F": ("原表「数据」列 AL：第三产业增加值占 GDP 比重（小数）×100", "保留 2 位小数。", "原表为占比小数，模板要求百分数，已 ×100。"),
    "G": ("原表「数据」列 EE：社会消费品零售总额（万元）全市", "直接取值。", ""),
    "H": ("无来源", "原表该列为空；已检索《河北统计年鉴》《北京统计年鉴》《天津统计年鉴》2022 及各市年鉴公开目录，无“科学研究、技术服务和地质勘查业分市从业人员数”连续表。", "留空。建议查《中国城市统计年鉴》分市“科研、技术服务和地质勘查业从业人员数”。"),
    "I": ("原表「数据」列 AQ（一般公共预算支出中的科学技术支出）÷ 列 AR（一般公共预算支出）×100", "2005–2007 年必须用 AQ（科学技术支出）而非科技支出合计（列 AO）；已抽验 2005 北京 = 5.62%。", ""),
    "J": ("全市全社会用电量（万千瓦时）",
          "① 北京、天津 2008–2019：原表「数据」列 R（全市）；北京 2005–2007、2020–2021：《北京统计年鉴 2022》表 7-15；天津 2020–2021：《天津统计年鉴 2022》表 9-3（电力消耗 亿千瓦时×10000）。"
          "② 河北 11 市：2017–2019 取原表列 R（全市）；2015、2020、2021 取《河北统计年鉴 2022》表 8-9 分市全社会用电量（亿千瓦时×10000）。"
          "原表列 R 在河北 2008–2014、2016 年为市辖区/自行汇总口径（仅为全市约一半，2015 年对比上年鉴可证），不是全社会口径，未采用（原值见「未采用的原表值」表）；河北 2005–2007 无公开分市全社会用电量来源，留空。",
          "天津 2020–2021 来自能源平衡表“电力消耗”，与原表列 R 2015–2019 存在约 5–8% 口径差，跨年比较需注意。"),
    "K": ("原表「数据」列 BR：人工煤气或天然气供气总量（万立方米）市辖区", "直接取值；天津 2020、衡水 2005–2006 原表为空，留空。", "为市辖区口径，与模板示意“人工或天然气供给量”对应。"),
    "L": ("原表「数据」列 AK：第二产业增加值占 GDP 比重（小数）×100", "保留 2 位小数。", ""),
    "M": ("原表「数据」列 N（能源消费总量，万吨标准煤）÷ 当年价 GDP（亿元）",
          "GDP 优先取原表列 F（地区生产总值_当年价格-全市，亿元）；北京 2012 及 2017 年全部城市列 F 缺失，改用列 E（万元）÷10000。", "结果为按当年价 GDP 计算的能耗强度（吨标准煤/万元），不是官方按可比价核算的“万元 GDP 能耗降低率”考核值（如北京 2015 本表 0.2956，官方可比价 0.316），仅作近似代理变量。"),
    "N": ("能源消耗弹性系数 = (能源消费总量_t ÷ 能源消费总量_{t-1} − 1) ÷ (GDP 增长率_t ÷ 100)",
          "能源消费总量取原表列 N；增长率取模板 E 列（含 2017 年补齐值）。2005 年无上年数据，留空。", "保留 2 位小数；分母用模板 E 的不变价增速，属常用近似，仅供参考。"),
    "O": ("原表「数据」列 CM：污水处理率_百分比", "直接取值；承德 2005–2007 原表为空，留空。", ""),
    "P": ("原表「数据」列 CY：建成区绿化覆盖率（%）市辖区",
          "优先取 CY；缺失时用同表列 CZ（建成区绿化覆盖率_百分比）兜底（2020 年全部城市、北京 2015 年取 CZ）。天津 2008 两列均空，留空。", "市辖区口径。"),
    "Q": ("原表「数据」列 DM（公园绿地面积，公顷）÷ 列 U（常住人口，万人）",
          "公顷/万人 = 平方米/人，数值相等。", "市辖区公园绿地 ÷ 全市常住人口，分子分母口径略有差异。"),
    "R": ("工业二氧化硫排放量（吨）",
          "原表「数据」列 CR（全市）；2021 年全缺、天津 2019 缺：北京 2021 《北京统计年鉴 2022》表 7-23（0.1 万吨→1000 吨）；天津 2019/2021 《天津统计年鉴 2022》表 8-16 工业源；河北 11 市 2021 《河北统计年鉴 2022》表 8-18 二氧化硫排放总量。", ""),
    "S": ("PM2.5 年平均浓度（微克/立方米）",
          "北京 2013–2021：《北京统计年鉴 2022》表 7-23；天津 2019–2021：《天津统计年鉴 2022》表 8-14（mg/m³×1000）；河北 11 市 2019–2021：《河北统计年鉴 2021/2022》表 0821/0822。其余年份官方年鉴未发布分市数据，留空。", "北京 2013 年前无官方 PM2.5（2012 年起才按新标准监测）。"),
    "T": ("城镇化率（%）",
          "北京 2005–2021：《北京统计年鉴 2022》表 3-2（城镇人口÷常住人口）；天津 2020–2021：《天津统计年鉴 2022》表 2-8；河北 11 市 2015–2017、2019–2021：《河北统计年鉴 2016/2017/2018/2020/2021/2022》各市人口城乡构成表。2018 年（2019 版年鉴官网图片 404）以及河北、天津更早年份未取到官方分市数据，留空。", ""),
    "U": ("原表「数据」列 U（常住人口，万人）×10000 ÷ 列 CV（行政区域土地面积，平方公里）",
          "2020–2021 年原表土地面积缺失，沿用该市 2019 年面积（行政区划面积未变）。", ""),
    "V": ("发明专利授权量（项）",
          "原表「数据」列 BH（2017–2021 全部城市）；2005–2016 北京：《北京统计年鉴 2022》表 19-1 授权量中“发明”分项。河北 11 市 2005–2016 未获取，留空。", "北京 2005–2016 为年鉴授权总量中的发明专利分项（OCR 校验 a≈b+c+d）。"),
    "W": ("互联网宽带接入用户数（千户）",
          "原表「数据」列 EN（互联网宽带接入用户数-全市）。注意原表列 EM 被错误广播为北京值，未用。原表 EN 单位跨年混用：2005–2011 为“户”，÷1000；2012–2019 为“万户”，×10。剔除明显异常值（天津 2014=1014、2015=1205）。2020–2021 原表值为市辖区或错误数据（天津 0、石家庄 64.1），留空。", ""),
    "X": ("每万人大学生数",
          "北京 2005–2019、2021：《北京统计年鉴 2022》表 20-1 普通本专科在校生数 ÷ 常住人口（万人）；2020 在校生用人工核图校正值 590335。天津 2017–2021：《天津统计年鉴 2022》表 21-4 每万人口高等学校在校学生数。河北 11 市 2017：《河北统计年鉴 2018》表 2266 普通高等学校在校生数 ÷ 常住人口。其余年份国家/省市年鉴未按此口径发布，留空。", ""),
}


def load_external(path):
    ext = {}
    with open(path, encoding="utf-8-sig") as fh:
        for r in csv.DictReader(fh):
            ext[(r["city"], int(r["year"]), r["field"])] = r
    return ext


def num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return v
    s = str(v).strip().replace(",", "")
    try:
        return float(s)
    except ValueError:
        return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--source", required=True)
    ap.add_argument("--external", default="data/external/external_values.csv")
    ap.add_argument("--output", required=True)
    args = ap.parse_args()

    ext = load_external(args.external)
    wb = openpyxl.load_workbook(args.source)

    # ---- 城市表（顺序与省份） ----
    ws_city = wb["城市"]
    cities = []
    for row in ws_city.iter_rows(min_row=2, values_only=True):
        if not row or not row[2]:
            continue
        code, prov, city = row[0], row[1], row[2]
        cities.append((str(prov), str(city)))
    seen, ordered = set(), []
    for prov, city in cities:
        if city not in seen:
            seen.add(city); ordered.append((prov, city))
    for city in ("北京市", "天津市") + tuple(HEBEI_ORDER):
        if city not in seen:
            prov = "北京市" if city == "北京市" else ("天津市" if city == "天津市" else PROVINCE_DEFAULT)
            seen.add(city)
            if city in MUNICIPALITIES:
                ordered.insert(0, (prov, city))
            else:
                ordered.append((prov, city))
    order_key = {c: i for i, c in enumerate(("北京市", "天津市") + tuple(HEBEI_ORDER))}
    ordered.sort(key=lambda t: order_key.get(t[1], 99))

    # ---- 数据表 ----
    ws_data = wb["数据"]
    data = {}
    for row in ws_data.iter_rows(min_row=3, max_row=275, values_only=True):
        if row and row[2] and row[3] is not None:
            y = num(row[3])
            if y is not None:
                data[(str(row[2]).strip(), int(y))] = row

    def dval(city, year, idx):
        r = data.get((city, year))
        return num(r[idx]) if r else None

    used_external = []          # 实际用到的外部记录
    unused_original = []        # 原表有值但未采用
    gaps = []                   # (city, year, col, indicator, reason)

    ws_t = wb["模板"]
    headers = [ws_t.cell(1, c).value for c in range(1, 25)]
    assert headers[0] == "省份" and "大学生" in headers[23], headers

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def put(city, year, col_letter, value, decimals):
        col = openpyxl.utils.column_index_from_string(col_letter)
        cell = ws_t.cell(row_idx, col)
        if value is None:
            return False
        v = round(float(value), decimals) if decimals else round(float(value))
        cell.value = int(v) if decimals == 0 else v
        return True

    def ext_get(city, year, field):
        rec = ext.get((city, year, field))
        if rec is None:
            return None
        try:
            float(rec["value"])
        except (TypeError, ValueError):
            return None
        return rec

    row_idx = 1
    for prov, city in ordered:
        for year in range(2005, 2022):
            row_idx += 1
            ws_t.cell(row_idx, 1, prov)
            ws_t.cell(row_idx, 2, city)
            ws_t.cell(row_idx, 3, year)
            is_heb = city in HEBEI_ORDER

            # D 人均GDP
            v = dval(city, year, 9)
            if v is None and year == 2017:
                if city in MUNICIPALITIES:
                    v = dval(city, year, 10)
                else:
                    rec = ext_get(city, year, "gdp_per_capita")
                    if rec: v = float(rec["value"]); used_external.append(("D", city, year, "gdp_per_capita", rec))
            if not put(city, year, "D", v, 0):
                gaps.append((city, year, "D", "人均GDP", "原表与外部来源均无值"))

            # E GDP增长率
            v = dval(city, year, 7)
            if v is None and year == 2017:
                if city in MUNICIPALITIES:
                    v = dval(city, year, 8)
                else:
                    rec = ext_get(city, year, "gdp_growth")
                    if rec: v = float(rec["value"]); used_external.append(("E", city, year, "gdp_growth", rec))
            if not put(city, year, "E", v, 1):
                gaps.append((city, year, "E", "GDP增长率", "原表该市 2009 年全市增速缺失；年鉴未取到全市口径（原表 col I 市辖区值未混用）"))

            # F/L 占比
            v37 = dval(city, year, 37)
            put(city, year, "F", None if v37 is None else v37 * 100, 2)
            v36 = dval(city, year, 36)
            put(city, year, "L", None if v36 is None else v36 * 100, 2)

            # G 社零
            put(city, year, "G", dval(city, year, 134), 0)

            # H 科研人员：无来源
            gaps.append((city, year, "H", "科研、技术服务和地质勘查业从业人员数", "原表为空；公开省市年鉴无分市该行业从业人员数，建议查《中国城市统计年鉴》"))

            # I 科技支出占比
            a, b = dval(city, year, 42), dval(city, year, 43)
            if a is not None and b:
                put(city, year, "I", a / b * 100, 2)
            else:
                gaps.append((city, year, "I", "科技支出占比", "原表科技支出或一般公共预算支出缺失"))

            # J 全社会用电量
            v = None
            if is_heb:
                rec = ext_get(city, year, "electricity_10k_kwh") or (ext_get(city, year, "electricity_check") if year == 2015 else None)
                if rec:
                    v = float(rec["value"]); used_external.append(("J", city, year, "electricity_10k_kwh" if year != 2015 else "electricity_check", rec))
                elif year in (2017, 2018, 2019):
                    v = dval(city, year, 17)
                else:
                    raw = dval(city, year, 17)
                    if raw:
                        unused_original.append((city, year, "J", "全社会用电量（万千瓦时）", raw,
                                                "原表列 R 为市辖区/自行汇总口径（约为全市一半），非全社会用电量"))
            else:
                rec = ext_get(city, year, "electricity_10k_kwh")
                if rec:
                    v = float(rec["value"]); used_external.append(("J", city, year, "electricity_10k_kwh", rec))
                else:
                    v = dval(city, year, 17)
            if not put(city, year, "J", v, 0):
                reasons = {
                    ("石家庄市", 2016): "原表 2016 年全市全社会用电量缺失，年鉴无 2016 分市全社会用电量",
                }
                gaps.append((city, year, "J", "全社会用电量",
                             reasons.get((city, year), "原表缺失且年鉴 2022 仅公布 2015/2020/2021 分市全社会用电量；2005–2007 无公开分市来源")))

            # K 天然气
            v = dval(city, year, 69)
            if not put(city, year, "K", v, 0):
                gaps.append((city, year, "K", "人工或天然气供给量", "原表缺失；年鉴无对应分市供气量"))

            # M 万元GDP能耗
            e = dval(city, year, 13)
            gdp = dval(city, year, 5)
            if gdp is None:
                g4 = dval(city, year, 4)
                gdp = None if g4 is None else g4 / 10000.0
            if e is not None and gdp:
                put(city, year, "M", e / gdp, 4)
            else:
                gaps.append((city, year, "M", "万元GDP能耗", "能源消费总量或 GDP 缺失"))

            # N 能源消耗弹性系数
            if year == 2005:
                gaps.append((city, year, "N", "能源消耗弹性系数", "基期年（2005）无上年能源消费量，无法计算"))
            else:
                e0 = dval(city, year - 1, 13)
                r = dval(city, year, 7)
                if r is None and year == 2017:
                    if city in MUNICIPALITIES:
                        r = dval(city, year, 8)
                    else:
                        rec = ext_get(city, year, "gdp_growth")
                        if rec: r = float(rec["value"])
                if e and e0 and r:
                    put(city, year, "N", (e / e0 - 1) / (r / 100.0), 2)
                else:
                    gaps.append((city, year, "N", "能源消耗弹性系数", "上年/当年能源消费总量或 GDP 增长率缺失"))

            # O 污水处理率
            v = dval(city, year, 90)
            if not put(city, year, "O", v, 2):
                gaps.append((city, year, "O", "城市污水处理率", "原表缺失"))

            # P 绿化覆盖率
            v = dval(city, year, 102)
            if v is None:
                v = dval(city, year, 103)
            if not put(city, year, "P", v, 2):
                gaps.append((city, year, "P", "建成区绿化覆盖率", "原表两列绿化覆盖率均缺失"))

            # Q 人均公园绿地面积
            a, b = dval(city, year, 116), dval(city, year, 20)
            if a is not None and b:
                put(city, year, "Q", a / b, 2)
            else:
                gaps.append((city, year, "Q", "人均公园绿地面积", "原表公园绿地面积或常住人口缺失"))

            # R 工业SO2
            v = dval(city, year, 95)
            if v is None:
                rec = ext_get(city, year, "so2_tons")
                if rec:
                    v = float(rec["value"]); used_external.append(("R", city, year, "so2_tons", rec))
                elif city == "北京市" and year == 2021:
                    v = 1000.0  # 《北京统计年鉴2022》表7-23：2021 二氧化硫排放量 0.1 万吨
            if not put(city, year, "R", v, 1):
                gaps.append((city, year, "R", "工业二氧化硫排放量", "原表与外部来源均无值"))

            # S PM2.5
            rec = ext_get(city, year, "pm25_ugm3")
            v = float(rec["value"]) if rec else None
            if rec: used_external.append(("S", city, year, "pm25_ugm3", rec))
            if not put(city, year, "S", v, 1):
                gaps.append((city, year, "S", "PM2.5年平均浓度", "官方分市 PM2.5 年均浓度最早自 2013 年（北京）/2019 年（津冀年鉴）起公布，此前无官方数据"))

            # T 城镇化率
            rec = ext_get(city, year, "urbanization_rate")
            v = float(rec["value"]) if rec else None
            if rec: used_external.append(("T", city, year, "urbanization_rate", rec))
            if not put(city, year, "T", v, 2):
                if city in ("北京市", "天津市"):
                    gaps.append((city, year, "T", "城镇化率", "仅取到 2020–2021 天津年鉴分市数据，早年天津版年鉴未在线/未取到"))
                else:
                    gaps.append((city, year, "T", "城镇化率", "河北 2015 年前分市城乡构成未取到；2018 年（2019 版年鉴）官网图片 404"))

            # U 人口密度
            pop = dval(city, year, 20)
            land = dval(city, year, 99)
            if land is None and year >= 2020:
                land = dval(city, 2019, 99)
            if pop and land:
                put(city, year, "U", pop * 10000.0 / land, 1)
            else:
                gaps.append((city, year, "U", "人口密度", "常住人口或土地面积缺失"))

            # V 发明专利授权量
            v = dval(city, year, 59)
            if v is None:
                rec = ext_get(city, year, "invention_grants")
                if rec:
                    v = float(rec["value"]); used_external.append(("V", city, year, "invention_grants", rec))
            if not put(city, year, "V", v, 0):
                gaps.append((city, year, "V", "发明专利授权量", "原表 2005–2016 年河北 11 市为空；公开年鉴需逐年 11 市逐一 OCR，本次未取到"))

            # W 互联网宽带用户数
            raw = dval(city, year, 143)
            v = None
            if raw is not None and 2005 <= year <= 2019:
                if city == "天津市" and year in (2014, 2015):
                    unused_original.append((city, year, "W", "互联网宽带用户数（千户）", raw,
                                            f"原表 {year} 年值 {raw:g} 万户，为相邻年份的 4–5 倍，明显异常，未采用"))
                else:
                    v = raw / 1000.0 if year <= 2011 else raw * 10.0
            if not put(city, year, "W", v, 1):
                if year >= 2020:
                    gaps.append((city, year, "W", "互联网宽带接入用户数", "原表 2020–2021 缺失/异常（为市辖区或错误值），未取到全市口径官方数据"))
                else:
                    gaps.append((city, year, "W", "互联网宽带接入用户数", "原表缺失"))

            # X 每万人大学生数
            rec = ext_get(city, year, "college_per_10k")
            v = float(rec["value"]) if rec else None
            if rec: used_external.append(("X", city, year, "college_per_10k", rec))
            if not put(city, year, "X", v, 1):
                gaps.append((city, year, "X", "每万人大学生数", "官方年鉴未按“普通本专科在校生÷常住人口/每万人”口径发布该市该年数据"))

    # 模板数字格式与列宽（仅正文区，表头原样保留）
    widths = {"A": 8, "B": 10, "C": 7}
    for c in range(4, 25):
        widths[get_column_letter(c)] = 12
    for L, w in widths.items():
        ws_t.column_dimensions[L].width = w
    for r in range(2, row_idx + 1):
        for c in range(1, 25):
            cell = ws_t.cell(r, c)
            L = get_column_letter(c)
            cell.border = border
            if L in COLS:
                cell.number_format = COLS[L][1]
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_t.freeze_panes = "D2"
    ws_t.auto_filter.ref = f"A1:X{row_idx}"

    # ---------------- 数据来源表 ----------------
    def style_new(ws, widths_map, header_row=1):
        fill = PatternFill("solid", fgColor="D9E1F2")
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(header_row, c)
            cell.font = Font(bold=True)
            cell.fill = fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for L, w in widths_map.items():
            ws.column_dimensions[L].width = w
        ws.freeze_panes = ws.cell(header_row + 1, 1).coordinate
        for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, max_col=ws.max_column):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = border

    ws_src = wb.create_sheet("数据来源")
    ws_src.append(["模板列", "模板表头（原文）", "字段", "取值/计算公式", "数据来源（表 / 列 / 链接）", "口径与备注"])
    for L in [chr(ord("A") + i) for i in range(24)]:
        if L == "A":
            ws_src.append(["A", headers[0], "省份", "原表「城市」表 → 省份", "用户上传工作簿「城市」表（市级行政代码 110000–131100）", ""])
        elif L == "B":
            ws_src.append(["B", headers[1], "城市", "原表「城市」表 → 城市", "用户上传工作簿「城市」表", "共 13 市 × 2005–2021 = 221 行"])
        elif L == "C":
            ws_src.append(["C", headers[2], "年份", "2005–2021", "用户上传工作簿「城市」表 / 「数据」表年份列", "每城 17 行，城市为外层排序"])
        elif L in COLS:
            calc, src, note = SOURCE_DOC[L]
            ws_src.append([L, headers[ord(L) - 65], COLS[L][0], calc, src, note])
    style_new(ws_src, {"A": 7, "B": 26, "C": 16, "D": 40, "E": 60, "F": 45})
    # 官方年鉴在线入口（可点击）
    ws_src.append([])
    ws_src.append(["官方年鉴入口", "名称", "覆盖年份", "在线目录链接（可点击）", "说明", ""])
    entries = [
        ("河北统计年鉴 2018", "2017 年数据（GDP、人均、增速、城镇化、在校生、专利）", "https://tjj.hebei.gov.cn/res/nj2018/zk/indexch.htm"),
        ("河北统计年鉴 2016 / 2017", "2015、2016 年城镇化率", "https://tjj.hebei.gov.cn/res/nj2016/zk/indexch.htm"),
        ("河北统计年鉴 2020 / 2021 / 2022", "2019–2021 年城镇化率、用电量、PM2.5、SO2、专利", "https://tjj.hebei.gov.cn/hetj/tjnj/2022/zk/indexch.htm"),
        ("北京统计年鉴 2022", "2005–2021 年用电量、PM2.5、SO2、能耗、专利、在校生、城镇化率", "https://nj.tjj.beijing.gov.cn/nj/main/2022-tjnj/zk/indexch.htm"),
        ("天津统计年鉴 2022", "用电量、PM2.5、工业源 SO2、专利、每万人在校生、城镇化率", "https://stats.tj.gov.cn/nianjian/2022nj/zk/indexch.htm"),
    ]
    for name, cover, url in entries:
        ws_src.append(["官方年鉴入口", name, cover, url, "逐格来源表号与链接见「外部数据明细」", ""])
        r = ws_src.max_row
        c = ws_src.cell(r, 4)
        c.hyperlink = url
        c.font = Font(color="0563C1", underline="single")
        for cc in range(1, 7):
            ws_src.cell(r, cc).alignment = Alignment(vertical="top", wrap_text=True)
            ws_src.cell(r, cc).border = border

    # ---------------- 外部数据明细表 ----------------
    ws_ext = wb.create_sheet("外部数据明细")
    ws_ext.append(["模板列", "指标", "城市", "年份", "数值", "来源名称/表号", "来源链接（可点击）"])
    for L, city, year, field, rec in used_external:
        ws_ext.append([L, COLS[L][0], city, year, float(rec["value"]), rec.get("note", ""), rec.get("source_url", "")])
        c = ws_ext.cell(ws_ext.max_row, 7)
        c.hyperlink = rec.get("source_url", "")
        c.font = Font(color="0563C1", underline="single")
    style_new(ws_ext, {"A": 7, "B": 20, "C": 10, "D": 8, "E": 12, "F": 46, "G": 60})
    for r in range(2, ws_ext.max_row + 1):
        ws_ext.cell(r, 5).number_format = "General"

    # ---------------- 缺失说明 ----------------
    ws_gap = wb.create_sheet("缺失说明")
    ws_gap.append(["城市", "年份", "模板列", "指标", "缺失原因 / 建议来源"])
    for g in gaps:
        ws_gap.append(list(g))
    style_new(ws_gap, {"A": 10, "B": 8, "C": 7, "D": 24, "E": 70})

    # ---------------- 未采用的原表值 ----------------
    ws_un = wb.create_sheet("未采用的原表值")
    ws_un.append(["城市", "年份", "模板列", "指标", "原表值", "未采用原因"])
    for g in unused_original:
        ws_un.append(list(g))
    style_new(ws_un, {"A": 10, "B": 8, "C": 7, "D": 26, "E": 14, "F": 60})
    for r in range(2, ws_un.max_row + 1):
        ws_un.cell(r, 5).number_format = "#,##0"

    # 汇总统计
    filled = sum(1 for r in range(2, row_idx + 1) for c in range(4, 25) if ws_t.cell(r, c).value not in (None, ""))
    total = (row_idx - 1) * 21
    missing = total - filled
    print(f"rows={row_idx-1} cells={total} filled={filled} ({filled/total*100:.1f}%) missing={missing}")
    print(f"used_external={len(used_external)} gaps={len(gaps)} unused_original={len(unused_original)}")

    wb.active = wb.sheetnames.index("模板")
    wb.save(args.output)
    print("saved ->", args.output)


if __name__ == "__main__":
    main()
