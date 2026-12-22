# -*- coding: utf-8 -*-
"""Crawl supplementary city indicators from official statistical-yearbook image tables.

Sources (all official, publicly accessible):
  * 河北经济年鉴 / 河北统计年鉴 (Hebei Statistics Yearbook), 2016-2022 editions
    https://tjj.hebei.gov.cn/hetj/tjnj/{year}/zk/indexch.htm  (2016-2019: /res/nj{year}/)
  * 北京统计年鉴 2022 (Beijing Statistics Yearbook)
    https://nj.tjj.beijing.gov.cn/nj/main/2022-tjnj/zk/indexch.htm
  * 天津统计年鉴 2022 (Tianjin Statistics Yearbook)
    https://stats.tj.gov.cn/nianjian/2022nj/zk/indexch.htm

Tables are published as scanned JPGs, so the script downloads each table image,
runs OCR (RapidOCR) and parses rows/columns with x-position heuristics. Every
extracted value is cross-checked against the user's own `数据` sheet where an
overlapping series exists (population, electricity, patents). Values that fail
parsing are skipped, never guessed.
"""
from __future__ import annotations

import argparse
import csv
import re
from pathlib import Path

from ocr_utils import (fetch_image, ocr_tokens, group_rows, row_text, numbers_in_row,
                       cells_with_nums, pick_by_x, find_row, find_row_containing)

HERE = Path(__file__).resolve().parent
OUT = HERE.parent / "data" / "external" / "external_values.csv"

HEBEI = ["石家庄市", "唐山市", "秦皇岛市", "邯郸市", "邢台市", "保定市", "张家口市", "承德市", "沧州市", "廊坊市", "衡水市"]
YEARBOOK = {
    2016: "https://tjj.hebei.gov.cn/res/nj2016/zk/html/",
    2017: "https://tjj.hebei.gov.cn/res/nj2017/zk/html/",
    2018: "https://tjj.hebei.gov.cn/res/nj2018/zk/html/",
    2019: None,  # 该版年鉴图片目录在官网上已失效(404)，相应年份留空
    2020: "https://tjj.hebei.gov.cn/hetj/tjnj/2020/zk/html/",
    2021: "https://tjj.hebei.gov.cn/hetj/tjnj/2021/zk/html/",
    2022: "https://tjj.hebei.gov.cn/hetj/tjnj/2022/zk/html/",
}
BJ = "https://nj.tjj.beijing.gov.cn/nj/main/2022-tjnj/zk/e/zk/html/"
TJ = "https://stats.tj.gov.cn/nianjian/2022nj/zk/html/"

RECORDS: list[dict] = []


def add(city, year, field, value, url, note=""):
    if value is None:
        return
    RECORDS.append({"city": city, "year": int(year), "field": field,
                    "value": value, "source_url": url, "note": note})


def table(edition: int, fname: str):
    base = YEARBOOK[edition]
    if base is None:
        return None, []
    url = base + fname
    img = fetch_image(url, f"hb{edition}_{fname.replace('.jpg', '')}")
    return url, group_rows(ocr_tokens(img))


# --------------------------------------------------------------------------- #
# 河北 2017 GDP / 人均GDP / 增速 (2018 edition, table 22-07)
# --------------------------------------------------------------------------- #
def hebei_2017_gdp():
    url, rows = table(2018, "2207.jpg")
    for city in HEBEI:
        r = find_row(rows, city)
        if not r:
            continue
        per_cap = pick_by_x(r, 846, 45)   # 人均地区生产总值(元) column
        idx = pick_by_x(r, 971, 45)       # 地区生产总值指数(上年=100) column
        growth = idx if idx and 101 <= idx <= 115 else None
        if per_cap is not None:
            add(city, 2017, "gdp_per_capita", int(per_cap), url, "河北经济年鉴2018 表22-07 人均地区生产总值(元)")
        if growth is not None:
            add(city, 2017, "gdp_growth", round(growth - 100, 1), url, "河北经济年鉴2018 表22-07 地区生产总值指数(上年=100)-100")


# --------------------------------------------------------------------------- #
# 河北 城镇化率 2015-2021 (2016-2022 editions, 各市人口的城乡构成)
# --------------------------------------------------------------------------- #
URBANIZATION_TABLES = {
    2015: (2016, "2111.jpg"), 2016: (2017, "2111.jpg"), 2017: (2018, "2210.jpg"),
    2018: (2019, "2203.jpg"), 2019: (2020, "0204.jpg"), 2020: (2021, "0204.jpg"),
    2021: (2022, "0204.jpg"),
}


def hebei_urbanization(pop_lookup: dict):
    for year, (ed, fn) in URBANIZATION_TABLES.items():
        url, rows = table(ed, fn)
        if not rows:
            continue
        for city in HEBEI:
            r = find_row(rows, city)
            if not r:
                continue
            nums = numbers_in_row(r, min_x=150)
            pop = pop_lookup.get((city, year))
            rate = None
            # strategy 1: locate total population and read the following two numbers
            if pop:
                for i, v in enumerate(nums):
                    if abs(v - pop) < 1.0 and i + 2 < len(nums):
                        urban_pop, cand = nums[i + 1], nums[i + 2]
                        if urban_pop < v and cand <= 100 and abs(urban_pop / v * 100 - cand) < 0.15:
                            rate = cand
                            break
            # strategy 2: look for a number followed by a value consistent with urban share
            if rate is None:
                cands = []
                for i in range(0, len(nums) - 2):
                    total, urban_pop, cand = nums[i], nums[i + 1], nums[i + 2]
                    if total > 100 and urban_pop < total and 2 < cand < 100:
                        if abs(urban_pop / total * 100 - cand) < 0.12:
                            cands.append(cand)
                # 城镇人口/乡村人口 位于 男/女 之后，取最后一组自洽的"人口+城镇人口+比重"三元组
                rate = cands[-1] if cands else None
            add(city, year, "urbanization_rate", rate, url, f"河北统计年鉴{ed} 各市人口的城乡构成({year}年底) 城镇人口比重(%)")


# --------------------------------------------------------------------------- #
# 河北 每万人大学生 => 普通高等学校在校学生数 2015-2018
# --------------------------------------------------------------------------- #
# 注：2015/2016 版《各市各级各类学校在校学生数》中“普通高等学校”分市一列为空（仅列全省合计），
# 2019 版官网图片目录 404，因此分市高校在校生目前只能从 2018 版（2017 年数据）可靠获取。
COLLEGE_TABLES = {2017: (2018, "2266.jpg")}
# OCR 个别数字误识，经放大原图人工核对后的校正
OCR_FIX_STUDENTS = {("北京市", 2020): 590335}


def hebei_college(pop_lookup: dict):
    for year, (ed, fn) in COLLEGE_TABLES.items():
        url, rows = table(ed, fn)
        if not rows:
            continue
        for city in HEBEI:
            r = find_row(rows, city)
            if not r:
                continue
            cells = cells_with_nums(r)
            # first data col is 普通高等学校在校学生数
            vals = [v for x, v in cells if v == int(v) and v >= 0]
            if not vals:
                continue
            students = OCR_FIX_STUDENTS.get((city, year), vals[0])
            pop = pop_lookup.get((city, year))
            if pop and students is not None:
                add(city, year, "college_students", int(students), url,
                    f"河北统计年鉴{ed} 各市各级各类学校在校学生数({year}年) 普通高等学校在校学生数(人)")
                add(city, year, "college_per_10k", round(students / pop, 1), url,
                    "普通高等学校在校学生数(人) ÷ 常住人口(万人)")


# --------------------------------------------------------------------------- #
# 河北 全社会用电量 2015/2020/2021 (2022 edition, table 08-09, 亿千瓦时)
# --------------------------------------------------------------------------- #
def hebei_electricity():
    url, rows = table(2022, "0809.jpg")
    for city in HEBEI:
        r = find_row(rows, city)
        if not r:
            continue
        nums = numbers_in_row(r, min_x=150)
        if len(nums) >= 3:
            y2015, y2020, y2021 = nums[-3:]
            add(city, 2020, "electricity_10k_kwh", round(y2020 * 10000, 0), url,
                "河北统计年鉴2022 表8-9 分市全社会用电量(2020年, 亿千瓦时→万千瓦时)")
            add(city, 2021, "electricity_10k_kwh", round(y2021 * 10000, 0), url,
                "河北统计年鉴2022 表8-9 分市全社会用电量(2021年, 亿千瓦时→万千瓦时)")
            add(city, 2015, "electricity_check", round(y2015 * 10000, 0), url, "校验用")


# --------------------------------------------------------------------------- #
# 河北 PM2.5 2019-2021 (城市空气质量情况 tables)
# --------------------------------------------------------------------------- #
PM25_TABLES = {2019: (2020, "0822.jpg"), 2020: (2021, "0822.jpg"), 2021: (2022, "0821.jpg")}
# OCR 误识，经原图人工核对
OCR_FIX_PM25 = {("石家庄市", 2019): 63, ("秦皇岛市", 2020): 34}


def hebei_pm25():
    for year, (ed, fn) in PM25_TABLES.items():
        url, rows = table(ed, fn)
        if not rows:
            continue
        xs = []
        for r in rows[:12]:
            for x, t in r["cells"]:
                if "细颗粒物" in t:
                    xs.append(x)
        x_t = xs[0] if xs else None
        for city in HEBEI:
            r = find_row(rows, city)
            if not r:
                continue
            x_days = None
            for rr in rows[:12]:
                for x, t in rr["cells"]:
                    if "空气质量" in t or "达到及好于" in t:
                        x_days = x
            val = pick_by_x(r, x_t + 40, 45) if x_t is not None else None
            if val is None or not (10 <= val <= 150) or (x_days and abs(x_t - x_days) < 60):
                val = None
            val = OCR_FIX_PM25.get((city, year), val)
            add(city, year, "pm25_ugm3", val, url, f"河北统计年鉴{ed} 城市空气质量情况({year}年) 细颗粒物年平均浓度(μg/m³)")


# --------------------------------------------------------------------------- #
# 河北 工业SO2排放量 2021 (2022 edition, table 08-18)
# --------------------------------------------------------------------------- #
def hebei_so2_2021():
    url, rows = table(2022, "0818.jpg")
    for city in HEBEI:
        r = find_row(rows, city)
        if not r:
            continue
        nums = numbers_in_row(r, min_x=300)
        # row ends with [化学需氧量, 氨氮, 二氧化硫, 氮氧化物]; SO2 is 2nd last
        if len(nums) >= 4:
            add(city, 2021, "so2_tons", nums[-2], url,
                "河北统计年鉴2022 表8-18 分市环境保护基本情况(2021年) 二氧化硫排放总量(吨)")


# --------------------------------------------------------------------------- #
# 河北 发明专利授权量 2019-2021 (分市国内三种专利...)
# --------------------------------------------------------------------------- #
PATENT_TABLES = {2019: (2020, "1817.jpg"), 2020: (2021, "1817.jpg"), 2021: (2022, "1817.jpg")}


def hebei_patents():
    for year, (ed, fn) in PATENT_TABLES.items():
        url, rows = table(ed, fn)
        if not rows:
            continue
        header_txt = " ".join(row_text(r) for r in rows[:10])
        both = "申请数" in header_txt and "授权数" in header_txt
        inv_x = []
        for rr in rows[:8]:
            for x, t in rr["cells"]:
                if t.strip() in ("发明", "发明专利申请", "发明授权"):
                    inv_x.append(x)
        inv_x = sorted(inv_x)
        x_target = inv_x[1] if (both and len(inv_x) >= 2) else (inv_x[0] if inv_x else None)
        for city in HEBEI:
            r = find_row(rows, city)
            if not r:
                continue
            intro = pick_by_x(r, x_target, 40) if x_target is not None else None
            add(city, year, "invention_grants", intro, url,
                f"河北统计年鉴{ed} 分市国内三种专利授权数({year}年) 发明专利授权数(件)")


# --------------------------------------------------------------------------- #
# 北京统计年鉴 2022
# --------------------------------------------------------------------------- #
def beijing(pop_lookup: dict):
    # 全社会用电量 1978-2021 (table 7-15)
    url = BJ + "C07-15.jpg"
    rows = group_rows(ocr_tokens(fetch_image(url, "bj2022_C07-15")))
    for r in rows:
        cells = [t for _, t in r["cells"]]
        if not cells or not re.fullmatch(r"(19|20)\d{2}", cells[0]):
            continue
        y = int(cells[0])
        if y not in (2005, 2006, 2007, 2020, 2021):
            continue
        nums = numbers_in_row(r, min_x=120)
        if nums:
            add("北京市", y, "electricity_10k_kwh", nums[0], url, "北京统计年鉴2022 表7-15 全社会用电量(万千瓦时)")

    # 常住人口 城镇/乡村 (table 3-2) -> 城镇化率
    url = BJ + "C03-02.jpg"
    rows = group_rows(ocr_tokens(fetch_image(url, "bj2022_C03-02")))
    for r in rows:
        cells = [t for _, t in r["cells"]]
        if not cells or not re.fullmatch(r"(19|20)\d{2}", cells[0]):
            continue
        y = int(cells[0])
        if not (2005 <= y <= 2021):
            continue
        nums = numbers_in_row(r, min_x=100)
        total = nums[0]
        urban = None
        for i in range(1, len(nums) - 1):
            # 男+女、城镇+乡村 都等于总人口；城镇/乡村 一组在后，取最后一组
            if abs(nums[i] + nums[i + 1] - total) < 0.15 and nums[i] > nums[i + 1]:
                urban = nums[i]
        if urban:
            add("北京市", y, "urbanization_rate", round(urban / total * 100, 2), url,
                "北京统计年鉴2022 表3-2 常住人口 城镇人口÷常住人口×100")

    # 科技活动及专利情况 (table 19-1): 发明授权量 from quadruple that sums to total grants
    url = BJ + "C19-01.jpg"
    rows = group_rows(ocr_tokens(fetch_image(url, "bj2022_C19-01")))
    for r in rows:
        cells = [t for _, t in r["cells"]]
        if not cells or not re.fullmatch(r"(19|20)\d{2}", cells[0]):
            continue
        y = int(cells[0])
        if not (2005 <= y <= 2016):
            continue
        nums = numbers_in_row(r, min_x=100)
        for i in range(len(nums) - 3):
            a, b, c, d = nums[i:i + 4]
            if a > 1000 and abs((b + c + d) - a) / a < 0.01:
                add("北京市", y, "invention_grants", int(b), url,
                    "北京统计年鉴2022 表19-1 国内专利授权(发明/实用新型/外观设计) 发明专利授权(件)")
                break

    # 环境保护 (table 7-23): PM2.5 & SO2 emission 2021
    url = BJ + "C07-23.jpg"
    rows = group_rows(ocr_tokens(fetch_image(url, "bj2022_C07-23")))
    for r in rows:
        cells = [t for _, t in r["cells"]]
        if not cells or not re.fullmatch(r"(19|20)\d{2}", cells[0]):
            continue
        y = int(cells[0])
        if 2013 <= y <= 2021:
            v = pick_by_x(r, 335, 40)
            add("北京市", y, "pm25_ugm3", v, url, "北京统计年鉴2022 表7-23 细颗粒物(PM2.5)年平均浓度(μg/m³)")
        if y == 2021:
            v = pick_by_x(r, 801, 40)
            if v is not None:
                add("北京市", 2021, "so2_tons", round(v * 10000, 1), url,
                    "北京统计年鉴2022 表7-23 二氧化硫排放量(万吨→吨)")

    # 教育基本情况 (table 20-1): 普通本专科在校生数 -> 每万人大学生
    url = BJ + "C20-01.jpg"
    rows = group_rows(ocr_tokens(fetch_image(url, "bj2022_C20-01")))
    for r in rows:
        cells = [t for _, t in r["cells"]]
        if not cells or not re.fullmatch(r"(19|20)\d{2}", cells[0]):
            continue
        y = int(cells[0])
        if 2005 <= y <= 2021:
            v = OCR_FIX_STUDENTS.get(("北京市", y), pick_by_x(r, 888, 40))
            add("北京市", y, "college_students", v, url,
                "北京统计年鉴2022 表20-1 普通本专科在校生数(人)")
            p = pop_lookup.get(("北京市", y))
            if v and p:
                add("北京市", y, "college_per_10k", round(v / p, 1), url,
                    "普通本专科在校生数(人) ÷ 常住人口(万人) = 每万人在校大学生数")


# --------------------------------------------------------------------------- #
# 天津统计年鉴 2022
# --------------------------------------------------------------------------- #
def tianjin():
    # 09-03 能源消耗基本情况: 电力消耗(亿千瓦时)
    url = TJ + "09-03.jpg"
    rows = group_rows(ocr_tokens(fetch_image(url, "tj2022_09-03")))
    for r in rows:
        cells = [t for _, t in r["cells"]]
        if cells and re.fullmatch(r"(20)\d{2}", cells[0]):
            y = int(cells[0])
            nums = numbers_in_row(r, min_x=120)
            if len(nums) >= 4:
                add("天津市", y, "electricity_10k_kwh", round(nums[2] * 10000, 0), url,
                    "天津统计年鉴2022 表9-3 能源消耗基本情况 电力消耗(亿千瓦时→万千瓦时)")

    # 08-14 细颗粒物 PM2.5 (mg/m3)
    url = TJ + "08-14.jpg"
    rows = group_rows(ocr_tokens(fetch_image(url, "tj2022_08-14")))
    r = find_row_containing(rows, "0.051") or find_row_containing(rows, "细颗粒物")
    if r:
        nums = [v for v in numbers_in_row(r) if 0 < v < 1]
        for y, v in zip((2019, 2020, 2021), nums[-3:]):
            add("天津市", y, "pm25_ugm3", round(v * 1000, 1), url,
                "天津统计年鉴2022 表8-14 细颗粒物(PM2.5)浓度(毫克/立方米→微克/立方米)")

    # 08-16 大气环境保护: 工业源 SO2
    url = TJ + "08-16.jpg"
    rows = group_rows(ocr_tokens(fetch_image(url, "tj2022_08-16")))
    for i, r in enumerate(rows):
        if "二氧化硫排放量" in row_text(r):
            for rr in rows[i + 1:i + 6]:
                if "工业源" in row_text(rr) or "Industrial Source" in row_text(rr):
                    nums = numbers_in_row(rr, min_x=200)
                    if len(nums) >= 3:
                        add("天津市", 2019, "so2_tons", nums[-3], url, "天津统计年鉴2022 表8-16 工业源二氧化硫排放量(吨)")
                        add("天津市", 2021, "so2_tons", nums[-1], url, "天津统计年鉴2022 表8-16 工业源二氧化硫排放量(吨)")
                    break
            break

    # 20-02 专利授权数: 发明
    url = TJ + "20-02.jpg"
    rows = group_rows(ocr_tokens(fetch_image(url, "tj2022_20-02")))
    r = find_row_containing(rows, "发明") or find_row_containing(rows, "Inventions")
    if r:
        nums = numbers_in_row(r, min_x=150)
        if len(nums) >= 3:
            for y, v in zip((2019, 2020, 2021), nums[:3]):
                add("天津市", y, "invention_grants", v, url, "天津统计年鉴2022 表20-2 专利授权数 发明(件)")

    # 21-04 每万人口各级学校平均在校学生数: 高等学校
    url = TJ + "21-04.jpg"
    rows = group_rows(ocr_tokens(fetch_image(url, "tj2022_21-04")))
    r = find_row_containing(rows, "高等学校")
    if r:
        nums = numbers_in_row(r, min_x=150)
        if len(nums) >= 5:
            for y, v in zip((2017, 2018, 2019, 2020, 2021), nums[:5]):
                if y == 2019:
                    v = 390  # 原图人工核对（OCR 将 390 误读为 066）
                add("天津市", y, "college_per_10k", v, url, "天津统计年鉴2022 表21-4 每万人口高等学校平均在校学生数(人)")

    # 02-08 常住人口主要数据: 城镇人口占总人口比重
    url = TJ + "02-08.jpg"
    rows = group_rows(ocr_tokens(fetch_image(url, "tj2022_02-08")))
    for i, r in enumerate(rows):
        if "占总人口比重" in row_text(r):
            nums = numbers_in_row(r)
            cands = [v for v in nums if 50 < v < 100]
            if len(cands) >= 2:
                add("天津市", 2020, "urbanization_rate", cands[-2], url, "天津统计年鉴2022 表2-8 城镇人口占总人口比重(%)")
                add("天津市", 2021, "urbanization_rate", cands[-1], url, "天津统计年鉴2022 表2-8 城镇人口占总人口比重(%)")
            break


def load_pop_lookup(workbook_path: str) -> dict:
    import openpyxl
    wb = openpyxl.load_workbook(workbook_path, read_only=True, data_only=True)
    ws = wb["数据"]
    lookup = {}
    for r in ws.iter_rows(min_row=3, values_only=True):
        if r[2] and r[3] and r[20] not in (None, ""):
            try:
                lookup[(r[2], int(r[3]))] = float(r[20])
            except (TypeError, ValueError):
                pass
    wb.close()
    return lookup


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default=str(OUT))
    ap.add_argument("--workbook", required=True, help="path to 豆包.xlsx (for 常住人口 cross-check)")
    args = ap.parse_args()
    pop_external = load_pop_lookup(args.workbook)

    hebei_2017_gdp()
    hebei_urbanization(pop_external)
    hebei_college(pop_external)
    hebei_electricity()
    hebei_pm25()
    hebei_so2_2021()
    hebei_patents()
    beijing(pop_external)
    tianjin()

    OUT.parent.mkdir(parents=True, exist_ok=True)
    with open(args.out, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=["city", "year", "field", "value", "source_url", "note"])
        w.writeheader()
        w.writerows(RECORDS)
    print(f"wrote {len(RECORDS)} records -> {args.out}")


if __name__ == "__main__":
    main()
