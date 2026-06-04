# -*- coding: utf-8 -*-

"""
从文本文件读取物种名（1列，无表头，每行1个物种名），
通过 GBIF 物种匹配 + 分布记录，启发式判断：
- 古北种
- 东洋种
- 广布种

依赖：
    pip install requests
"""

import time
from collections import Counter
import requests

GBIF_API = "https://api.gbif.org/v1"

# ====== 修改这里 ======
INPUT_FILE = "文件路径/物种名称.txt"      # 输入文件：每行一个物种名，替换为实际输入文件路径！！！
OUTPUT_FILE = "D:/Doctor/车八岭/3次考察/2026_结题/388_区系_classify.tsv"  # 输出文件
MAX_RECORDS_PER_SPECIES = 1000        # None 表示抓取全部；也可设成如 5000
# ======================

SESSION = requests.Session()
SESSION.headers.update({
    "User-Agent": "biogeographic-classifier/1.0"
})

PALEARCTIC_COUNTRIES = {
    "AL", "AD", "AM", "AT", "AZ", "BA", "BE", "BG", "BY", "CH", "CZ", "DE",
    "DK", "EE", "ES", "FI", "FO", "FR", "GB", "GE", "GG", "GR", "HR", "HU",
    "IE", "IM", "IS", "IT", "JE", "KG", "KZ", "LI", "LT", "LU", "LV", "MC",
    "MD", "ME", "MK", "MN", "NL", "NO", "PL", "PT", "RO", "RS", "RU", "SE",
    "SI", "SK", "SM", "SJ", "TR", "UA", "VA", "JP", "KR", "KP"
}

ORIENTAL_COUNTRIES = {
    "BD", "BT", "BN", "KH", "CN", "HK", "ID", "IN", "LA", "LK", "MM", "MO",
    "MY", "NP", "PH", "SG", "TH", "TL", "TW", "VN", "AF", "PK"
}

CHINA_PALEARCTIC_HINTS = {
    "beijing", "tianjin", "hebei", "shanxi", "inner mongolia", "neimenggu",
    "liaoning", "jilin", "heilongjiang", "shandong", "henan", "shaanxi",
    "gansu", "qinghai", "ningxia", "xinjiang", "shanghai", "jiangsu",
    "anhui", "zhejiang", "jiangxi", "hubei", "hunan", "chongqing", "sichuan",
    "xizang", "tibet"
}

CHINA_ORIENTAL_HINTS = {
    "guangdong", "guangxi", "hainan", "fujian", "yunnan", "taiwan",
    "hong kong", "macau", "macao", "guizhou"
}


def clean_text(x):
    return (x or "").strip().lower()


def match_species(name):
    url = f"{GBIF_API}/species/match"
    r = SESSION.get(url, params={"name": name}, timeout=30)
    r.raise_for_status()
    data = r.json()
    if not data.get("usageKey"):
        raise ValueError(f"GBIF 未能匹配到物种名：{name}")
    return data


def fetch_occurrences(taxon_key, max_records=None, sleep_sec=0.05):
    results = []
    limit = 300
    offset = 0

    while True:
        url = f"{GBIF_API}/occurrence/search"
        params = {"taxon_key": taxon_key, "limit": limit, "offset": offset}
        r = SESSION.get(url, params=params, timeout=60)
        r.raise_for_status()
        data = r.json()

        batch = data.get("results", [])
        if not batch:
            break

        results.extend(batch)

        if max_records is not None and len(results) >= max_records:
            return results[:max_records]

        if data.get("endOfRecords", False) or len(batch) < limit:
            break

        offset += limit
        time.sleep(sleep_sec)

    return results


def classify_china_record(rec):
    lat = rec.get("decimalLatitude")
    province = clean_text(rec.get("stateProvince"))

    if isinstance(lat, (int, float)):
        return "palearctic" if lat >= 30 else "oriental"

    if province:
        if any(k in province for k in CHINA_PALEARCTIC_HINTS):
            return "palearctic"
        if any(k in province for k in CHINA_ORIENTAL_HINTS):
            return "oriental"

    return "other"


def classify_record(rec):
    cc = clean_text(rec.get("countryCode") or rec.get("country"))
    if not cc:
        return "other"

    if cc == "cn":
        return classify_china_record(rec)

    if cc.upper() in PALEARCTIC_COUNTRIES:
        return "palearctic"
    if cc.upper() in ORIENTAL_COUNTRIES:
        return "oriental"

    return "other"


def summarize(records):
    counts = Counter()
    for rec in records:
        counts[classify_record(rec)] += 1

    pale = counts["palearctic"]
    ori = counts["oriental"]
    other = counts["other"]
    total = pale + ori + other

    if total == 0:
        return "未定", counts

    known = pale + ori
    if known == 0:
        return "广布种", counts

    pale_share = pale / known
    ori_share = ori / known

    if pale_share >= 0.80 and ori == 0:
        label = "古北种"
    elif ori_share >= 0.80 and pale == 0:
        label = "东洋种"
    elif pale > 0 and ori > 0:
        label = "广布种"
    else:
        label = "广布种"

    return label, counts


def read_species_list(path):
    species = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            name = line.strip()
            if name:
                species.append(name)
    return species


def main():
    species_list = read_species_list(INPUT_FILE)

    with open(OUTPUT_FILE, "w", encoding="utf-8") as out:
        out.write("input_name\tmatched_name\ttaxonKey\ttotal_records\tpalearctic\toriental\tother\tclassification\n")

        for name in species_list:
            try:
                match = match_species(name)
                taxon_key = match["usageKey"]
                matched_name = match.get("scientificName") or match.get("canonicalName") or name

                records = fetch_occurrences(taxon_key, max_records=MAX_RECORDS_PER_SPECIES)
                label, counts = summarize(records)

                out.write(
                    f"{name}\t{matched_name}\t{taxon_key}\t{len(records)}\t"
                    f"{counts['palearctic']}\t{counts['oriental']}\t{counts['other']}\t{label}\n"
                )

                print(f"{name} -> {label}")

            except Exception as e:
                out.write(f"{name}\tNA\tNA\t0\t0\t0\t0\tERROR: {e}\n")
                print(f"{name} -> ERROR: {e}")

    print(f"\n结果已写入：{OUTPUT_FILE}")


if __name__ == "__main__":
    main()