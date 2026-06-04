# -*- coding: utf-8 -*-
"""
昆虫学名命名人自动查询脚本（文本输入版）
依赖：requests

功能：
1) 读取一个文本文件，每行一个物种名称
2) 若名称中包含 sp.，则跳过检索
3) 优先用 GBIF species match，失败后用 species search 兜底
4) 将命名人年份写入新列，格式如：(Linnaeus, 1758)
5) 运行过程中打印处理信息
"""

from __future__ import annotations

import html
import os
import re
import time
from typing import Any, Dict, List, Optional, Tuple

import requests

TIMEOUT = 10
RETRY = 1

BASE_V1 = "https://api.gbif.org/v1"
BASE_V2 = "https://api.gbif.org/v2"

# 可按需修改
COL_XR = "7ddf754f-d193-4cc9-b351-99906754a03b"
GBIF_BACKBONE = "d7dddbf4-2cf0-4f39-9b2a-bb099caae36c"

HEADERS = {
    "Accept": "application/json",
    "User-Agent": "InsectTaxonAuthorshipLookup/1.2 (contact: your_email@example.com)",
}

# 输入与输出文件
input_file = r"输入文件路径/物种名称.txt" # 替换为实际输入文件路径 ！！！
output_file = os.path.splitext(input_file)[0] + "_gbif_authorship.txt"


def norm_text(s: Optional[str]) -> str:
    return re.sub(r"\s+", " ", (s or "").strip()).lower()


def binomial_from_query(query: str) -> str:
    parts = query.split()
    if len(parts) >= 2:
        return f"{parts[0]} {parts[1]}"
    return query.strip()


def has_year(text: Optional[str]) -> bool:
    if not text:
        return False
    return bool(re.search(r"\b(17|18|19|20)\d{2}\b", text))


def contains_sp(text: str) -> bool:
    """
    判断是否包含 sp. / sp / spp. 之类的占位名。
    这里按你的要求：只要出现 sp. 就跳过。
    """
    t = text.lower()
    return "sp." in t


def clean_text(text: Optional[str]) -> str:
    text = html.unescape(text or "")
    text = re.sub(r"<[^>]+>", "", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def wrap_parentheses(authorship: str) -> str:
    """
    统一输出为：(Author, Year)
    """
    a = clean_text(authorship)
    if not a:
        return ""
    a = a.strip()
    if a.startswith("(") and a.endswith(")"):
        return a
    return f"({a})"


def request_json(session: requests.Session, url: str, params: Dict[str, Any]) -> Dict[str, Any]:
    last_err = None
    for attempt in range(RETRY + 1):
        try:
            resp = session.get(url, params=params, headers=HEADERS, timeout=TIMEOUT)
            resp.raise_for_status()
            return resp.json()
        except Exception as e:
            last_err = e
            if attempt < RETRY:
                time.sleep(0.5)
            else:
                raise last_err


def format_authorship_from_usage(usage: Dict[str, Any]) -> Optional[str]:
    """
    从 /v2/species/match 的 usage 中提取命名人年份。
    """
    authorship = clean_text(usage.get("authorship"))
    formatted = clean_text(usage.get("formattedName"))

    if authorship and has_year(authorship):
        return wrap_parentheses(authorship)

    if formatted:
        # formattedName 可能含 <i> 标签，先清洗，再尽量取后半部分作者信息
        formatted = clean_text(formatted)
        # 尝试拆成 "Genus species Author, Year"
        parts = formatted.split()
        if len(parts) >= 3:
            tail = " ".join(parts[2:]).strip()
            if has_year(tail):
                return wrap_parentheses(tail)
        if has_year(formatted):
            # 实在拆不开，就尽量保留括号格式
            m = re.search(r"(\(?[^()]*\b(17|18|19|20)\d{2}\b[^()]*\)?)", formatted)
            if m:
                return wrap_parentheses(m.group(1))

    return None


def format_authorship_from_record(record: Dict[str, Any]) -> Optional[str]:
    """
    从 /v1/species/search 的记录中提取命名人年份。
    """
    canonical = clean_text(record.get("canonicalName"))
    sci = clean_text(record.get("scientificName"))
    authorship = clean_text(record.get("scientificNameAuthorship") or record.get("authorship"))

    if authorship and has_year(authorship):
        return wrap_parentheses(authorship)

    if sci and canonical and sci.startswith(canonical):
        tail = sci[len(canonical):].strip()
        if has_year(tail):
            return wrap_parentheses(tail)

    if sci and has_year(sci):
        # 例如：Genus species Author, Year
        parts = sci.split()
        if len(parts) >= 3:
            tail = " ".join(parts[2:]).strip()
            if has_year(tail):
                return wrap_parentheses(tail)

    return None


def try_match(session: requests.Session, query: str) -> Optional[str]:
    """
    主路径：GBIF /v2/species/match
    """
    target = binomial_from_query(query)

    for checklist_key in (COL_XR, GBIF_BACKBONE):
        try:
            data = request_json(
                session,
                f"{BASE_V2}/species/match",
                {
                    "scientificName": query,
                    "kingdom": "Animalia",
                    "taxonRank": "SPECIES",
                    "checklistKey": checklist_key,
                },
            )
        except Exception:
            continue

        usage = data.get("usage") or {}
        if not usage:
            continue

        canonical = clean_text(usage.get("canonicalName"))
        rank = clean_text(usage.get("rank")).upper()

        if rank and rank != "SPECIES":
            continue

        # 只接受双名法匹配
        if canonical and norm_text(canonical) == norm_text(target):
            authorship = format_authorship_from_usage(usage)
            if authorship and has_year(authorship):
                return authorship

        # 某些返回里 canonical 可能不稳定，保留 EXACT 作为兜底
        diagnostics = data.get("diagnostics") or {}
        match_type = clean_text(diagnostics.get("matchType")).upper()
        if match_type == "EXACT":
            authorship = format_authorship_from_usage(usage)
            if authorship and has_year(authorship):
                return authorship

    return None


def try_search(session: requests.Session, query: str) -> Optional[str]:
    """
    兜底：GBIF /v1/species/search
    """
    target = binomial_from_query(query)

    try:
        data = request_json(
            session,
            f"{BASE_V1}/species/search",
            {
                "q": query,
                "kingdom": "Animalia",
                "rank": "SPECIES",
                "limit": 20,
                "offset": 0,
            },
        )
    except Exception:
        return None

    results = data.get("results") or []
    if not results:
        return None

    # 先严格按 canonicalName 匹配
    for rec in results:
        canonical = clean_text(rec.get("canonicalName"))
        if canonical and norm_text(canonical) == norm_text(target):
            authorship = format_authorship_from_record(rec)
            if authorship and has_year(authorship):
                return authorship

    # 再取第一个有效结果
    for rec in results:
        authorship = format_authorship_from_record(rec)
        if authorship and has_year(authorship):
            return authorship

    return None


def lookup_one(session: requests.Session, name: str) -> Tuple[str, str]:
    """
    返回：(原始名称, 命名人列内容)
    """
    name = clean_text(name)
    if not name:
        return "", ""

    if contains_sp(name):
        return name, ""

    try:
        result = try_match(session, name)
        if not result:
            result = try_search(session, name)

        if result and has_year(result):
            return name, result

        return name, ""
    except requests.exceptions.Timeout:
        return name, "查询异常"
    except requests.exceptions.RequestException:
        return name, "查询异常"
    except Exception:
        return name, "查询异常"


def read_names(path: str) -> List[str]:
    names = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            s = line.strip()
            if s:
                names.append(s)
    return names


def main() -> None:
    names = read_names(input_file)
    total = len(names)

    print("昆虫学名命名人自动查询结果（GBIF）")
    print("=" * 50)
    print(f"输入文件: {input_file}")
    print(f"输出文件: {output_file}")
    print(f"待处理条目数: {total}")
    print("-" * 50)

    with requests.Session() as session, open(output_file, "w", encoding="utf-8") as out:
        # 如果你不想要表头，可把下一行注释掉
        out.write("species\tauthorship\n")

        for i, name in enumerate(names, start=1):
            print(f"[{i}/{total}] 处理中: {name}")

            if contains_sp(name):
                print(f"[{i}/{total}] 跳过（含 sp.）: {name}")
                out.write(f"{name}\t\n")
                continue

            original, authorship = lookup_one(session, name)

            if authorship == "查询异常":
                print(f"[{i}/{total}] 结果: {original} -> 查询异常")
            elif not authorship:
                print(f"[{i}/{total}] 结果: {original} -> 未找到数据")
            else:
                print(f"[{i}/{total}] 结果: {original} -> {authorship}")

            out.write(f"{original}\t{authorship}\n")

    print("-" * 50)
    print("处理完成")


if __name__ == "__main__":
    main()