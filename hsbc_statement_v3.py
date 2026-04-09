# -*- coding: utf-8 -*-
"""
HSBC e-Statement -> Excel (V3 标准版)
功能：
- 严格保持账单阅读顺序（逐页扫描 + 顺序号）
- 按卡头（卡号 + 持卡人）识别，并跨页持续归属到同一卡，直到下一个卡头
- 区分主/附属卡、HKD/CNY 子账户
- 合并交易描述的补充行（如 UNIONPAY/APPLE PAY/MOBILE:****）
- 输出两张表：交易明细_原顺序、按卡汇总

用法：
    pip install pdfplumber pdfminer.six pandas xlsxwriter
    python hsbc_statement_v3.py --pdf "eStatementFile_20251209161408.pdf" --out "HSBC_Statement_2025_12_v3_ordered.xlsx"
"""

import re
import argparse
from pathlib import Path
from typing import List, Tuple, Iterable, Optional

import pandas as pd

# ======== 可按需修改：卡头、金额与子账户映射 ========
CARD_HEADER_RE = re.compile(r"^(6250 9800 \d{4} \d{4}|8383 8300 \d{4} \d{4})\s+([A-Z .,'&]+)$")
TXN_LINE_RE = re.compile(r"^(\d{2}[A-Z]{3})\s+(\d{2}[A-Z]{3})\s+(.+?)\s+(\d[\d,]*\.?\d*(?:CR)?)$")
SKIP_FRAGMENTS = (
    "REWARDCASH", "TRANSACTION SUMMARY", "FINANCE CHARGE", "FEES AND CHARGES",
    "STATEMENT BALANCE", "PREVIOUS BALANCE", "IMPORTANT INFORMATION",
    "INFORMATION FOR MAKING MINIMUM PAYMENT", "ACCOUNT NUMBER",
    "STATEMENT OF HSBC PULSE", "THANK YOU FOR CHOOSING HSBC",
    "CREDIT LIMIT", "PAYMENT DUE DATE", "CASH ADVANCE LIMIT",
    "CHANGE OF CORRESPONDENCE ADDRESS", "ENQUIRIES", "LOST CARD REPORTING",
    "REGISTRATION/RENEWAL DATE", "MARKETING PROGRAMME", "EXPIRING IN",
    "CREDIT/PAYMENT", "PURCHASES AND INSTALMENTS", "NOTE: \"CR\" MEANS",
    "TOTAL ACCOUNT BALANCE", "CARD TYPE", "STATEMENT DATE", "PAGE "
)
SUB_ACCT_HKD = "6250 9800 0562 7804"
SUB_ACCT_CNY = "8383 8300 0562 7831"

def _iter_lines_pdfplumber(pdf_path: Path):
    import pdfplumber
    with pdfplumber.open(str(pdf_path)) as pdf:
        for i, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            for ln in text.splitlines():
                if ln and ln.strip():
                    yield (i, ln.strip())

def _iter_lines_pdfminer(pdf_path: Path):
    from pdfminer.high_level import extract_text
    txt = extract_text(str(pdf_path)) or ""
    for ln in txt.splitlines():
        if ln and ln.strip():
            yield (None, ln.strip())

def _classify_tx(desc: str, amt_raw: str):
    up = desc.upper()
    cr = amt_raw.endswith("CR")
    if ("IFS PAYMENT" in up) or ("PAYMENT - THANK YOU" in up) or ("PAYME FROM HSBC" in up):
        return "还款/转入", "收入"
    if cr:
        return "退款/入账", "收入"
    return "消费", "支出"

def _merchant_cn_hint(desc: str) -> str:
    up = desc.upper()
    if ("MEITUAN" in up) or ("MEITUANDIANPING" in up) or ("DAZHONGDIANPING" in up): return "美团/大众点评"
    if "PINDUODUO" in up: return "拼多多"
    if ("JD PLATFORM" in up) or ("JINGDONG" in up) or ("JD " in up): return "京东"
    if "TAOBAO" in up: return "淘宝"
    if ("DI DI CHU XING" in up) or ("DIDI" in up): return "滴滴出行"
    if "UNIONPAY" in up: return "银联扫码/POS"
    if ("APPLE PAY" in up) or ("MOBILE:" in up): return "Apple Pay"
    if "ALIPAY" in up: return "支付宝"
    if "TENCENT" in up: return "微信支付"
    return ""

def _currency_and_subacct(card_num: str):
    if card_num.startswith("6250 9800"):
        return "HKD", SUB_ACCT_HKD
    return "CNY", SUB_ACCT_CNY

def _should_skip(line_upper: str) -> bool:
    return any(k in line_upper for k in SKIP_FRAGMENTS)

def parse_statement_lines(lines_with_pages):
    rows = []
    seq = 0
    current_card = None
    current_holder = None
    current_currency = None
    current_subacct = None
    last_idx = None

    for page_no, raw in lines_with_pages:
        line = raw.strip()
        if not line: continue
        up = line.upper()

        m_head = CARD_HEADER_RE.match(line)
        if m_head:
            current_card = m_head.group(1)
            current_holder = m_head.group(2).strip()
            current_currency, current_subacct = _currency_and_subacct(current_card)
            last_idx = None
            continue

        if _should_skip(up) or line.startswith("Cancelled on "):
            continue

        if current_card:
            m_tx = TXN_LINE_RE.match(line)
            if m_tx:
                post, trans, desc, amt_raw = m_tx.groups()
                try:
                    amt = float(amt_raw.replace(",", "").replace("CR", ""))
                except Exception:
                    continue

                tx_type, direction = _classify_tx(desc, amt_raw)
                merchant_cn = _merchant_cn_hint(desc)

                seq += 1
                rows.append({
                    "顺序号_与原对账单一致": seq,
                    "来源页码": page_no,
                    "币种": current_currency,
                    "子账户号": current_subacct,
                    "卡号全号": current_card,
                    "卡号后四位": current_card[-4:],
                    "持卡人": current_holder,
                    "入账日(Post Date)": post,
                    "交易日(Trans Date)": trans,
                    "商户/交易描述(英文原文)": desc.strip(),
                    "商户(中文简要,参考)": merchant_cn,
                    "金额(原文)": amt_raw,
                    "金额": amt,
                    "是否CR": amt_raw.endswith("CR"),
                    "收支方向": direction,
                    "交易类型": tx_type
                })
                last_idx = len(rows) - 1
            else:
                if last_idx is not None and not any(k in up for k in ("PULSE","HSBC","STATEMENT DATE","CARD TYPE","PAGE ")):
                    rows[last_idx]["商户/交易描述(英文原文)"] += " " + line

    df = pd.DataFrame(rows)
    if not df.empty:
        df.sort_values(by="顺序号_与原对账单一致", inplace=True)
        df.reset_index(drop=True, inplace=True)
    return df

def export_excel(df: pd.DataFrame, out_path: Path) -> None:
    summary = (df.pivot_table(index=["币种","卡号后四位","持卡人","交易类型"],
                              values="金额", aggfunc="sum")
                 .reset_index()
                 .sort_values(by=["币种","卡号后四位","交易类型"]))
    with pd.ExcelWriter(str(out_path), engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="交易明细_原顺序")
        summary.to_excel(writer, index=False, sheet_name="按卡汇总")

def main():
    import sys
    parser = argparse.ArgumentParser(description="HSBC e-Statement -> Excel (V3 标准版)")
    parser.add_argument("--pdf", required=True, help="电子结单 PDF 文件路径")
    parser.add_argument("--out", required=True, help="输出 Excel 文件路径")
    args = parser.parse_args()
    pdf_path = Path(args.pdf)
    out_path = Path(args.out)
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF 不存在：{pdf_path}")

    # 先试 pdfplumber（有页码），失败再用 pdfminer（无页码）
    try:
        lines_with_pages = list(_iter_lines_pdfplumber(pdf_path))
        if len(lines_with_pages) < 10:
            raise RuntimeError("pdfplumber 抽取太少，改用 pdfminer")
    except Exception:
        lines_with_pages = list(_iter_lines_pdfminer(pdf_path))

    df = parse_statement_lines(lines_with_pages)
    if df.empty:
        raise RuntimeError("未解析到任何交易记录，请检查 PDF 是否为文本版（非扫描图像）且版式与上月一致。")
    export_excel(df, out_path)
    print(f"导出完成：{out_path}  共 {len(df)} 笔交易。")
    print("Sheet1：交易明细_原顺序；Sheet2：按卡汇总。")

if __name__ == "__main__":
    main()
