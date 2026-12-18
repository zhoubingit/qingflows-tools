"""Example formula calculator and validator for Qingflow Excel batch entry."""
from __future__ import annotations

import argparse
import json
import sys

import openpyxl


def num_val(v: float) -> int | float:
    r = round(float(v), 2)
    return int(r) if abs(r - int(r)) < 1e-9 else r


def to_float(v, default: float = 0.0) -> float:
    if v is None:
        return default
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    if not s or s == "无":
        return default
    return float(s)


def compute_contract_formulas(
    *,
    contract_total: float,
    direct_cost: float = 0.0,
    field_cost: float = 0.0,
    alloc_other: float = 0.0,
    curr_recv: float = 0.0,
) -> tuple[dict[str, int | float], list[str]]:
    warnings: list[str] = []
    total_amoeba = round(contract_total - direct_cost, 2)
    dept_amoeba = round(total_amoeba - alloc_other, 2)
    gross_profit = round(contract_total - direct_cost - field_cost - alloc_other, 2)
    intro1_amoeba = round(dept_amoeba * 0.1, 2)
    intro1_comm = round(gross_profit * 0.05, 2)
    sign1_amoeba = round(dept_amoeba * 0.175, 2)
    sign1_comm = round(gross_profit * 0.05, 2)
    do1_amoeba = round(dept_amoeba - intro1_amoeba - sign1_amoeba, 2)
    balance = round(contract_total - curr_recv, 2)

    if dept_amoeba < 0 or gross_profit < 0:
        warnings.append(
            f"严重异常：本部门阿米巴收入({num_val(dept_amoeba)})或毛利润({num_val(gross_profit)})为负数，"
            "请核对本合同总金额是否误填为扣除划拨收入后的净额。"
        )
    if balance < 0:
        warnings.append(f"尾款为负数 ({num_val(balance)})：本次收款金额高于本合同总金额，请复核。")

    return {
        "总阿米巴收入": num_val(total_amoeba),
        "本部门阿米巴收入": num_val(dept_amoeba),
        "引入/谈单计算提成金额（毛利润）": num_val(gross_profit),
        "引入部门1阿米巴收入": num_val(intro1_amoeba),
        "引入提成1": num_val(intro1_comm),
        "签单部门1阿米巴收入": num_val(sign1_amoeba),
        "签单提成1": num_val(sign1_comm),
        "做单部门1阿米巴收入": num_val(do1_amoeba),
        "尾款": num_val(balance),
        "引入总提成效验": num_val(intro1_comm),
        "签单总提成效验": num_val(sign1_comm),
        "引入总阿米巴效验": num_val(intro1_amoeba),
        "签单总阿米巴效验": num_val(sign1_amoeba),
        "做单总阿米巴效验": num_val(do1_amoeba),
        "业务总阿米巴效验": num_val(dept_amoeba),
    }, warnings


def pick_col(row_dict: dict, *candidates: str, default=None):
    for key in candidates:
        val = row_dict.get(key)
        if val is not None and str(val).strip() != "":
            return val
    return default


def main() -> int:
    parser = argparse.ArgumentParser(description="Preview calculated contract formula fields from Excel.")
    parser.add_argument("--excel", required=True, help="Path to contract .xlsx file")
    parser.add_argument("--sheet", default="合同信息", help="Sheet name (default: 合同信息)")
    parser.add_argument("--start-row", type=int, default=2, help="1-based start Excel row (default: 2)")
    parser.add_argument("--end-row", type=int, default=None, help="1-based end Excel row (inclusive)")
    args = parser.parse_args()

    wb = openpyxl.load_workbook(args.excel, data_only=True)
    ws = wb[args.sheet]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        print("[]")
        return 0
    headers = [str(h).strip() if h is not None else "" for h in rows[0]]
    end_row = args.end_row or len(rows)

    out = []
    for excel_row in range(args.start_row, min(end_row, len(rows)) + 1):
        r = rows[excel_row - 1]
        row_dict = dict(zip(headers, r))
        company = pick_col(row_dict, "客户名称 / 线索编号（必填·用于关联线索）", "公司名称", "客户名称")
        if not company:
            continue
        formulas, warnings = compute_contract_formulas(
            contract_total=to_float(pick_col(row_dict, "本合同总金额")),
            direct_cost=to_float(pick_col(row_dict, "直接成本（对外支付）", "直接成本（对外支付的）")),
            field_cost=to_float(pick_col(row_dict, "外勤成本")),
            alloc_other=to_float(pick_col(row_dict, "划拨至其他部门阿米巴收入")),
            curr_recv=to_float(pick_col(row_dict, "本次收款金额")),
        )
        if pick_col(row_dict, "引入部门2", "签单部门2", "谈单部门2"):
            warnings.append("检测到存在引入部门2或签单部门2，当前公式仅按单部门计算，请人工核对拆分比例。")
        entry = {
            "excel_row": excel_row,
            "seq": pick_col(row_dict, "序号"),
            "company": str(company).strip(),
            "formulas": formulas,
        }
        if warnings:
            entry["warnings"] = warnings
        out.append(entry)

    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
