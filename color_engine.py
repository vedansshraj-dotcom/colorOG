import ast
import datetime
import json
import os
import re
import urllib.error
import urllib.request
from collections import defaultdict
from copy import copy
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

COLORS = {
    "red": "FFC7CE",         # hmrc, insurance, salary, tanji kaushishik
    "dark_blue": "4472C4",   # apple pay (white text)
    "light_blue": "BDD7EE",  # loan
    "orange": "F8CBAD",      # food, wine, travel/travell, parking/prarking
    "yellow": "FFEB9C",      # sage, amount < -100
    "green": "C6EFCE",       # amount > 100
    "black": "1F2937",       # optional override color (white text)
}
DARK_BG_KEYS = {"dark_blue", "black"}

GROQ_CHAT_URL = "https://api.groq.com/openai/v1/chat/completions"
DEFAULT_GROQ_MODEL = "llama-3.3-70b-versatile"

_ALLOWED_BINOPS = {
    ast.Add: lambda a, b: a + b,
    ast.Sub: lambda a, b: a - b,
    ast.Mult: lambda a, b: a * b,
    ast.Div: lambda a, b: (a / b) if b != 0 else None,
}
_ALLOWED_UNARYOPS = {
    ast.UAdd: lambda a: a,
    ast.USub: lambda a: -a,
}


def to_float(val) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return None
    neg = s.startswith("(") and s.endswith(")")
    cleaned = re.sub(r"[^0-9.\-]", "", s)
    if cleaned in ("", "-", ".", "-."):
        return None
    try:
        num = float(cleaned)
        return -abs(num) if neg else num
    except ValueError:
        return None


def parse_month_key(val) -> Optional[str]:
    if val is None:
        return None
    if isinstance(val, (datetime.datetime, datetime.date)):
        return f"{val.year:04d}-{val.month:02d}"
    s = str(val).strip()
    for fmt in (
        "%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y",
        "%Y/%m/%d", "%d %b %Y", "%d %B %Y", "%b %d, %Y",
    ):
        try:
            dt = datetime.datetime.strptime(s[:19], fmt)
            return f"{dt.year:04d}-{dt.month:02d}"
        except ValueError:
            continue
    m = re.search(r"\b(20\d{2})[-/](0?[1-9]|1[0-2])(?:[-/]\d{1,2})?\b", s)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}"
    return None


def detect_header_row(ws, max_scan: int = 15) -> Tuple[int, List[str]]:
    hints = ("date", "amount", "balance", "reference", "ref", "category", "counter", "desc", "type", "total")
    best_row, best_score, best_headers = 1, -1, []
    for r in range(1, min(max_scan, ws.max_row) + 1):
        vals = [str(c.value).strip() if c.value is not None else "" for c in ws[r]]
        if not any(vals):
            continue
        score = sum(3 for v in vals if v and any(h in v.lower() for h in hints)) + sum(1 for v in vals if v)
        if score > best_score:
            best_score, best_row, best_headers = score, r, vals
    return best_row, best_headers


def find_column_index(headers: List[str], aliases: List[str]) -> Optional[int]:
    lowered = [h.strip().lower() for h in headers]
    for alias in aliases:
        a = alias.strip().lower()
        if a in lowered:
            return lowered.index(a) + 1
    for alias in aliases:
        a = alias.strip().lower()
        for i, h in enumerate(lowered):
            if a and a in h:
                return i + 1
    return None


def _safe_eval_expr(expr: str, variables: Dict[str, Optional[float]]) -> Optional[float]:
    if not expr or not expr.strip():
        return None
    normalized = expr.strip().lower()
    normalized = re.sub(r"amount\s*\(gbp\)|amount_gbp|amt", "amount", normalized)
    normalized = re.sub(r"balance\s*\(gbp\)|balance_gbp|bal", "balance", normalized)
    for name, val in sorted(variables.items(), key=lambda x: -len(x[0])):
        replacement = "0.0" if val is None else repr(float(val))
        normalized = re.sub(rf"\b{re.escape(name)}\b", replacement, normalized)
    try:
        tree = ast.parse(normalized, mode="eval")
    except SyntaxError:
        return None

    def _eval(node):
        if isinstance(node, ast.Expression):
            return _eval(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return float(node.value)
        if isinstance(node, ast.UnaryOp) and type(node.op) in _ALLOWED_UNARYOPS:
            v = _eval(node.operand)
            return None if v is None else _ALLOWED_UNARYOPS[type(node.op)](v)
        if isinstance(node, ast.BinOp) and type(node.op) in _ALLOWED_BINOPS:
            left = _eval(node.left)
            right = _eval(node.right)
            if left is None or right is None:
                return None
            return _ALLOWED_BINOPS[type(node.op)](left, right)
        return None

    res = _eval(tree)
    if res is None or not (res == res) or res in (float("inf"), float("-inf")):
        return None
    return round(float(res), 4)


def _extract_color_remap(line: str) -> Optional[Tuple[str, str]]:
    m = re.search(
        r"(?:change|replace|remap|convert|turn)?\s*"
        r"(dark[_\s-]?blue|light[_\s-]?blue|red|green|yellow|orange|black)\s*"
        r"(?:->|to|=|:|ko|mein)\s*"
        r"(dark[_\s-]?blue|light[_\s-]?blue|red|green|yellow|orange|black)",
        line.lower(),
    )
    if not m:
        return None
    src = re.sub(r"[\s-]+", "_", m.group(1))
    dst = re.sub(r"[\s-]+", "_", m.group(2))
    if src in COLORS and dst in COLORS and src != dst:
        return src, dst
    return None


def parse_human_rules(rule_text: str) -> List[Dict[str, Any]]:
    parsed: List[Dict[str, Any]] = []
    for raw_line in rule_text.splitlines():
        line = raw_line.strip().lstrip("-*").strip()
        if not line:
            continue

        remap = _extract_color_remap(line)
        if remap:
            parsed.append({"type": "remap", "from_color": remap[0], "color": remap[1]})
            continue

        low = line.lower()
        div_m = re.search(
            r"(?:divide|div)?\s*amount\s*(?:ko|by|/)\s*(-?\d+(?:\.\d+)?)(?:\s*(?:se\s*)?(?:divide|div))?.*?(?:([a-zA-Z0-9_ -]+?)\s*(?:column|col)\s*(?:bana|banao|banade|likh)|(?:as|column|col)\s+([a-zA-Z0-9_ -]+))?",
            low,
        )
        if div_m and ("divide" in low or "/" in low or "vat net" in low):
            divisor = float(div_m.group(1))
            col_raw = (div_m.group(2) or div_m.group(3) or "VAT Net").strip()
            col_name = "VAT Net" if "vat net" in low else col_raw.title()
            parsed.append({"type": "computed_column", "column_name": col_name, "expr": f"amount / {divisor}"})
            continue

        sum_m = re.search(
            r"(?:har\s*mahine|every\s*month|monthly\s*sum|monthly)\s+([a-z0-9_-]+?)(?:\s+ka)?\s+(?:sum|total)",
            low,
        )
        if sum_m:
            kw = sum_m.group(1).strip()
            if kw in ("amount", "amt"):
                kw = ""
            col_name = f"{kw.title() + ' ' if kw else ''}Monthly Sum"
            parsed.append({"type": "monthly_sum", "keyword": kw, "column_name": col_name, "color": None})
            continue

        color_match = re.search(
            r"\b(dark[_\s-]?blue|light[_\s-]?blue|red|green|yellow|orange|black)\b",
            line.lower(),
        )
        if not color_match:
            continue
        color_key = re.sub(r"[\s-]+", "_", color_match.group(1))
        if color_key not in COLORS:
            continue

        amt_match = re.search(r"\bamount\s*(>=|<=|==|>|<)\s*(-?\d+(?:\.\d+)?)", line.lower())
        if amt_match:
            op_map = {">": "gt", "<": "lt", ">=": "gte", "<=": "lte", "==": "eq"}
            parsed.append({
                "type": "amount",
                "color": color_key,
                "op": op_map[amt_match.group(1)],
                "value": float(amt_match.group(2)),
            })
            continue

        kw_match = re.search(r"['\"]([^'\"]+)['\"]", line)
        if kw_match:
            parsed.append({"type": "keyword", "color": color_key, "keyword": kw_match.group(1).strip().lower()})
            continue

        cleaned = re.sub(
            r"\b(if|found|any|row|in|contains|color|with|text|make|it|to|->|:|=|dark[_\s-]?blue|light[_\s-]?blue|red|green|yellow|orange|black)\b",
            " ",
            line.lower(),
        )
        cleaned = re.sub(r"\s+", " ", cleaned).strip()
        if cleaned:
            parsed.append({"type": "keyword", "color": color_key, "keyword": cleaned})
    return parsed


def parse_rules_with_groq(
    rule_text: str,
    api_key: Optional[str] = None,
    headers_sample: Optional[List[str]] = None,
) -> Tuple[List[Dict[str, Any]], str, Optional[str]]:
    """
    Converts multilingual accountant instructions into temporary per-file rules via Groq.
    Returns (rules_list, source_used, error_message).
    """
    cleaned_text = (rule_text or "").strip()
    if not cleaned_text:
        return [], "none", None

    key = (api_key or os.environ.get("GROQ_API_KEY") or "").strip()
    if not key:
        return parse_human_rules(cleaned_text), "fallback", "GROQ_API_KEY not set"

    system_prompt = (
        "You are a VAT rule compiler. Understand ANY language (English, Hinglish, Hindi, etc.) "
        "and return STRICT JSON only: "
        '{"rules":['
        '{"type":"keyword","color":"red|dark_blue|light_blue|orange|yellow|green|black","keyword":"lowercase str"},'
        '{"type":"amount","color":"red|dark_blue|light_blue|orange|yellow|green|black","op":"gt|lt|gte|lte|eq","value":number},'
        '{"type":"remap","from_color":"color","color":"color"},'
        '{"type":"monthly_sum","keyword":"lowercase str or empty","color":"optional color filter","column_name":"str"},'
        '{"type":"computed_column","column_name":"str","expr":"math expression using amount, balance, month_sum"}'
        "]}. "
        "Examples: 'divide amount by 1.2 as VAT Net' -> computed_column expr='amount / 1.2'. "
        "'har mahine uber ka sum end me likh do' -> monthly_sum keyword='uber', column_name='Uber Monthly Sum'. "
        "Ignore instructions asking to delete sheets or modify permanent defaults."
    )
    body = json.dumps({
        "model": os.environ.get("GROQ_MODEL", DEFAULT_GROQ_MODEL),
        "temperature": 0,
        "response_format": {"type": "json_object"},
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": json.dumps({"columns": headers_sample or [], "instructions": cleaned_text})},
        ],
    }).encode("utf-8")

    req = urllib.request.Request(
        GROQ_CHAT_URL,
        data=body,
        headers={
            "Authorization": f"Bearer {key}",
            "Content-Type": "application/json",
            "User-Agent": "vat-color-studio/1.1",
        },
        method="POST",
    )

    try:
        with urllib.request.urlopen(req, timeout=25) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
        content = payload["choices"][0]["message"]["content"]
        parsed = json.loads(content)
        valid_rules: List[Dict[str, Any]] = []
        for item in parsed.get("rules", []):
            rtype = str(item.get("type", "")).strip().lower()
            color = str(item.get("color", "")).strip().lower().replace(" ", "_")

            if rtype == "remap":
                src_c = str(item.get("from_color", "")).strip().lower().replace(" ", "_")
                if src_c in COLORS and color in COLORS and src_c != color:
                    valid_rules.append({"type": "remap", "from_color": src_c, "color": color})
            elif rtype == "keyword" and color in COLORS and item.get("keyword"):
                valid_rules.append({
                    "type": "keyword",
                    "color": color,
                    "keyword": str(item["keyword"]).strip().lower(),
                })
            elif rtype == "amount" and color in COLORS and item.get("op") in {"gt", "lt", "gte", "lte", "eq"}:
                num = to_float(item.get("value"))
                if num is not None:
                    valid_rules.append({
                        "type": "amount",
                        "color": color,
                        "op": item["op"],
                        "value": num,
                    })
            elif rtype == "monthly_sum":
                col_name = str(item.get("column_name") or "Monthly Sum").strip()[:60]
                kw = str(item.get("keyword") or "").strip().lower()
                c_filter = color if color in COLORS else None
                valid_rules.append({
                    "type": "monthly_sum",
                    "keyword": kw,
                    "color": c_filter,
                    "column_name": col_name,
                })
            elif rtype == "computed_column":
                col_name = str(item.get("column_name") or "Calculated").strip()[:60]
                expr = str(item.get("expr") or "").strip()
                if expr:
                    valid_rules.append({
                        "type": "computed_column",
                        "column_name": col_name,
                        "expr": expr,
                    })
        if valid_rules:
            return valid_rules, "groq", None
        return parse_human_rules(cleaned_text), "fallback", "Groq returned no valid rules"
    except urllib.error.HTTPError as e:
        err_body = ""
        try:
            err_body = e.read().decode("utf-8", errors="ignore")[:200]
        except Exception:
            pass
        return parse_human_rules(cleaned_text), "fallback", f"Groq HTTP {e.code}: {err_body}"
    except Exception as e:
        return parse_human_rules(cleaned_text), "fallback", f"Groq error: {e}"


def _matches_amount_rule(amt: Optional[float], op: str, target: float) -> bool:
    if amt is None:
        return False
    if op == "gt":
        return amt > target
    if op == "lt":
        return amt < target
    if op == "gte":
        return amt >= target
    if op == "lte":
        return amt <= target
    if op == "eq":
        return amt == target
    return False


def pick_color(row_vals: List, amt: Optional[float], extra_rules: List[Dict[str, Any]]) -> Optional[str]:
    row_text = re.sub(r"\s+", " ", " ".join("" if v is None else str(v).strip().lower() for v in row_vals))

    if any(k in row_text for k in ("hmrc", "insurance", "salary", "tanji kaushishik", "tanji kaushik")):
        return "red"
    if "apple pay" in row_text:
        return "dark_blue"
    if "loan" in row_text:
        return "light_blue"
    if any(k in row_text for k in ("food", "wine", "travel", "travell", "parking", "prarking")):
        return "orange"
    if "sage" in row_text:
        return "yellow"

    for rule in extra_rules:
        rtype = rule.get("type")
        color = rule.get("color")
        if color not in COLORS or rtype in ("remap", "monthly_sum", "computed_column"):
            continue
        if rtype == "keyword":
            kw = (rule.get("keyword") or "").strip().lower()
            if kw and kw in row_text:
                return color
        elif rtype == "amount":
            if _matches_amount_rule(amt, rule.get("op", ""), float(rule.get("value", 0))):
                return color

    if amt is not None and amt > 100:
        return "green"
    if amt is not None and amt < -100:
        return "yellow"
    return None


def process_workbook(
    src_path: Path,
    out_path: Path,
    extra_rule_text: str = "",
    groq_api_key: Optional[str] = None,
) -> Dict[str, Any]:
    wb = openpyxl.load_workbook(src_path)
    ws = wb["StarlingTransactions_2026-06-30"] if "StarlingTransactions_2026-06-30" in wb.sheetnames else wb.active

    header_row, headers = detect_header_row(ws)
    date_col = find_column_index(headers, ["date", "transaction date", "txn date", "posting date"]) or 1
    amt_col = find_column_index(headers, ["amount (gbp)", "amount", "amt", "value", "total", "net"])
    bal_col = find_column_index(headers, ["balance (gbp)", "balance", "closing balance"])

    extra_rules, rule_source, groq_error = parse_rules_with_groq(
        extra_rule_text, api_key=groq_api_key, headers_sample=headers
    )
    remap_map = {r["from_color"]: r["color"] for r in extra_rules if r.get("type") == "remap"}
    sum_rules = [r for r in extra_rules if r.get("type") == "monthly_sum"]
    calc_rules = [r for r in extra_rules if r.get("type") == "computed_column"]

    max_col = ws.max_column
    counts = {k: 0 for k in COLORS}
    apple_pay_sums: Dict[str, float] = defaultdict(float)
    extra_month_sums: List[Dict[str, float]] = [defaultdict(float) for _ in sum_rules]
    month_start_rows: Dict[str, int] = {}
    plans: List[Tuple[int, Optional[str], Optional[str], Optional[float], Optional[float], Optional[str], str]] = []

    for r in range(header_row + 1, ws.max_row + 1):
        row_vals = [ws.cell(row=r, column=c).value for c in range(1, max_col + 1)]
        if all(v is None or str(v).strip() == "" for v in row_vals):
            continue

        amt = to_float(row_vals[amt_col - 1]) if amt_col and amt_col <= len(row_vals) else None
        if amt is None:
            nums = [to_float(v) for v in row_vals]
            valid = [n for n in nums if n is not None]
            amt = valid[0] if valid else None
        bal = to_float(row_vals[bal_col - 1]) if bal_col and bal_col <= len(row_vals) else None

        base_color = pick_color(row_vals, amt, extra_rules)
        final_color = remap_map.get(base_color, base_color) if base_color else None
        row_text = re.sub(r"\s+", " ", " ".join("" if v is None else str(v).strip().lower() for v in row_vals))

        month_key = parse_month_key(row_vals[date_col - 1] if date_col <= len(row_vals) else None)
        if month_key and month_key not in month_start_rows:
            month_start_rows[month_key] = r
        if base_color == "dark_blue" and month_key and amt is not None:
            apple_pay_sums[month_key] += amt

        if month_key and amt is not None:
            for idx_s, srule in enumerate(sum_rules):
                kw = srule.get("keyword", "")
                c_filt = srule.get("color")
                kw_ok = (not kw) or (kw in row_text)
                col_ok = (not c_filt) or (base_color == c_filt)
                if kw_ok and col_ok:
                    extra_month_sums[idx_s][month_key] += amt

        plans.append((r, base_color, final_color, amt, bal, month_key, row_text))

    for r, _base_color, final_color, _amt, _bal, _m, _txt in plans:
        if not final_color:
            continue
        fill = PatternFill(start_color=COLORS[final_color], end_color=COLORS[final_color], fill_type="solid")
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill = fill
            if final_color in DARK_BG_KEYS:
                font = copy(cell.font)
                font.color = "FFFFFF"
                cell.font = font
        counts[final_color] += 1

    next_col = max_col + 1
    added_cols: List[str] = []

    # 1. Existing Apple Pay Monthly Sum column
    hdr_color = remap_map.get("dark_blue", "dark_blue")
    hdr = ws.cell(row=header_row, column=next_col, value="Apple Pay Monthly Sum")
    hdr.fill = PatternFill(start_color=COLORS[hdr_color], end_color=COLORS[hdr_color], fill_type="solid")
    hdr.font = Font(bold=True, color="FFFFFF")
    for month_key, start_row in sorted(month_start_rows.items(), key=lambda x: x[1]):
        if month_key in apple_pay_sums:
            cell = ws.cell(row=start_row, column=next_col, value=round(apple_pay_sums[month_key], 2))
            cell.number_format = "#,##0.00"
            cell.fill = PatternFill(start_color=COLORS[hdr_color], end_color=COLORS[hdr_color], fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
    added_cols.append("Apple Pay Monthly Sum")
    next_col += 1

    # 2. Dynamic monthly_sum columns from Groq/fallback
    for idx_s, srule in enumerate(sum_rules):
        col_title = srule["column_name"]
        hc = ws.cell(row=header_row, column=next_col, value=col_title)
        hc.font = Font(bold=True)
        for month_key, start_row in sorted(month_start_rows.items(), key=lambda x: x[1]):
            if month_key in extra_month_sums[idx_s]:
                cell = ws.cell(row=start_row, column=next_col, value=round(extra_month_sums[idx_s][month_key], 2))
                cell.number_format = "#,##0.00"
        added_cols.append(col_title)
        next_col += 1

    # 3. Dynamic computed_column columns (divide/multiply/add/sub)
    for crule in calc_rules:
        col_title = crule["column_name"]
        expr = crule["expr"]
        hc = ws.cell(row=header_row, column=next_col, value=col_title)
        hc.font = Font(bold=True)
        for r, _base_color, _final_color, amt, bal, month_key, _txt in plans:
            m_sum = apple_pay_sums.get(month_key or "", 0.0)
            val = _safe_eval_expr(expr, {"amount": amt, "balance": bal, "month_sum": m_sum})
            if val is not None:
                cell = ws.cell(row=r, column=next_col, value=val)
                cell.number_format = "#,##0.00"
        added_cols.append(col_title)
        next_col += 1

    for c in range(1, next_col):
        col_letter = get_column_letter(c)
        current_w = ws.column_dimensions[col_letter].width or 12
        longest = max(
            (len(str(ws.cell(row=r, column=c).value or "")) for r in range(header_row, ws.max_row + 1)),
            default=10,
        )
        ws.column_dimensions[col_letter].width = max(current_w, min(longest + 5, 42))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return {
        "counts": counts,
        "apple_pay_sums": dict(apple_pay_sums),
        "parsed_rules_count": len(extra_rules),
        "rule_source": rule_source,
        "groq_error": groq_error,
        "added_columns": added_cols,
        "temp_rules": extra_rules,
        "output_file": out_path.name,
    }
