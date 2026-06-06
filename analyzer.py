import re
import json
import os
import pandas as pd
import anthropic
from io import BytesIO
import xlsxwriter

client = anthropic.Anthropic(api_key=os.environ.get("ANTHROPIC_API_KEY"))

# ── 컬럼 키워드 ───────────────────────────────────────────────────────
SALES_KW = [
    "매출", "매출액", "판매", "판매금액", "판매액", "매출금액",
    "revenue", "sales", "amount", "금액", "총액", "수익", "income",
    "결제금액", "거래금액", "공급가액", "공급금액", "거래액", "결제액",
    "가격", "price", "total", "합계금액", "단가", "공급액",
]
INVENTORY_KW = [
    "재고", "재고량", "재고수량", "inventory", "stock",
    "잔고", "보유량", "현재재고", "현재고", "입고", "출고", "보유재고",
]
ORDER_KW = [
    "주문", "주문수", "주문량", "order", "orders", "주문건", "거래건", "거래수",
]
DATE_KW = [
    "날짜", "일자", "일시", "date", "월", "year", "month", "week", "time",
    "created", "updated", "등록일", "거래일", "주문일", "발주일", "입고일",
    "출고일", "결제일", "판매일", "기간", "분기", "연도",
]
PRODUCT_KW = [
    "상품", "제품", "품목", "품명", "product", "item", "상품명",
    "제품명", "모델", "model", "sku", "품번", "자재", "아이템", "품종",
]
QUANTITY_KW = [
    "수량", "판매수량", "qty", "quantity", "개수", "ea", "개",
]
CUSTOMER_KW = [
    "고객", "거래처", "업체", "customer", "client", "vendor", "supplier",
    "점포", "고객명", "거래처명", "상호",
]
SUMMARY_KW = [
    "합계", "소계", "총계", "total", "sum", "subtotal", "계", "전체합계", "총합",
]

_KW_PRIORITY = [
    ("date",      DATE_KW,      0.90),
    ("sales",     SALES_KW,     0.85),
    ("inventory", INVENTORY_KW, 0.85),
    ("orders",    ORDER_KW,     0.80),
    ("product",   PRODUCT_KW,   0.80),
    ("quantity",  QUANTITY_KW,  0.80),
    ("customer",  CUSTOMER_KW,  0.75),
]

# 날짜 패턴
_DATE_PATTERNS = [
    r"\d{4}[-/\.]\d{1,2}[-/\.]\d{1,2}",
    r"\d{1,2}[-/]\d{1,2}[-/]\d{4}",
    r"\d{4}년\s*\d{1,2}월",
    r"\d{6,8}",  # 20240101 형식
]


# ── 전처리 ───────────────────────────────────────────────────────────

def _clean_cell(v) -> float | None:
    """'1,000원' → 1000.0, 변환 불가 → None"""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    s = re.sub(r"[원₩$%,\s]", "", str(v).strip())
    s = re.sub(r"[^\d.\-]", "", s)
    try:
        return float(s) if s else None
    except ValueError:
        return None


def _clean_numeric_column(series: pd.Series) -> pd.Series:
    return series.apply(_clean_cell)


def _is_str_col(series: pd.Series) -> bool:
    return series.dtype == object or pd.api.types.is_string_dtype(series)


def _detect_summary_rows(df: pd.DataFrame) -> list:
    kws = {k.lower() for k in SUMMARY_KW}
    idx = set()
    for col in df.columns:
        if _is_str_col(df[col]):
            mask = df[col].astype(str).str.strip().str.lower().isin(kws)
            idx.update(df.index[mask].tolist())
    return list(idx)


def _preprocess_df(df: pd.DataFrame) -> pd.DataFrame:
    # 빈 행·열 제거
    df = df.dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)

    # 합계 행 제거
    summary_idx = _detect_summary_rows(df)
    if summary_idx:
        df = df.drop(index=summary_idx).reset_index(drop=True)

    # 문자 섞인 숫자 컬럼 정제 (예: "1,000원" → 1000)
    for col in df.columns:
        if _is_str_col(df[col]):
            cleaned = _clean_numeric_column(df[col])
            if cleaned.notna().sum() / max(len(df), 1) >= 0.7:
                df[col] = cleaned

    return df


# ── 파일 로드 ─────────────────────────────────────────────────────────

def get_file_info(filepath: str) -> dict:
    """멀티시트 여부와 시트 목록 반환"""
    ext = os.path.splitext(filepath)[1].lower()
    if ext in [".xlsx", ".xls"]:
        xl = pd.ExcelFile(filepath)
        sheets = xl.sheet_names
        return {"sheets": sheets, "is_multi_sheet": len(sheets) > 1}
    return {"sheets": ["(CSV)"], "is_multi_sheet": False}


def load_sheet(filepath: str, sheet_name=None) -> pd.DataFrame:
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".csv":
        for enc in ["utf-8", "cp949", "euc-kr"]:
            try:
                return pd.read_csv(filepath, encoding=enc)
            except UnicodeDecodeError:
                continue
        raise ValueError("CSV 파일 인코딩을 인식할 수 없습니다. UTF-8 또는 한글(CP949) 형식으로 저장해주세요.")
    if ext in [".xlsx", ".xls"]:
        return pd.read_excel(filepath, sheet_name=sheet_name)
    raise ValueError(f"지원하지 않는 파일 형식입니다: {ext}  (xlsx, xls, csv만 가능)")


# backward compat
def load_file(filepath: str) -> pd.DataFrame:
    return load_sheet(filepath)


# ── 컬럼 감지 ────────────────────────────────────────────────────────

def _looks_like_date(series: pd.Series) -> bool:
    sample = series.dropna().head(10).astype(str)
    if len(sample) == 0:
        return False
    hits = sum(
        1 for v in sample
        if any(re.search(p, v) for p in _DATE_PATTERNS)
    )
    return hits >= min(3, len(sample))


def detect_column_types_with_confidence(df: pd.DataFrame) -> dict:
    """반환: {col_name: {"type": str, "confidence": float, "samples": list}}"""
    result = {}
    for col in df.columns:
        col_lower = str(col).lower().strip()
        detected, confidence = "other", 0.0

        for type_name, kw_list, base_conf in _KW_PRIORITY:
            if any(kw in col_lower for kw in kw_list):
                detected, confidence = type_name, base_conf
                break

        if detected == "other":
            if pd.api.types.is_numeric_dtype(df[col]):
                detected, confidence = "numeric", 0.40
            elif _is_str_col(df[col]) and _looks_like_date(df[col]):
                detected, confidence = "date", 0.65

        samples = (
            df[col].dropna().head(3).astype(str).tolist()
        )
        result[col] = {"type": detected, "confidence": confidence, "samples": samples}

    return result


# 단순 버전 (하위 호환)
def detect_column_type(col_name: str, series: pd.Series) -> str:
    col_lower = col_name.lower().strip()
    for type_name, kw_list, _ in _KW_PRIORITY:
        if any(kw in col_lower for kw in kw_list):
            return type_name
    if pd.api.types.is_numeric_dtype(series):
        return "numeric"
    return "other"


# ── 메인 분석 ────────────────────────────────────────────────────────

def analyze_data(filepath: str, sheet_name=None, column_mapping: dict | None = None) -> dict:
    df = load_sheet(filepath, sheet_name)
    df = _preprocess_df(df)

    if not len(df):
        raise ValueError("데이터가 비어있습니다. 데이터가 있는 시트를 선택해주세요.")

    if column_mapping:
        col_types = {col: column_mapping.get(col, "other") for col in df.columns}
    else:
        col_types = {
            col: info["type"]
            for col, info in detect_column_types_with_confidence(df).items()
        }

    date_col      = next((c for c, t in col_types.items() if t == "date"), None)
    sales_col     = next((c for c, t in col_types.items() if t == "sales"), None)
    inventory_col = next((c for c, t in col_types.items() if t == "inventory"), None)
    orders_col    = next((c for c, t in col_types.items() if t == "orders"), None)
    product_col   = next((c for c, t in col_types.items() if t == "product"), None)

    if date_col:
        try:
            df[date_col] = pd.to_datetime(df[date_col], errors="coerce", dayfirst=False)
            df = df.sort_values(date_col)
        except Exception:
            pass

    _NON_STAT = {'product', 'customer', 'date', 'other'}
    stats = {}
    for col in df.columns:
        if col_types.get(col) in _NON_STAT:
            continue
        if pd.api.types.is_numeric_dtype(df[col]):
            stats[col] = {
                "mean": round(float(df[col].mean()), 2),
                "max":  round(float(df[col].max()),  2),
                "min":  round(float(df[col].min()),  2),
                "sum":  round(float(df[col].sum()),  2),
                "std":  round(float(df[col].std()),  2),
            }

    charts = _build_charts(df, date_col, sales_col, inventory_col, orders_col, product_col, col_types)
    preview = df.head(200).fillna("").astype(str).to_dict(orient="records")
    ai_result = get_ai_analysis(
        {"rows": len(df), "columns": list(df.columns), "col_types": col_types, "stats": stats,
         "preview": df.head(5).fillna("").to_string()},
        df, sales_col, inventory_col, orders_col,
    )

    return {
        "success": True,
        "rows": len(df),
        "columns": list(df.columns),
        "col_types": col_types,
        "stats": stats,
        "charts": charts,
        "preview": preview,
        "ai": ai_result,
        "detected": {
            "date": date_col, "sales": sales_col,
            "inventory": inventory_col, "orders": orders_col, "product": product_col,
        },
    }


def _build_charts(df, date_col, sales_col, inventory_col, orders_col, product_col, col_types):
    charts = {}

    def _make_series(x_col, y_col, key, title):
        tmp = df[[x_col, y_col]].dropna()
        tmp[x_col] = tmp[x_col].astype(str)
        charts[key] = {"labels": tmp[x_col].tolist(), "data": tmp[y_col].tolist(), "title": title}

    if date_col and sales_col:
        _make_series(date_col, sales_col, "sales_trend", f"{sales_col} 추이")
    if date_col and inventory_col:
        _make_series(date_col, inventory_col, "inventory_status", f"{inventory_col} 현황")
    if date_col and orders_col:
        _make_series(date_col, orders_col, "orders_trend", f"{orders_col} 추이")
    if product_col and sales_col:
        grp = df.groupby(product_col)[sales_col].sum().nlargest(10)
        charts["product_sales"] = {
            "labels": grp.index.astype(str).tolist(),
            "data": grp.tolist(),
            "title": f"상품별 {sales_col} TOP 10",
        }

    if not charts:
        num_cols = [c for c, t in col_types.items() if t in ("numeric", "sales")]
        if num_cols and date_col:
            _make_series(date_col, num_cols[0], "general", f"{num_cols[0]} 추이")

    return charts


# ── AI 분석 ──────────────────────────────────────────────────────────

def get_ai_analysis(summary: dict, df: pd.DataFrame, sales_col, inventory_col, orders_col) -> dict:
    anomalies = detect_anomalies(df, sales_col, inventory_col, orders_col)
    stats_clean = {col: {k: v for k, v in s.items() if k != "std"} for col, s in summary["stats"].items()}
    anomaly_desc = json.dumps(anomalies, ensure_ascii=False) if anomalies else "이상값 없음"

    prompt = f"""당신은 비즈니스 데이터 분석 전문가입니다. 아래 데이터를 분석하고 반드시 JSON 형식으로만 응답하세요.

## 데이터 정보
- 총 {summary['rows']}행
- 컬럼: {', '.join(summary['columns'])}

## 통계 (평균·최대·최소·합계)
{json.dumps(stats_clean, ensure_ascii=False, indent=2)}

## 데이터 미리보기 (처음 5행)
{summary['preview']}

## 이상값 감지
{anomaly_desc}

아래 JSON 형식으로만 응답하세요. JSON 외 다른 텍스트 출력 금지:
{{
  "summary": "2~3문장 요약. 총합·평균 등 핵심 수치를 구체적으로 포함. 쉬운 언어로.",
  "insights": [
    "수치를 포함한 구체적 인사이트",
    "두 번째 인사이트",
    "세 번째 인사이트"
  ],
  "anomalies": [],
  "recommendations": [
    "첫 번째 제안 (~하시면 좋을 것 같습니다 톤)",
    "두 번째 제안"
  ]
}}

작성 규칙:
- 표준편차·분산·std 등 통계 전문 용어 절대 사용 금지
- 수치는 한국어 단위로 표기 (원, 개, %)
- recommendations는 반드시 "~하시면 좋을 것 같습니다" 또는 "~해 보시면 어떨까요" 톤
- insights는 정확히 3개, recommendations는 2~3개
- 이상값이 실제로 없으면 anomalies는 반드시 빈 배열 []
"""

    try:
        msg = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=1024,
            messages=[{"role": "user", "content": prompt}],
        )
        return _parse_ai_json(msg.content[0].text.strip())
    except Exception as e:
        return {"summary": f"AI 분석 중 오류가 발생했습니다: {e}", "insights": [], "anomalies": [], "recommendations": []}


def _parse_ai_json(raw: str) -> dict:
    text = raw.strip()
    if "```" in text:
        for part in text.split("```"):
            part = part.strip().lstrip("json").strip()
            if part.startswith("{"):
                text = part
                break
    start, end = text.find("{"), text.rfind("}")
    if start != -1 and end != -1:
        text = text[start:end + 1]
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return {"summary": raw[:500], "insights": [], "anomalies": [], "recommendations": []}


def detect_anomalies(df: pd.DataFrame, sales_col, inventory_col, orders_col) -> list:
    anomalies = []
    for col in [sales_col, inventory_col, orders_col]:
        if not col or col not in df.columns or not pd.api.types.is_numeric_dtype(df[col]):
            continue
        series = df[col].dropna()
        if len(series) < 4:
            continue
        mean, std = series.mean(), series.std()
        if std == 0:
            continue
        outliers = series[abs(series - mean) > 3 * std]
        if not outliers.empty:
            anomalies.append({
                "column": col, "count": len(outliers),
                "values": outliers.tolist()[:5], "mean": round(float(mean), 2),
            })
        if col == inventory_col:
            low = series[series < mean * 0.2]
            if not low.empty:
                anomalies.append({"column": col, "type": "low_stock", "count": len(low)})
    return anomalies


# ── 차트 상세 데이터 (기간·날짜 필터) ─────────────────────────────────

def get_chart_data(
    filepath: str,
    detected: dict,
    chart_key: str,
    period: str = "day",
    start_date=None,
    end_date=None,
) -> dict:
    df = load_sheet(filepath)
    df = _preprocess_df(df)

    date_col      = detected.get("date")
    sales_col     = detected.get("sales")
    inventory_col = detected.get("inventory")
    orders_col    = detected.get("orders")
    product_col   = detected.get("product")

    val_col = {
        "sales_trend":     sales_col,
        "inventory_status": inventory_col,
        "orders_trend":    orders_col,
        "product_sales":   sales_col,
    }.get(chart_key)
    if val_col is None and chart_key == "general":
        val_col = next(
            (c for c in df.columns if pd.api.types.is_numeric_dtype(df[c])), None
        )

    # 상품별 차트: 날짜 필터 없이 재집계
    if chart_key == "product_sales":
        if not product_col or not val_col:
            return {"labels": [], "data": []}
        grp = df.groupby(product_col)[val_col].sum().nlargest(10)
        return {
            "labels": grp.index.astype(str).tolist(),
            "data":   [round(float(v)) for v in grp],
        }

    if not date_col or not val_col:
        return {"labels": [], "data": []}

    df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
    df = df.dropna(subset=[date_col]).sort_values(date_col)

    if start_date:
        df = df[df[date_col] >= pd.to_datetime(start_date)]
    if end_date:
        df = df[df[date_col] <= pd.to_datetime(end_date)]

    if df.empty:
        return {"labels": [], "data": []}

    if period == "month":
        df = df.copy()
        df["_period"] = df[date_col].dt.to_period("M").astype(str)
    elif period == "week":
        df = df.copy()
        df["_period"] = df[date_col].dt.to_period("W").astype(str)
    else:
        df = df.copy()
        df["_period"] = df[date_col].dt.date.astype(str)

    grp = df.groupby("_period")[val_col].sum()
    return {
        "labels": grp.index.tolist(),
        "data":   [round(float(v)) for v in grp],
    }


# ── 차트 엑셀 내보내기 ───────────────────────────────────────────────

def export_chart_to_excel(labels: list, data: list, title: str) -> bytes:
    output = BytesIO()
    wb = xlsxwriter.Workbook(output)
    bold    = wb.add_format({"bold": True, "bg_color": "#4472C4", "font_color": "white", "border": 1})
    normal  = wb.add_format({"border": 1})
    num_fmt = wb.add_format({"border": 1, "num_format": "#,##0"})

    sheet_name = (title or "차트 데이터")[:31]
    ws = wb.add_worksheet(sheet_name)
    ws.set_column("A:A", 28)
    ws.set_column("B:B", 20)
    ws.write(0, 0, "날짜 / 항목", bold)
    ws.write(0, 1, title, bold)

    for i, (label, val) in enumerate(zip(labels, data), 1):
        ws.write(i, 0, str(label), normal)
        try:
            ws.write(i, 1, float(val), num_fmt)
        except (ValueError, TypeError):
            ws.write(i, 1, str(val), normal)

    wb.close()
    output.seek(0)
    return output.read()


# ── 엑셀 내보내기 ────────────────────────────────────────────────────

def export_to_excel(analysis_result: dict, original_filepath: str) -> bytes:
    output = BytesIO()
    wb = xlsxwriter.Workbook(output)

    bold    = wb.add_format({"bold": True, "bg_color": "#4472C4", "font_color": "white", "border": 1})
    normal  = wb.add_format({"border": 1})
    header  = wb.add_format({"bold": True, "font_size": 14})
    section = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1})

    ws = wb.add_worksheet("AI 분석 요약")
    ws.set_column("A:A", 20)
    ws.set_column("B:B", 80)

    ai  = analysis_result.get("ai", {})
    row = 0
    ws.write(row, 0, "AI 분석 결과", header); row += 2
    ws.write(row, 0, "전체 요약", section)
    ws.write(row, 1, ai.get("summary", ""), normal); row += 2
    ws.write(row, 0, "핵심 인사이트", section); row += 1
    for item in ai.get("insights", []):
        ws.write(row, 1, f"• {item}", normal); row += 1
    row += 1
    ws.write(row, 0, "이상값 감지", section); row += 1
    for item in ai.get("anomalies", []):
        ws.write(row, 1, f"• {item}", normal); row += 1
    row += 1
    ws.write(row, 0, "조언", section); row += 1
    for item in ai.get("recommendations", []):
        ws.write(row, 1, f"• {item}", normal); row += 1

    ws2 = wb.add_worksheet("통계 분석")
    ws2.set_column("A:A", 20)
    ws2.set_column("B:F", 15)
    for ci, label in enumerate(["컬럼", "평균", "최대값", "최소값", "합계", "표준편차"]):
        ws2.write(0, ci, label, bold)
    for i, (col, s) in enumerate(analysis_result.get("stats", {}).items(), 1):
        for ci, k in enumerate(["", "mean", "max", "min", "sum", "std"]):
            ws2.write(i, ci, col if ci == 0 else s.get(k, ""), normal)

    try:
        df_orig = load_file(original_filepath)
        ws3 = wb.add_worksheet("원본 데이터")
        for ci, col in enumerate(df_orig.columns):
            ws3.write(0, ci, col, bold)
            ws3.set_column(ci, ci, 15)
        for ri, row_data in enumerate(df_orig.itertuples(index=False), 1):
            for ci, val in enumerate(row_data):
                ws3.write(ri, ci, str(val) if pd.notna(val) else "", normal)
    except Exception:
        pass

    wb.close()
    output.seek(0)
    return output.read()
