import pandas as pd
import json
import os
import anthropic
from io import BytesIO
import xlsxwriter

client = anthropic.Anthropic(api_key=os.environ.get("ANTHROPIC_API_KEY"))

SALES_KEYWORDS = ["매출", "매출액", "판매", "판매금액", "revenue", "sales", "amount", "금액", "합계", "총액"]
INVENTORY_KEYWORDS = ["재고", "재고량", "수량", "재고수량", "inventory", "stock", "qty", "quantity"]
ORDER_KEYWORDS = ["주문", "주문수", "주문량", "order", "orders", "건수", "주문건"]
DATE_KEYWORDS = ["날짜", "일자", "date", "월", "분기", "연도", "기간", "year", "month", "week"]
PRODUCT_KEYWORDS = ["상품", "제품", "품목", "품명", "product", "item", "name", "이름", "상품명", "제품명"]


def detect_column_type(col_name: str, series: pd.Series) -> str:
    col_lower = col_name.lower()
    for kw in DATE_KEYWORDS:
        if kw in col_lower:
            return "date"
    for kw in SALES_KEYWORDS:
        if kw in col_lower:
            return "sales"
    for kw in INVENTORY_KEYWORDS:
        if kw in col_lower:
            return "inventory"
    for kw in ORDER_KEYWORDS:
        if kw in col_lower:
            return "orders"
    for kw in PRODUCT_KEYWORDS:
        if kw in col_lower:
            return "product"
    if pd.api.types.is_numeric_dtype(series):
        return "numeric"
    return "text"


def load_file(filepath: str) -> pd.DataFrame:
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".csv":
        for enc in ["utf-8", "cp949", "euc-kr"]:
            try:
                return pd.read_csv(filepath, encoding=enc)
            except UnicodeDecodeError:
                continue
        raise ValueError("CSV 파일 인코딩을 인식할 수 없습니다.")
    elif ext in [".xlsx", ".xls"]:
        return pd.read_excel(filepath)
    else:
        raise ValueError(f"지원하지 않는 파일 형식입니다: {ext}")


def analyze_data(filepath: str) -> dict:
    df = load_file(filepath)
    df = df.dropna(how="all").reset_index(drop=True)

    col_types = {col: detect_column_type(col, df[col]) for col in df.columns}

    date_col = next((c for c, t in col_types.items() if t == "date"), None)
    sales_col = next((c for c, t in col_types.items() if t == "sales"), None)
    inventory_col = next((c for c, t in col_types.items() if t == "inventory"), None)
    orders_col = next((c for c, t in col_types.items() if t == "orders"), None)
    product_col = next((c for c, t in col_types.items() if t == "product"), None)

    if date_col:
        try:
            df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
            df = df.sort_values(date_col)
        except Exception:
            pass

    stats = {}
    for col in df.columns:
        if pd.api.types.is_numeric_dtype(df[col]):
            stats[col] = {
                "mean": round(float(df[col].mean()), 2),
                "max": round(float(df[col].max()), 2),
                "min": round(float(df[col].min()), 2),
                "sum": round(float(df[col].sum()), 2),
                "std": round(float(df[col].std()), 2),
            }

    charts = {}

    if date_col and sales_col:
        chart_df = df[[date_col, sales_col]].dropna()
        chart_df[date_col] = chart_df[date_col].astype(str)
        charts["sales_trend"] = {
            "labels": chart_df[date_col].tolist(),
            "data": chart_df[sales_col].tolist(),
            "title": f"{sales_col} 추이",
        }

    if date_col and inventory_col:
        chart_df = df[[date_col, inventory_col]].dropna()
        chart_df[date_col] = chart_df[date_col].astype(str)
        charts["inventory_status"] = {
            "labels": chart_df[date_col].tolist(),
            "data": chart_df[inventory_col].tolist(),
            "title": f"{inventory_col} 현황",
        }

    if date_col and orders_col:
        chart_df = df[[date_col, orders_col]].dropna()
        chart_df[date_col] = chart_df[date_col].astype(str)
        charts["orders_trend"] = {
            "labels": chart_df[date_col].tolist(),
            "data": chart_df[orders_col].tolist(),
            "title": f"{orders_col} 추이",
        }

    if product_col and sales_col:
        grp = df.groupby(product_col)[sales_col].sum().nlargest(10)
        charts["product_sales"] = {
            "labels": grp.index.astype(str).tolist(),
            "data": grp.tolist(),
            "title": f"상품별 {sales_col} TOP 10",
        }

    if not charts:
        numeric_cols = [c for c, t in col_types.items() if t == "numeric" or t == "sales"]
        if len(numeric_cols) >= 1:
            col = numeric_cols[0]
            if date_col:
                chart_df = df[[date_col, col]].dropna()
                chart_df[date_col] = chart_df[date_col].astype(str)
                charts["general"] = {
                    "labels": chart_df[date_col].tolist(),
                    "data": chart_df[col].tolist(),
                    "title": f"{col} 추이",
                }

    preview = df.head(10).fillna("").astype(str).to_dict(orient="records")

    summary_for_ai = {
        "rows": len(df),
        "columns": list(df.columns),
        "col_types": col_types,
        "stats": stats,
        "preview": df.head(5).fillna("").to_string(),
    }

    ai_result = get_ai_analysis(summary_for_ai, df, sales_col, inventory_col, orders_col)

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
            "date": date_col,
            "sales": sales_col,
            "inventory": inventory_col,
            "orders": orders_col,
            "product": product_col,
        },
    }


def get_ai_analysis(summary: dict, df: pd.DataFrame, sales_col, inventory_col, orders_col) -> dict:
    anomalies = detect_anomalies(df, sales_col, inventory_col, orders_col)

    prompt = f"""당신은 비즈니스 데이터 분석 전문가입니다. 다음 데이터를 분석하고 한국어로 답해주세요.

## 데이터 기본 정보
- 행 수: {summary['rows']}
- 컬럼: {', '.join(summary['columns'])}
- 감지된 컬럼 유형: {json.dumps(summary['col_types'], ensure_ascii=False)}

## 통계 요약
{json.dumps(summary['stats'], ensure_ascii=False, indent=2)}

## 데이터 미리보기 (처음 5행)
{summary['preview']}

## 이상값 감지 결과
{json.dumps(anomalies, ensure_ascii=False, indent=2)}

다음 형식의 JSON으로만 응답해주세요 (다른 텍스트 없이):
{{
  "summary": "데이터 전체 요약 (3-4문장)",
  "insights": ["핵심 인사이트 1", "핵심 인사이트 2", "핵심 인사이트 3"],
  "anomalies": ["이상값 설명 1", "이상값 설명 2"],
  "recommendations": ["권장 조치 1", "권장 조치 2", "권장 조치 3"],
  "data_quality": "데이터 품질 평가 (좋음/보통/나쁨 중 하나와 이유)"
}}"""

    try:
        message = client.messages.create(
            model="claude-sonnet-4-6",
            max_tokens=1024,
            messages=[{"role": "user", "content": prompt}],
        )
        raw = message.content[0].text.strip()
        if raw.startswith("```"):
            raw = raw.split("```")[1]
            if raw.startswith("json"):
                raw = raw[4:]
        return json.loads(raw)
    except json.JSONDecodeError:
        return {
            "summary": raw,
            "insights": [],
            "anomalies": [],
            "recommendations": [],
            "data_quality": "분석 완료",
        }
    except Exception as e:
        return {
            "summary": f"AI 분석 중 오류가 발생했습니다: {str(e)}",
            "insights": [],
            "anomalies": [],
            "recommendations": [],
            "data_quality": "분석 불가",
        }


def detect_anomalies(df: pd.DataFrame, sales_col, inventory_col, orders_col) -> list:
    anomalies = []
    for col in [sales_col, inventory_col, orders_col]:
        if col and col in df.columns and pd.api.types.is_numeric_dtype(df[col]):
            series = df[col].dropna()
            if len(series) < 3:
                continue
            mean = series.mean()
            std = series.std()
            if std == 0:
                continue
            outliers = series[abs(series - mean) > 3 * std]
            if not outliers.empty:
                anomalies.append({
                    "column": col,
                    "count": len(outliers),
                    "values": outliers.tolist()[:5],
                    "mean": round(float(mean), 2),
                    "std": round(float(std), 2),
                })
            if col == inventory_col:
                low_stock = series[series < series.mean() * 0.2]
                if not low_stock.empty:
                    anomalies.append({
                        "column": col,
                        "type": "low_stock",
                        "count": len(low_stock),
                        "message": "재고 20% 미만 항목 존재",
                    })
    return anomalies


def export_to_excel(analysis_result: dict, original_filepath: str) -> bytes:
    output = BytesIO()
    workbook = xlsxwriter.Workbook(output)

    bold = workbook.add_format({"bold": True, "bg_color": "#4472C4", "font_color": "white", "border": 1})
    normal = workbook.add_format({"border": 1})
    header = workbook.add_format({"bold": True, "font_size": 14})
    section = workbook.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1})

    ws_summary = workbook.add_worksheet("AI 분석 요약")
    ws_summary.set_column("A:A", 20)
    ws_summary.set_column("B:B", 80)

    ai = analysis_result.get("ai", {})
    row = 0
    ws_summary.write(row, 0, "AI 분석 결과", header)
    row += 2

    ws_summary.write(row, 0, "전체 요약", section)
    ws_summary.write(row, 1, ai.get("summary", ""), normal)
    row += 2

    ws_summary.write(row, 0, "핵심 인사이트", section)
    row += 1
    for insight in ai.get("insights", []):
        ws_summary.write(row, 1, f"• {insight}", normal)
        row += 1
    row += 1

    ws_summary.write(row, 0, "이상값 감지", section)
    row += 1
    for anomaly in ai.get("anomalies", []):
        ws_summary.write(row, 1, f"• {anomaly}", normal)
        row += 1
    row += 1

    ws_summary.write(row, 0, "권장 조치", section)
    row += 1
    for rec in ai.get("recommendations", []):
        ws_summary.write(row, 1, f"• {rec}", normal)
        row += 1
    row += 1

    ws_summary.write(row, 0, "데이터 품질", section)
    ws_summary.write(row, 1, ai.get("data_quality", ""), normal)

    ws_stats = workbook.add_worksheet("통계 분석")
    ws_stats.set_column("A:A", 20)
    ws_stats.set_column("B:F", 15)

    ws_stats.write(0, 0, "컬럼", bold)
    ws_stats.write(0, 1, "평균", bold)
    ws_stats.write(0, 2, "최대값", bold)
    ws_stats.write(0, 3, "최소값", bold)
    ws_stats.write(0, 4, "합계", bold)
    ws_stats.write(0, 5, "표준편차", bold)

    stats = analysis_result.get("stats", {})
    for i, (col, stat) in enumerate(stats.items(), 1):
        ws_stats.write(i, 0, col, normal)
        ws_stats.write(i, 1, stat.get("mean", ""), normal)
        ws_stats.write(i, 2, stat.get("max", ""), normal)
        ws_stats.write(i, 3, stat.get("min", ""), normal)
        ws_stats.write(i, 4, stat.get("sum", ""), normal)
        ws_stats.write(i, 5, stat.get("std", ""), normal)

    try:
        df_orig = load_file(original_filepath)
        ws_data = workbook.add_worksheet("원본 데이터")
        for ci, col in enumerate(df_orig.columns):
            ws_data.write(0, ci, col, bold)
            ws_data.set_column(ci, ci, 15)
        for ri, row_data in enumerate(df_orig.itertuples(index=False), 1):
            for ci, val in enumerate(row_data):
                ws_data.write(ri, ci, str(val) if pd.notna(val) else "", normal)
    except Exception:
        pass

    workbook.close()
    output.seek(0)
    return output.read()
