import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date, timedelta
import random

HEADER_FILL = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
ALT_FILL = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")

def thin_border():
    side = Side(style="thin", color="B8CCE4")
    return Border(left=side, right=side, top=side, bottom=side)

def style_sheet(ws, col_widths):
    for col_idx, width in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[1].height = 22
    for row in ws.iter_rows():
        for cell in row:
            cell.border = thin_border()
            if cell.row == 1:
                cell.fill = HEADER_FILL
                cell.font = HEADER_FONT
                cell.alignment = CENTER
            elif cell.row % 2 == 0:
                cell.fill = ALT_FILL

def rand_date(start, end):
    delta = (end - start).days
    return start + timedelta(days=random.randint(0, delta))

# ── 1. 매출데이터.xlsx ──────────────────────────────────────────────────────
def create_sales():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "매출데이터"

    headers = ["날짜", "상품명", "카테고리", "수량", "단가", "매출액", "담당자"]
    ws.append(headers)

    products = [
        ("갤럭시 버즈 Pro", "음향기기", 189000),
        ("애플 에어팟 3세대", "음향기기", 219000),
        ("소니 WH-1000XM5", "음향기기", 389000),
        ("LG 그램 16인치", "노트북", 1890000),
        ("삼성 갤럭시북4", "노트북", 1590000),
        ("아이패드 에어", "태블릿", 979000),
        ("갤럭시 탭 S9", "태블릿", 1099000),
        ("키크론 K8 키보드", "주변기기", 89000),
        ("로지텍 MX Master 3", "주변기기", 129000),
        ("삼성 27인치 모니터", "모니터", 359000),
        ("LG 울트라기어 27GN", "모니터", 429000),
        ("애플 맥북 에어 M3", "노트북", 1590000),
    ]
    staff = ["김민준", "이서연", "박지호", "최수아", "정도윤", "한예린"]
    start = date(2025, 1, 1)
    end = date(2025, 12, 31)

    for _ in range(30):
        d = rand_date(start, end)
        name, cat, price = random.choice(products)
        qty = random.randint(1, 15)
        total = qty * price
        ws.append([d, name, cat, qty, price, total, random.choice(staff)])

    # 정렬
    data_rows = ws["A2:G31"]
    rows = [list(r) for r in ws.iter_rows(min_row=2, max_row=31, values_only=True)]
    rows.sort(key=lambda x: x[0])
    for i, row in enumerate(rows, 2):
        for j, val in enumerate(row, 1):
            ws.cell(row=i, column=j, value=val)

    # 숫자 서식
    for row in ws.iter_rows(min_row=2, max_row=31):
        row[0].number_format = "YYYY-MM-DD"
        row[3].number_format = "#,##0"
        row[4].number_format = "#,##0"
        row[5].number_format = "#,##0"
        row[3].alignment = RIGHT
        row[4].alignment = RIGHT
        row[5].alignment = RIGHT
        row[1].alignment = LEFT
        row[2].alignment = CENTER
        row[6].alignment = CENTER

    style_sheet(ws, [14, 22, 12, 8, 12, 14, 10])
    wb.save("매출데이터.xlsx")
    print("매출데이터.xlsx 생성 완료")

# ── 2. 재고데이터.xlsx ──────────────────────────────────────────────────────
def create_inventory():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "재고데이터"

    headers = ["상품코드", "상품명", "카테고리", "현재재고", "최소재고", "입고일", "공급업체", "재고상태"]
    ws.append(headers)

    items = [
        ("PRD-001", "갤럭시 버즈 Pro", "음향기기", 45, 20, "삼성전자"),
        ("PRD-002", "애플 에어팟 3세대", "음향기기", 12, 15, "애플코리아"),
        ("PRD-003", "소니 WH-1000XM5", "음향기기", 8, 10, "소니코리아"),
        ("PRD-004", "LG 그램 16인치", "노트북", 23, 10, "LG전자"),
        ("PRD-005", "삼성 갤럭시북4", "노트북", 31, 15, "삼성전자"),
        ("PRD-006", "아이패드 에어", "태블릿", 18, 10, "애플코리아"),
        ("PRD-007", "갤럭시 탭 S9", "태블릿", 5, 8, "삼성전자"),
        ("PRD-008", "키크론 K8 키보드", "주변기기", 67, 30, "키크론"),
        ("PRD-009", "로지텍 MX Master 3", "주변기기", 42, 20, "로지텍코리아"),
        ("PRD-010", "삼성 27인치 모니터", "모니터", 14, 10, "삼성전자"),
        ("PRD-011", "LG 울트라기어 27GN", "모니터", 9, 10, "LG전자"),
        ("PRD-012", "애플 맥북 에어 M3", "노트북", 25, 12, "애플코리아"),
        ("PRD-013", "레노버 씽크패드 X1", "노트북", 7, 8, "레노버코리아"),
        ("PRD-014", "마이크로소프트 서피스", "태블릿", 11, 8, "MS코리아"),
        ("PRD-015", "필립스 32인치 모니터", "모니터", 19, 10, "필립스코리아"),
        ("PRD-016", "젠하이저 HD 650", "음향기기", 3, 5, "젠하이저코리아"),
        ("PRD-017", "ASUS ROG 키보드", "주변기기", 33, 15, "ASUS코리아"),
        ("PRD-018", "라이저 DeathAdder", "주변기기", 56, 25, "라이저코리아"),
        ("PRD-019", "화웨이 메이트북 D16", "노트북", 6, 8, "화웨이코리아"),
        ("PRD-020", "벤큐 EX2780Q 모니터", "모니터", 22, 10, "벤큐코리아"),
    ]

    start = date(2025, 1, 1)
    end = date(2025, 12, 1)

    for code, name, cat, stock, min_stock, supplier in items:
        d = rand_date(start, end)
        if stock < min_stock:
            status = "부족"
        elif stock < min_stock * 1.5:
            status = "주의"
        else:
            status = "정상"
        ws.append([code, name, cat, stock, min_stock, d, supplier, status])

    for row in ws.iter_rows(min_row=2, max_row=21):
        row[0].alignment = CENTER
        row[1].alignment = LEFT
        row[2].alignment = CENTER
        row[3].alignment = RIGHT
        row[4].alignment = RIGHT
        row[5].number_format = "YYYY-MM-DD"
        row[5].alignment = CENTER
        row[6].alignment = LEFT
        status_cell = row[7]
        status_cell.alignment = CENTER
        if status_cell.value == "부족":
            status_cell.font = Font(color="FF0000", bold=True)
        elif status_cell.value == "주의":
            status_cell.font = Font(color="FF8C00", bold=True)
        else:
            status_cell.font = Font(color="008000", bold=True)

    style_sheet(ws, [12, 22, 12, 10, 10, 14, 16, 10])
    wb.save("재고데이터.xlsx")
    print("재고데이터.xlsx 생성 완료")

# ── 3. 주문데이터.xlsx ──────────────────────────────────────────────────────
def create_orders():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "주문데이터"

    headers = ["주문번호", "주문일", "고객명", "상품명", "수량", "단가", "금액", "배송지", "상태"]
    ws.append(headers)

    customers = [
        ("김민준", "서울 강남구"),
        ("이서연", "경기 성남시"),
        ("박지호", "부산 해운대구"),
        ("최수아", "인천 연수구"),
        ("정도윤", "대구 수성구"),
        ("한예린", "서울 마포구"),
        ("오승현", "경기 수원시"),
        ("임채원", "대전 유성구"),
        ("신유진", "광주 서구"),
        ("강민서", "서울 송파구"),
        ("윤지훈", "경기 고양시"),
        ("황소희", "충북 청주시"),
    ]
    products = [
        ("갤럭시 버즈 Pro", 189000),
        ("애플 에어팟 3세대", 219000),
        ("소니 WH-1000XM5", 389000),
        ("LG 그램 16인치", 1890000),
        ("삼성 갤럭시북4", 1590000),
        ("아이패드 에어", 979000),
        ("갤럭시 탭 S9", 1099000),
        ("키크론 K8 키보드", 89000),
        ("로지텍 MX Master 3", 129000),
        ("삼성 27인치 모니터", 359000),
    ]
    statuses = ["배송완료", "배송완료", "배송완료", "배송중", "배송중", "주문접수", "취소"]
    start = date(2025, 10, 1)
    end = date(2025, 12, 31)

    for i in range(25):
        order_no = f"ORD-2025-{1001 + i}"
        d = rand_date(start, end)
        cust_name, region = random.choice(customers)
        prod_name, unit_price = random.choice(products)
        qty = random.randint(1, 5)
        amount = qty * unit_price
        status = random.choice(statuses)
        ws.append([order_no, d, cust_name, prod_name, qty, unit_price, amount, region, status])

    # 날짜 정렬
    rows = list(ws.iter_rows(min_row=2, max_row=26, values_only=True))
    rows.sort(key=lambda x: x[1])
    for i, row_data in enumerate(rows, 2):
        for j, val in enumerate(row_data, 1):
            ws.cell(row=i, column=j, value=val)

    for row in ws.iter_rows(min_row=2, max_row=26):
        row[0].alignment = CENTER
        row[1].number_format = "YYYY-MM-DD"
        row[1].alignment = CENTER
        row[2].alignment = CENTER
        row[3].alignment = LEFT
        row[4].alignment = RIGHT
        row[5].alignment = RIGHT
        row[5].number_format = "#,##0"
        row[6].alignment = RIGHT
        row[6].number_format = "#,##0"
        row[7].alignment = LEFT
        status_cell = row[8]
        status_cell.alignment = CENTER
        if status_cell.value == "배송완료":
            status_cell.font = Font(color="008000", bold=True)
        elif status_cell.value == "배송중":
            status_cell.font = Font(color="0070C0", bold=True)
        elif status_cell.value == "취소":
            status_cell.font = Font(color="FF0000", bold=True)
        else:
            status_cell.font = Font(color="FF8C00", bold=True)

    style_sheet(ws, [18, 13, 10, 22, 7, 13, 13, 16, 10])
    wb.save("주문데이터.xlsx")
    print("주문데이터.xlsx 생성 완료")

if __name__ == "__main__":
    create_sales()
    create_inventory()
    create_orders()
    print("\n샘플 파일 3개 생성 완료!")
