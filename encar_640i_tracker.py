import os
import time
import random
from datetime import datetime
import requests
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ==========================================
# 1. 경로 및 검색 설정
# ==========================================
BASE_DIR = r"C:\Users\HyunSoo\OneDrive\Desktop\encar_640i_GitHub"
EXCEL_FILE = os.path.join(BASE_DIR, "BMW_640i_GT_트래커.xlsx")
HTML_FILE = os.path.join(BASE_DIR, "index.html")

LIST_API_URL = "https://api.encar.com/search/car/list/general?count=true&q=(And.Hidden.N._.(C.CarType.N._.(C.Manufacturer.BMW._.(C.ModelGroup.%EA%B7%B8%EB%9E%80%ED%88%AC%EB%A6%AC%EC%8A%A4%EB%AA%A8+(GT_)._.(C.Model.6%EC%8B%9C%EB%A6%AC%EC%A6%88+GT+(G32_)._.(C.BadgeGroup.%EA%B0%80%EC%86%94%EB%A6%B0+4WD._.Badge.640i+xDrive+M+%EC%8A%A4%ED%8F%AC%EC%B8%A0.)))))_.Year.range(202209..).)&sr=%7CModifiedDate%7C0%7C100"

DETAIL_API_URL = "https://api.encar.com/v1/readside/vehicle/{car_id}"
INSURANCE_API_URL = "https://api.encar.com/v1/readside/record/vehicle/{car_id}/open?vehicleNo={car_no}"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
    "Referer": "https://www.encar.com/",
}

REQUIRED_OPTIONS = {
    "오디오(HK/B&W)": ["바워스", "B&W", "BOWERS", "하만카돈", "하만"],
    "서라운드뷰": ["서라운드", "어라운드뷰", "360"],
    "무선충전": ["무선충전", "무선 충전"],
    "트렁크킥모션": ["킥모션", "킥 모션", "스마트트렁크", "핸즈프리"],
    "리모트파킹": ["리모트파킹", "리모트 파킹", "디스플레이키", "원격주차"],
    "2열전동블라인드": ["전동블라인드", "전동 블라인드", "전동커튼", "선블라인드", "롤러블라인드"],
    "소프트클로징": ["소프트클로징", "소프트 클로징", "소프트도어", "압축도어"],
}

TIRE_KEYWORDS = ["P ZERO", "PIRELLI", "피렐리", "Continental", "컨티넨탈", "미쉐린", "MICHELIN", "한국", "금호", "던롭", "브릿지스톤"]
MANUAL_PRESERVE_COLS = ["보증기한", "타이어", "비고"]


# ==========================================
# 2. 상세·옵션·보험이력 수집 함수
# ==========================================
def extract_tire(text):
    upper = text.upper()
    for kw in TIRE_KEYWORDS:
        if kw.upper() in upper:
            return kw
    return ""


def fetch_insurance(car_id, car_no):
    if not car_no:
        return "", "", "", ""
    try:
        res = requests.get(
            INSURANCE_API_URL.format(car_id=car_id, car_no=car_no),
            headers=HEADERS,
            timeout=8,
        )
        if res.status_code != 200:
            return "", "", "", ""
        data = res.json()

        owner_cnt = data.get("ownerChangeCnt")
        owner_str = "1인신조" if owner_cnt == 0 else (f"{owner_cnt}회" if owner_cnt is not None else "")

        my_acc = data.get("myAccidentCnt", 0) or 0
        other_acc = data.get("otherAccidentCnt", 0) or 0
        total_acc = my_acc + other_acc
        acc_str = "완전무사고" if total_acc == 0 else f"{total_acc}회"

        first_cost, first_date = "", ""
        accidents = data.get("accidents", [])
        if accidents:
            acc0 = accidents[0]
            cost = (acc0.get("partCost", 0) or 0) + (acc0.get("laborCost", 0) or 0) + (acc0.get("paintingCost", 0) or 0)
            first_cost = cost if cost > 0 else "미정"
            raw_date = str(acc0.get("date", ""))
            first_date = f"{raw_date[:4]}-{raw_date[4:6]}-{raw_date[6:8]}" if len(raw_date) == 8 else raw_date

        return owner_str, acc_str, first_cost, first_date
    except Exception:
        return "", "", "", ""


def fetch_detail(car_id):
    try:
        res = requests.get(DETAIL_API_URL.format(car_id=car_id), headers=HEADERS, timeout=10)
        if res.status_code != 200:
            return {}
        data = res.json()

        ad_text = data.get("advertisement", {}).get("text", "") or ""
        options_str = str(data.get("options", {}))
        combined = (ad_text + " " + options_str).upper()

        matched_opts = [
            opt_name for opt_name, kws in REQUIRED_OPTIONS.items()
            if any(kw.upper() in combined for kw in kws)
        ]

        car_no = (data.get("vehicleNo", "") or "").strip()
        color = data.get("spec", {}).get("colorName", "")
        tire = extract_tire(ad_text)

        notes = []
        if "1인" in ad_text:
            notes.append("1인차주")
        if "바워스" in ad_text or "B&W" in combined:
            notes.append("B&W오디오")
        if "보증" in ad_text:
            notes.append("보증언급")

        owner_str, acc_str, acc_cost, acc_date = fetch_insurance(car_id, car_no)

        return {
            "차량번호": car_no,
            "색상": color,
            "타이어": tire,
            "소유자 변경 횟수": owner_str,
            "보험이력 횟수": acc_str,
            "보험처리1 금액": acc_cost,
            "보험처리1 사고일": acc_date,
            "감지옵션": ", ".join(matched_opts),
            "비고": ", ".join(notes),
        }
    except Exception:
        return {}


def deduplicate_by_car_no(df):
    """차량번호 기준 중복 제거 (보험이력 공개 > 옵션 풍부 > 낮은 가격 우선)"""
    if df.empty:
        return df

    df = df.copy().fillna("")
    # 차량번호가 비어있으면 매물ID를 임시 키로 사용해 서로 합쳐지지 않게 함
    df["_key"] = df.apply(
        lambda r: str(r["차량번호"]).strip() if str(r["차량번호"]).strip() else f"ID_{r['매물ID']}",
        axis=1,
    )
    df["_has_ins"] = df["보험이력 횟수"].astype(str).str.strip().ne("").astype(int)
    df["_has_owner"] = df["소유자 변경 횟수"].astype(str).str.strip().ne("").astype(int)
    df["_opt_len"] = df["감지옵션"].astype(str).str.len()
    df["_price_num"] = pd.to_numeric(df["가격(만원)"], errors="coerce").fillna(999999)

    df = df.sort_values(
        by=["_key", "_has_ins", "_has_owner", "_opt_len", "_price_num"],
        ascending=[True, False, False, False, True],
    )
    before_cnt = len(df)
    df = df.drop_duplicates(subset=["_key"], keep="first")
    removed = before_cnt - len(df)
    if removed > 0:
        print(f"  -> 중복 매물 {removed}건 제거 완료 (남은 매물 {len(df)}건)")

    return df.drop(columns=["_key", "_has_ins", "_has_owner", "_opt_len", "_price_num"]).reset_index(drop=True)


def fetch_current_listings():
    print(f"[{datetime.now().strftime('%H:%M:%S')}] 엔카 매물 수집 시작...")
    res = requests.get(LIST_API_URL, headers=HEADERS, timeout=15)
    res.raise_for_status()
    items = res.json().get("SearchResults", [])
    print(f"총 {len(items)}건 발견. 상세 정보 조회 중...")

    today = datetime.now().strftime("%Y-%m-%d")
    records = []

    for idx, item in enumerate(items, 1):
        car_id = str(item.get("Id", ""))
        if not car_id:
            continue

        time.sleep(random.uniform(1.0, 2.0))
        d = fetch_detail(car_id)

        year_raw = str(item.get("Year", ""))
        year_fmt = f"{year_raw[2:4]}/{year_raw[4:6]}" if len(year_raw) >= 6 else year_raw

        records.append({
            "상태": "신규",
            "등록일": today,
            "연식(년/월)": year_fmt,
            "보증기한": "",
            "차량번호": d.get("차량번호", ""),
            "주행거리(km)": int(item.get("Mileage", 0)),
            "가격(만원)": int(item.get("Price", 0)),
            "가격변동": 0,
            "색상": d.get("색상", ""),
            "지역": item.get("OfficeCityState", ""),
            "타이어": d.get("타이어", ""),
            "소유자 변경 횟수": d.get("소유자 변경 횟수", ""),
            "보험이력 횟수": d.get("보험이력 횟수", ""),
            "보험처리1 금액": d.get("보험처리1 금액", ""),
            "보험처리1 사고일": d.get("보험처리1 사고일", ""),
            "감지옵션": d.get("감지옵션", ""),
            "비고": d.get("비고", ""),
            "매물ID": car_id,
            "링크": f"https://fem.encar.com/cars/detail/{car_id}",
        })
        print(f"  ({idx}/{len(items)}) {d.get('차량번호', car_id)} | {year_fmt} | {item.get('Price', 0)}만원")

    return deduplicate_by_car_no(pd.DataFrame(records))


# ==========================================
# 3. 기존 엑셀과 병합 (차량번호 기준 + 메모 보존)
# ==========================================
def make_key(row):
    car_no = str(row.get("차량번호", "")).strip()
    return car_no if car_no else f"ID_{row.get('매물ID', '')}"


def merge_with_history(new_df):
    if not os.path.exists(EXCEL_FILE):
        return new_df

    try:
        old_df = pd.read_excel(EXCEL_FILE, sheet_name="전체 이력", dtype={"매물ID": str})
    except Exception:
        return new_df

    # 기존 엑셀에 남아있던 중복 행도 먼저 정리
    old_df = deduplicate_by_car_no(old_df)
    old_df["_key"] = old_df.apply(make_key, axis=1)
    new_df = new_df.copy()
    new_df["_key"] = new_df.apply(make_key, axis=1)

    new_map = {row["_key"]: row.to_dict() for _, row in new_df.iterrows()}
    old_keys = set(old_df["_key"])

    updated_rows = []

    for _, old_row in old_df.iterrows():
        key = old_row["_key"]
        row_dict = old_row.to_dict()
        row_dict.pop("_key", None)

        if key in new_map:
            new_row = new_map[key]
            old_price = int(float(row_dict.get("가격(만원)", 0) or 0))
            new_price = int(float(new_row.get("가격(만원)", 0) or 0))

            if new_price != old_price:
                row_dict["가격변동"] = new_price - old_price
                row_dict["가격(만원)"] = new_price
                row_dict["상태"] = "가격하락" if new_price < old_price else "가격상승"
            else:
                row_dict["상태"] = "판매중"

            # 링크/매물ID 및 보험이력은 최신 정보로 보강
            row_dict["매물ID"] = new_row["매물ID"]
            row_dict["링크"] = new_row["링크"]
            for col in ["소유자 변경 횟수", "보험이력 횟수", "보험처리1 금액", "보험처리1 사고일", "감지옵션"]:
                if str(new_row.get(col, "")).strip():
                    row_dict[col] = new_row[col]

            # 수동 입력 컬럼(보증기한/타이어/비고)은 비어있을 때만 채움
            for col in MANUAL_PRESERVE_COLS:
                if not str(row_dict.get(col, "")).strip() and str(new_row.get(col, "")).strip():
                    row_dict[col] = new_row[col]
        else:
            row_dict["상태"] = "판매완료"

        updated_rows.append(row_dict)

    for _, new_row in new_df.iterrows():
        if new_row["_key"] not in old_keys:
            d = new_row.to_dict()
            d.pop("_key", None)
            updated_rows.append(d)

    result_df = pd.DataFrame(updated_rows)
    status_order = {"신규": 0, "가격하락": 1, "가격상승": 2, "판매중": 3, "판매완료": 4}
    result_df["_sort"] = result_df["상태"].map(status_order).fillna(5)
    result_df = result_df.sort_values(by=["_sort", "가격(만원)"], ascending=[True, True])
    return result_df.drop(columns=["_sort"]).reset_index(drop=True)


# ==========================================
# 4. 엑셀 및 HTML 저장
# ==========================================
def write_sheet(ws, df):
    headers = list(df.columns)
    ws.append(headers)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    fills = {
        "신규": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
        "가격하락": PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"),
        "판매완료": PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid"),
    }
    sold_font = Font(color="808080")
    link_font = Font(color="0563C1", underline="single")

    for r_idx, row in enumerate(df.itertuples(index=False), start=2):
        vals = list(row)
        ws.append(vals)
        status = vals[headers.index("상태")]
        row_fill = fills.get(status)

        for c_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            col_name = headers[c_idx - 1]
            if row_fill:
                cell.fill = row_fill
            if status == "판매완료":
                cell.font = sold_font
            if col_name in ("주행거리(km)", "가격(만원)", "가격변동", "보험처리1 금액") and isinstance(val, (int, float)):
                cell.number_format = "#,##0"
            if col_name == "링크" and val:
                cell.hyperlink = val
                cell.value = "매물 보기"
                cell.font = link_font
                cell.alignment = Alignment(horizontal="center")

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"
    for col_idx, col_name in enumerate(headers, start=1):
        width = 30 if col_name in ("감지옵션", "비고") else 14
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def save_to_excel(all_df):
    os.makedirs(BASE_DIR, exist_ok=True)
    wb = Workbook()

    ws_active = wb.active
    ws_active.title = "현재 판매중"
    write_sheet(ws_active, all_df[all_df["상태"] != "판매완료"].copy())

    ws_all = wb.create_sheet(title="전체 이력")
    write_sheet(ws_all, all_df)

    ws_ref = wb.create_sheet(title="옵션 체크기준")
    ref_rows = [
        ["BMW 640i xDrive M스포츠 (2022년 9월 이후 출고 차량)"],
        ["반도체 수급 이슈로 빠진 옵션 없으려면 아래 7가지 확인"],
        ["1. 하만카돈 스피커 (바워스 앤 윌킨스 있으면 더 좋음)"],
        ["2. 서라운드 뷰"],
        ["3. 스마트폰 무선충전"],
        ["4. 트렁크 킥모션"],
        ["5. 리모트 파킹"],
        ["6. 2열 전동 블라인드"],
        ["7. 소프트 도어 클로징"],
    ]
    for r in ref_rows:
        ws_ref.append(r)
    ws_ref.column_dimensions["A"].width = 55

    wb.save(EXCEL_FILE)
    print(f"[{datetime.now().strftime('%H:%M:%S')}] 엑셀 저장 완료: {EXCEL_FILE}")


def save_to_html(all_df):
    records_json = all_df.fillna("").to_json(orient="records", force_ascii=False)
    updated_at = datetime.now().strftime("%Y-%m-%d %H:%M")

    html = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8">
<title>BMW 640i GT 매물 대시보드</title>
<style>
  body {{ font-family: 'Malgun Gothic', -apple-system, sans-serif; margin: 20px; background: #f4f6f9; color: #222; }}
  .header {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: 16px; }}
  .header h1 {{ margin: 0; font-size: 22px; color: #1f4e78; }}
  .meta {{ font-size: 13px; color: #666; }}
  .controls {{ display: flex; gap: 10px; flex-wrap: wrap; margin-bottom: 14px; background: #fff; padding: 12px; border-radius: 8px; box-shadow: 0 1px 3px rgba(0,0,0,0.08); }}
  .controls button {{ padding: 6px 12px; border: 1px solid #ccc; background: #fff; border-radius: 6px; cursor: pointer; font-size: 13px; }}
  .controls button.active {{ background: #1f4e78; color: #fff; border-color: #1f4e78; }}
  .controls input, .controls select {{ padding: 6px 10px; border: 1px solid #ccc; border-radius: 6px; font-size: 13px; }}
  .table-wrap {{ overflow-x: auto; background: #fff; border-radius: 8px; box-shadow: 0 1px 4px rgba(0,0,0,0.1); }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; white-space: nowrap; }}
  th {{ background: #1f4e78; color: #fff; padding: 10px 8px; text-align: center; position: sticky; top: 0; }}
  td {{ padding: 8px; border-bottom: 1px solid #eee; text-align: center; }}
  tr.신규 {{ background: #fff9e6; }}
  tr.가격하락 {{ background: #edf3fc; }}
  tr.판매완료 {{ background: #f2f2f2; color: #888; }}
  .badge {{ display: inline-block; padding: 2px 7px; border-radius: 10px; font-size: 11px; font-weight: bold; }}
  .b-신규 {{ background: #f59f00; color: #fff; }}
  .b-가격하락 {{ background: #1c7ed6; color: #fff; }}
  .b-판매중 {{ background: #37b24d; color: #fff; }}
  .b-판매완료 {{ background: #adb5bd; color: #fff; }}
  .opt-tag {{ display: inline-block; background: #e7f5ff; color: #1971c2; padding: 2px 6px; border-radius: 4px; font-size: 11px; margin: 1px; }}
  .price-down {{ color: #1c7ed6; font-weight: bold; font-size: 11px; }}
  a.btn-link {{ display: inline-block; padding: 4px 8px; background: #1f4e78; color: #fff; text-decoration: none; border-radius: 4px; font-size: 12px; }}
  a.btn-link:hover {{ background: #163856; }}
</style>
</head>
<body>
  <div class="header">
    <h1>BMW 640i xDrive M스포츠 (2022.09~) 매물 트래커</h1>
    <div class="meta">최종 업데이트: {updated_at} | 총 <span id="cnt">0</span>대 표시</div>
  </div>
  <div class="controls">
    <button class="active" onclick="setFilter('active', this)">판매중 전체</button>
    <button onclick="setFilter('신규', this)">신규</button>
    <button onclick="setFilter('가격하락', this)">가격하락</button>
    <button onclick="setFilter('판매완료', this)">판매완료</button>
    <button onclick="setFilter('all', this)">전체 이력</button>
    <input type="text" id="search" placeholder="차량번호/색상/지역/옵션 검색..." oninput="render()">
    <select id="sort" onchange="render()">
      <option value="price_asc">가격 낮은순</option>
      <option value="price_desc">가격 높은순</option>
      <option value="mileage_asc">주행거리 짧은순</option>
      <option value="year_desc">연식 최신순</option>
    </select>
  </div>
  <div class="table-wrap">
    <table>
      <thead>
        <tr>
          <th>상태</th><th>등록일</th><th>연식</th><th>보증기한</th><th>차량번호</th>
          <th>주행거리(km)</th><th>가격(만원)</th><th>색상</th><th>지역</th>
          <th>타이어</th><th>소유자변경</th><th>보험이력</th><th>보험처리1 금액</th>
          <th>사고일</th><th>감지된 필수옵션</th><th>비고</th><th>엔카</th>
        </tr>
      </thead>
      <tbody id="tbody"></tbody>
    </table>
  </div>
<script>
  const DATA = {records_json};
  let currentFilter = 'active';
  function setFilter(f, btn) {{
    currentFilter = f;
    document.querySelectorAll('.controls button').forEach(b => b.classList.remove('active'));
    btn.classList.add('active');
    render();
  }}
  function fmtNum(v) {{ return (v === '' || v === null || isNaN(Number(v))) ? v : Number(v).toLocaleString(); }}
  function render() {{
    const q = document.getElementById('search').value.toLowerCase();
    const sort = document.getElementById('sort').value;
    let rows = DATA.filter(r => {{
      if (currentFilter === 'active' && r['상태'] === '판매완료') return false;
      if (['신규','가격하락','판매완료'].includes(currentFilter) && r['상태'] !== currentFilter) return false;
      if (q && !JSON.stringify(r).toLowerCase().includes(q)) return false;
      return true;
    }});
    rows.sort((a, b) => {{
      if (sort === 'price_asc') return Number(a['가격(만원)']) - Number(b['가격(만원)']);
      if (sort === 'price_desc') return Number(b['가격(만원)']) - Number(a['가격(만원)']);
      if (sort === 'mileage_asc') return Number(a['주행거리(km)']) - Number(b['주행거리(km)']);
      if (sort === 'year_desc') return String(b['연식(년/월)']).localeCompare(String(a['연식(년/월)']));
      return 0;
    }});
    document.getElementById('cnt').textContent = rows.length;
    document.getElementById('tbody').innerHTML = rows.map(r => {{
      const diff = Number(r['가격변동'] || 0);
      const diffHtml = diff < 0 ? `<div class="price-down">(${{diff.toLocaleString()}})</div>` : '';
      const opts = (r['감지옵션'] || '').split(',').filter(Boolean).map(o => `<span class="opt-tag">${{o.trim()}}</span>`).join('');
      return `<tr class="${{r['상태']}}">
        <td><span class="badge b-${{r['상태']}}">${{r['상태']}}</span></td>
        <td>${{r['등록일']}}</td>
        <td>${{r['연식(년/월)']}}</td>
        <td>${{r['보증기한']}}</td>
        <td><b>${{r['차량번호']}}</b></td>
        <td>${{fmtNum(r['주행거리(km)'])}}</td>
        <td><b>${{fmtNum(r['가격(만원)'])}}</b>${{diffHtml}}</td>
        <td>${{r['색상']}}</td>
        <td>${{r['지역']}}</td>
        <td>${{r['타이어']}}</td>
        <td>${{r['소유자 변경 횟수']}}</td>
        <td>${{r['보험이력 횟수']}}</td>
        <td>${{fmtNum(r['보험처리1 금액'])}}</td>
        <td>${{r['보험처리1 사고일']}}</td>
        <td style="white-space:normal;min-width:180px;text-align:left;">${{opts}}</td>
        <td>${{r['비고']}}</td>
        <td><a class="btn-link" href="${{r['링크']}}" target="_blank">보기</a></td>
      </tr>`;
    }}).join('');
  }}
  render();
</script>
</body>
</html>"""

    with open(HTML_FILE, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[{datetime.now().strftime('%H:%M:%S')}] HTML 대시보드 저장 완료: {HTML_FILE}")


# ==========================================
# 5. 실행
# ==========================================
if __name__ == "__main__":
    try:
        today_df = fetch_current_listings()
        if today_df.empty:
            print("수집된 매물이 없습니다. LIST_API_URL을 확인해 주세요.")
        else:
            merged_df = merge_with_history(today_df)
            save_to_excel(merged_df)
            save_to_html(merged_df)
    except Exception as e:
        print(f"오류 발생: {e}")