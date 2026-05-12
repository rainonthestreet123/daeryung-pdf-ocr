"""
대륭 PDF → Excel (EasyOCR 버전, 무료)
- EasyOCR로 한국어 OCR (Tesseract보다 정확)
- Bounding box 좌표로 행 단위 재구성
- 페이지별 합계 검증 + 사용자 수정 UI
- 초기 1회 모델 다운로드 (~80MB, 몇 분 소요)
"""

import streamlit as st
import pandas as pd
import re
import os
import subprocess
import tempfile
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

try:
    import easyocr
    import cv2
    import numpy as np
    from PIL import Image
except ImportError as e:
    st.error(f"⚠️ 패키지 부족: {e}")
    st.error("requirements.txt: easyocr, opencv-python-headless, pillow, pandas, openpyxl, streamlit")
    st.error("packages.txt: poppler-utils, libgl1")
    st.stop()

st.set_page_config(page_title="대륭 PDF 변환기 (EasyOCR)", layout="wide", page_icon="📄")
st.title("📄 대륭 운반비 PDF → Excel")
st.caption("EasyOCR 한국어 인식 + 사용자 검토 (API 비용 없음)")


# ── EasyOCR Reader (캐싱) ─────────────────────
@st.cache_resource
def get_reader():
    """첫 호출 시 모델 다운로드 (~80MB). 이후 캐시."""
    return easyocr.Reader(['ko', 'en'], gpu=False)


# ── 옵션 ─────────────────────────────────────
with st.sidebar:
    st.subheader("⚙️ 옵션")
    dpi = st.slider("이미지 해상도 (DPI)", 150, 300, 200, 25,
                    help="높을수록 정확하지만 느림")
    year_prefix = st.text_input("연도 (YY)", "26", max_chars=2)
    st.divider()
    st.caption("🔄 첫 페이지 처리 시 EasyOCR 모델 다운로드 (~80MB, 1-2분)")
    st.caption("이후 페이지는 캐시되어 빠름")


# ── 세션 상태 ────────────────────────────────
if 'pages' not in st.session_state:
    st.session_state.pages = []
if 'pdf_name' not in st.session_state:
    st.session_state.pdf_name = ''


# ── 유틸 ─────────────────────────────────────
def group_by_rows(results, y_threshold=15):
    """OCR 결과를 Y좌표 기준으로 행 단위 그룹화"""
    if not results:
        return []
    # bbox 가운데 Y좌표로 정렬
    items = []
    for bbox, text, conf in results:
        if conf < 0.3:
            continue
        ys = [p[1] for p in bbox]
        xs = [p[0] for p in bbox]
        items.append({
            'y_center': sum(ys) / 4,
            'x_start': min(xs),
            'x_end': max(xs),
            'text': text.strip(),
            'conf': conf,
        })
    
    if not items:
        return []
    
    items.sort(key=lambda i: (i['y_center'], i['x_start']))
    
    # 행 그룹화
    rows = []
    cur_row = [items[0]]
    cur_y = items[0]['y_center']
    
    for it in items[1:]:
        if abs(it['y_center'] - cur_y) <= y_threshold:
            cur_row.append(it)
            cur_y = (cur_y + it['y_center']) / 2
        else:
            rows.append(sorted(cur_row, key=lambda i: i['x_start']))
            cur_row = [it]
            cur_y = it['y_center']
    if cur_row:
        rows.append(sorted(cur_row, key=lambda i: i['x_start']))
    
    return rows


def parse_rows(rows, year='26'):
    """행 그룹에서 표 데이터 추출"""
    date_re = re.compile(r'2[56][\-\s/~_·.]?(\d{1,2})[\-\s/~_·.]?(\d{1,2})')
    amount_re = re.compile(r'\b(\d{1,3}(?:[,.]\d{3})+)\b')
    bare_amount_re = re.compile(r'\b(\d{4,6})\b')  # 콤마 없는 경우
    vehicle_re = re.compile(r'([가-힣]{1,3}\s?\d{2,3}\s?[가-힣]\s?\d{3,4})')
    tonage_re = re.compile(r'(\d+(?:\.\d+)?)\s*[tT]')
    
    data_rows = []
    page_total = None
    
    for row in rows:
        full_text = ' '.join(it['text'] for it in row)
        
        # 합계금액 찾기 (페이지 상단)
        if '합계' in full_text or 'VAT' in full_text:
            for m in re.finditer(r'\d{1,3}(?:[,.]\d{3})+', full_text):
                n = int(m.group().replace(',','').replace('.',''))
                if 500000 <= n <= 5000000:
                    page_total = n
                    break
            continue
        
        # 데이터 행: 날짜가 있어야 함
        dm = date_re.search(full_text)
        if not dm:
            continue
        mm, dd = dm.groups()
        if not (1 <= int(mm) <= 12 and 1 <= int(dd) <= 31):
            continue
        
        # 금액 추출 (콤마 있는 거 우선, 없으면 4-6자리 숫자)
        amounts = []
        for m in amount_re.finditer(full_text):
            n = int(m.group().replace(',','').replace('.',''))
            if 20000 <= n <= 1000000:
                amounts.append((m.start(), n))
        if not amounts:
            for m in bare_amount_re.finditer(full_text):
                n = int(m.group())
                if 20000 <= n <= 1000000:
                    amounts.append((m.start(), n))
        if not amounts:
            continue
        
        amounts.sort()
        amount = amounts[-1][1]  # 가장 오른쪽 = 청구금액
        
        # 차량/차종/구간
        veh = vehicle_re.search(full_text)
        ton = tonage_re.search(full_text)
        
        # 운송구간: 날짜 다음 ~ 차종/차량 앞
        after = full_text[dm.end():]
        cut = len(after)
        if veh:
            i = after.find(veh.group(1))
            if i > 0: cut = min(cut, i)
        if ton:
            i = after.find(ton.group())
            if i > 0: cut = min(cut, i)
        route = re.sub(r'[|\\\/\s]+', ' ', after[:cut]).strip()
        route = re.sub(r'\s+', ' ', route)[:50]
        
        # 비고 (마지막 박스 = 손글씨일 가능성)
        # row 마지막 텍스트가 거래처 손글씨일 수 있음
        note = ''
        if row:
            last_text = row[-1]['text']
            # 한글이 포함되고 길이 짧은 거 (거래처명 후보)
            if re.search(r'[가-힣]', last_text) and len(last_text) < 20:
                # 다른 추출된 데이터가 아니면
                if not any([dm.group() in last_text, str(amount) in last_text.replace(',',''),
                           (veh and veh.group(1) in last_text)]):
                    note = last_text.strip()
        
        data_rows.append({
            '날짜': f"{year}/{int(mm):02d}/{int(dd):02d}",
            '운송구간': route,
            '차종': (ton.group(1)+'t') if ton else '',
            '차량번호': veh.group(1).replace(' ','') if veh else '',
            '청구금액': amount,
            '비고': note,
        })
    
    return data_rows, page_total


# ── 파일 업로드 ──────────────────────────────
uploaded = st.file_uploader("📂 PDF 업로드", type=['pdf'])

if uploaded and st.button("🚀 OCR 변환 시작", type="primary", use_container_width=True):
    st.session_state.pages = []
    st.session_state.pdf_name = uploaded.name
    
    # 모델 로드 (첫 호출만 다운로드)
    with st.spinner("EasyOCR 모델 로드 중 (첫 실행 시 ~80MB 다운로드)..."):
        reader = get_reader()
    st.success("✅ OCR 모델 준비됨")
    
    with tempfile.TemporaryDirectory() as tmp:
        pdf_path = os.path.join(tmp, "in.pdf")
        with open(pdf_path, "wb") as f:
            f.write(uploaded.getvalue())
        
        # PDF → PNG
        try:
            subprocess.run(['pdftoppm','-r',str(dpi),'-png',pdf_path,os.path.join(tmp,'p')],
                          check=True, capture_output=True)
        except subprocess.CalledProcessError as e:
            st.error(f"pdftoppm 오류: {e.stderr.decode()}"); st.stop()
        except FileNotFoundError:
            st.error("⚠️ poppler-utils 설치 필요 (packages.txt)"); st.stop()
        
        png_files = sorted([f for f in os.listdir(tmp) if f.startswith('p-') and f.endswith('.png')])
        prog = st.progress(0, "OCR 처리 중...")
        
        for i, fname in enumerate(png_files):
            prog.progress((i+1)/len(png_files), f"📡 {i+1}/{len(png_files)} 페이지 OCR")
            img_path = os.path.join(tmp, fname)
            
            # EasyOCR
            try:
                results = reader.readtext(img_path, detail=1, paragraph=False)
            except Exception as e:
                st.warning(f"P.{i+1} OCR 오류: {e}")
                results = []
            
            # 행 그룹화 + 파싱
            rows_grouped = group_by_rows(results)
            data_rows, page_total = parse_rows(rows_grouped, year_prefix)
            extracted_total = sum(r['청구금액'] for r in data_rows)
            
            # 이미지 저장
            with open(img_path,'rb') as f:
                img_bytes = f.read()
            
            st.session_state.pages.append({
                'page_no': i+1,
                'image': img_bytes,
                'rows': data_rows,
                'page_total': page_total,
                'extracted_total': extracted_total,
            })
        
        prog.empty()
        st.success(f"✅ {len(png_files)}페이지 처리 완료")
        st.rerun()


# ── 페이지별 검토 UI ─────────────────────────
if st.session_state.pages:
    pages = st.session_state.pages
    
    total_extracted = sum(p['extracted_total'] for p in pages)
    total_page = sum(p['page_total'] or 0 for p in pages)
    n_mismatch = sum(1 for p in pages if p['page_total'] and p['page_total'] != p['extracted_total'])
    n_ok = sum(1 for p in pages if p['page_total'] and p['page_total'] == p['extracted_total'])
    
    c1,c2,c3,c4 = st.columns(4)
    c1.metric("📑 페이지", len(pages))
    c2.metric("✅ 합계 일치", n_ok)
    c3.metric("⚠️ 수정 필요", n_mismatch)
    c4.metric("💰 추출 합계", f"{total_extracted:,}")
    
    if total_page:
        st.info(f"PDF 합계 (자동인식): {total_page:,}원 / 추출 합계: {total_extracted:,}원 / 차액: {total_page-total_extracted:,}원")
    
    # 페이지 선택
    page_labels = []
    for p in pages:
        if p['page_total']:
            ok = '✅' if p['page_total']==p['extracted_total'] else '⚠️'
            page_labels.append(f"{ok} P.{p['page_no']:>2} - 추출 {p['extracted_total']:>9,} / PDF {p['page_total']:>9,}")
        else:
            page_labels.append(f"❓ P.{p['page_no']:>2} - 추출 {p['extracted_total']:>9,}")
    
    sel = st.selectbox("📄 페이지 선택", range(len(pages)), format_func=lambda i: page_labels[i])
    page = pages[sel]
    
    col1, col2 = st.columns([1, 1.3])
    with col1:
        st.image(page['image'], caption=f"P.{page['page_no']} 원본", use_column_width=True)
    
    with col2:
        st.subheader(f"📋 P.{page['page_no']}")
        
        diff = (page['page_total'] or 0) - page['extracted_total']
        if page['page_total'] and diff == 0:
            st.success(f"✅ 합계 일치 ({page['extracted_total']:,})")
        elif page['page_total']:
            st.warning(f"⚠️ PDF {page['page_total']:,} vs 추출 {page['extracted_total']:,} (차액 {diff:,})")
        else:
            st.info(f"추출: {page['extracted_total']:,} (PDF 합계 인식 실패)")
        
        df = pd.DataFrame(page['rows'])
        if df.empty:
            df = pd.DataFrame(columns=['날짜','운송구간','차종','차량번호','청구금액','비고'])
        
        edited = st.data_editor(
            df, num_rows="dynamic", use_container_width=True,
            key=f"editor_{page['page_no']}",
            column_config={
                "청구금액": st.column_config.NumberColumn(format="%d"),
            }
        )
        
        if st.button("💾 이 페이지 저장", key=f"save_{page['page_no']}"):
            new_rows = edited.fillna({'운송구간':'','차종':'','차량번호':'','비고':''}).to_dict('records')
            new_rows = [r for r in new_rows if r.get('청구금액') and r['청구금액'] > 0]
            st.session_state.pages[sel]['rows'] = new_rows
            st.session_state.pages[sel]['extracted_total'] = sum(r['청구금액'] for r in new_rows)
            st.success("저장됨")
            st.rerun()
    
    # ── Excel 다운로드 ─────────────────────
    st.divider()
    st.subheader("📥 전체 Excel 다운로드")
    
    all_rows = []
    for p in pages:
        for r in p['rows']:
            r2 = dict(r); r2['_페이지'] = p['page_no']
            all_rows.append(r2)
    
    if all_rows:
        df_all = pd.DataFrame(all_rows)
        st.dataframe(df_all, use_container_width=True, hide_index=True, height=300)
        
        wb = Workbook(); ws = wb.active; ws.title = "운반비"
        border = Border(left=Side(style='thin'),right=Side(style='thin'),
                       top=Side(style='thin'),bottom=Side(style='thin'))
        
        headers = ["페이지","날짜","운송구간","차종","차량번호","청구금액","비고"]
        total_amount = int(df_all['청구금액'].fillna(0).sum())
        ws['A1'] = f"대륭 운반비 - {st.session_state.pdf_name} ({len(all_rows)}건, {total_amount:,}원)"
        ws['A1'].font = Font(bold=True, size=13, name="맑은 고딕")
        ws.merge_cells('A1:G1')
        
        for ci, h in enumerate(headers, 1):
            c = ws.cell(2, ci, h)
            c.fill = PatternFill("solid", fgColor="2E5C8A")
            c.font = Font(bold=True, color="FFFFFF", name="맑은 고딕")
            c.alignment = Alignment(horizontal='center'); c.border = border
        
        for i, r in enumerate(all_rows, 1):
            vals = [r.get('_페이지',''), r.get('날짜',''), r.get('운송구간',''),
                   r.get('차종',''), r.get('차량번호',''),
                   r.get('청구금액',0), r.get('비고','')]
            for ci, v in enumerate(vals, 1):
                c = ws.cell(i+2, ci, v)
                c.font = Font(name="맑은 고딕", size=10); c.border = border
                c.alignment = Alignment(
                    horizontal='right' if ci==6 else ('center' if ci in (1,2,4) else 'left'),
                    vertical='center')
                if ci == 6: c.number_format = '#,##0'
        
        last = len(all_rows) + 3
        ws.cell(last, 5, "합계").font = Font(bold=True)
        ws.cell(last, 5).alignment = Alignment(horizontal='right')
        sc = ws.cell(last, 6, total_amount)
        sc.font = Font(bold=True); sc.number_format = '#,##0'
        sc.fill = PatternFill("solid", fgColor="FFF2CC")
        
        for ci, w in enumerate([6, 12, 30, 8, 14, 12, 20], 1):
            ws.column_dimensions[chr(64+ci)].width = w
        
        buf = BytesIO(); wb.save(buf); buf.seek(0)
        st.download_button(
            "⬇️ Excel 다운로드", data=buf,
            file_name=f"대륭운반비_{st.session_state.pdf_name.replace('.pdf','')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary", use_container_width=True,
        )
