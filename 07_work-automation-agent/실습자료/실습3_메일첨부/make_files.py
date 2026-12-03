# 실습3 메일 첨부: 엑셀 3개·워드 3개 (모두 가상 데이터)
# 일부러 "계산·대조해야 답이 나오게" 만든다 → Claude가 표를 분석해 읽는지 보여주기용
import os, openpyxl
from openpyxl.styles import Font, PatternFill
from docx import Document
D = os.path.dirname(os.path.abspath(__file__))
B = Font(bold=True); H = PatternFill("solid", fgColor="DDDDDD")
def head(ws, row):
    ws.append(row)
    for c in ws[ws.max_row]: c.font = B; c.fill = H

# ── E1 동방정밀: 1월 생산계획 × 대당 소요량 → 필요 수량을 계산해야 견적 수량이 나옴
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "1월 생산계획"
head(ws, ["설비 모델", "1월 생산 대수", "비고"])
for r in [["CNC-500", 12, "기존 라인"], ["CNC-700", 8, "신규 2라인 가동"], ["MC-300", 5, ""]]: ws.append(r)
ws2 = wb.create_sheet("대당 소요 부품")
head(ws2, ["부품 코드", "품명", "CNC-500", "CNC-700", "MC-300", "현재 재고"])
for r in [["LG20-F", "리니어 가이드 블록 LG20 플랜지형", 4, 6, 2, 10],
          ["LGR20-1000", "리니어 가이드 레일 LG20 1000mm", 2, 3, 1, 6],
          ["PS12-4N", "근접 센서 M12 NPN", 3, 4, 2, 20],
          ["BRG-6204ZZ", "볼베어링 6204ZZ", 8, 10, 6, 40]]: ws2.append(r)
ws2.append([]); ws2.append(["※ 필요 수량 = Σ(생산 대수 × 대당 소요) − 현재 재고. 부족분만 견적 부탁드립니다."])
wb.save(os.path.join(D, "동방정밀_1월_생산계획_부품소요.xlsx"))

# ── E2 푸른식품: 재고 vs 안전재고 → 부족한 품목만 발주
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "소모품 재고(12-03)"
head(ws, ["품목 코드", "품명", "단위", "현재 재고", "안전 재고", "주간 사용량"])
for r in [["P01", "산업용 장갑(코팅) 10켤레", "팩", 14, 40, 18],
          ["P04", "방진 마스크 KF94 50매", "박스", 22, 20, 6],
          ["P03", "스트레치 필름 500mm", "롤", 35, 60, 25],
          ["P05", "케이블 타이 300mm", "봉", 9, 10, 2],
          ["P02", "절삭유 수용성 18L", "통", 4, 3, 1]]: ws.append(r)
ws.append([]); ws.append(["※ 안전재고 아래로 내려간 품목만 '안전재고 + 2주 사용량'까지 채워 주세요."])
wb.save(os.path.join(D, "푸른식품_소모품_재고현황_1203.xlsx"))

# ── E3 서해물류: 발주 수량 vs 입고 수량 대조 → 미입고·불량 찾기
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "12월 1차 입고 검수"
head(ws, ["품목 코드", "품명", "발주 수량", "입고 수량", "불량 수량", "검수자 메모"])
for r in [["P03", "스트레치 필름 500mm", 200, 200, 0, ""],
          ["BRG-62052RS", "볼베어링 6205-2RS", 30, 24, 0, "박스 1개 누락 추정"],
          ["UCP205", "필로우 블록 UCP205", 8, 8, 2, "하우징 균열"],
          ["TB5M-500-15", "타이밍 벨트 5M-500", 12, 12, 0, ""]]: ws.append(r)
wb.save(os.path.join(D, "서해물류_12월_입고검수결과.xlsx"))

# ── W1 가온전자: 기술 사양 요청서 (표 + 방문 확정 일정)
d = Document(); d.add_heading("기술 사양 확인 요청서", 1)
d.add_paragraph("요청사: 가온전자 생산기술팀 (담당 오세훈 책임)\n용도: SMT 라인 2호기 지그 이송축 교체")
t = d.add_table(rows=1, cols=4); t.style = "Table Grid"
for i, h in enumerate(["항목", "요구 사양", "수량", "비고"]): t.rows[0].cells[i].text = h
for r in [["리니어 가이드 블록", "LG15 플랜지형, 예압 경(輕)", "8개", "기존 LG15 호환"],
          ["리니어 가이드 레일", "LG15, 길이 600mm", "4본", "끝단 가공 불필요"],
          ["볼스크류", "축경 16, 리드 5, 길이 300mm", "2개", "C7 등급 이상"]]:
    c = t.add_row().cells
    for i, v in enumerate(r): c[i].text = v
d.add_paragraph("요청 사항: 위 사양의 호환 여부와 납기를 확인해 주시고, 견적서를 방문 전까지 보내 주세요.")
d.add_paragraph("현장 확인 방문: 2026년 12월 11일(금) 오전 10시, 가온전자 평택 2공장 (확정)")
d.save(os.path.join(D, "가온전자_기술사양_확인요청서.docx"))

# ── W2 미래포장: 2027 연간 구매 입찰 안내 (마감·제출 서류)
d = Document(); d.add_heading("2027년 소모품 연간 구매 입찰 안내", 1)
d.add_paragraph("발주처: 미래포장(주) 구매팀\n대상 품목: 산업용 장갑(코팅), 스트레치 필름, 케이블 타이")
d.add_heading("입찰 일정", 2)
for x in ["제안서 마감: 2026년 12월 15일(화) 17:00 (메일 접수)", "결과 발표: 2026년 12월 22일(화)", "계약 기간: 2027년 1월 ~ 12월"]: d.add_paragraph(x, style="List Bullet")
d.add_heading("제출 서류", 2)
for x in ["품목별 단가표(연간 예상 수량 기준)", "사업자등록증 사본", "납품 실적 3건 이상", "품질 보증서(불량 시 교환 조건 포함)"]: d.add_paragraph(x, style="List Number")
d.add_paragraph("연간 예상 수량: 장갑 1,200팩, 필름 2,400롤, 케이블 타이 300봉")
d.save(os.path.join(D, "미래포장_2027_연간구매_입찰안내.docx"))

# ── W3 동방정밀: 품질 클레임 보고서 (원인분석 기한 + 미팅 확정)
d = Document(); d.add_heading("품질 이상 통보서", 1)
d.add_paragraph("통보처: 동방정밀(주) 품질보증팀 / 수신: 한결산업 영업 담당")
t = d.add_table(rows=1, cols=2); t.style = "Table Grid"
t.rows[0].cells[0].text = "항목"; t.rows[0].cells[1].text = "내용"
for k, v in [["대상 품목", "리니어 가이드 블록 LG20 플랜지형 (LG20-F)"], ["입고일·수량", "2026-11-25 / 20개"],
             ["불량 내용", "주행 시 이음 발생 3개 (불량률 15%)"], ["조치 요청", "불량 3개 즉시 교환 + 원인 분석서 제출"],
             ["원인 분석서 기한", "2026년 12월 8일(화)"], ["대책 협의 미팅", "2026년 12월 8일(화) 오후 3시, 동방정밀 회의실 (확정)"]]:
    c = t.add_row().cells; c[0].text = k; c[1].text = v
d.save(os.path.join(D, "동방정밀_품질이상_통보서.docx"))
print("ok")
