import os
import sys
import re
import difflib
import pandas as pd
import numpy as np

try:
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

def parse_extracted_scores(scores_str):
    """
    extracted_scores (예: 'satisfaction: 5, usability: 4, speed: 2')를 
    각각 개별 수치 점수로 파싱하는 함수
    """
    if pd.isna(scores_str) or not isinstance(scores_str, str) or scores_str.strip() == "N/A":
        return np.nan, np.nan, np.nan
    
    sat, usb, spd = np.nan, np.nan, np.nan
    
    sat_match = re.search(r'satisfaction:\s*(\d+)', scores_str)
    if sat_match:
        sat = float(sat_match.group(1))
        
    usb_match = re.search(r'usability:\s*(\d+)', scores_str)
    if usb_match:
        usb = float(usb_match.group(1))
        
    spd_match = re.search(r'speed:\s*(\d+)', scores_str)
    if spd_match:
        spd = float(spd_match.group(1))
        
    return sat, usb, spd

def get_text_similarity(str1, str2):
    """
    SequenceMatcher를 사용한 두 텍스트(수기메모) 간의 문자 단위 유사도 산출 (0.0 ~ 1.0)
    """
    if pd.isna(str1) or str1 == "":
        str1 = ""
    if pd.isna(str2) or str2 == "":
        str2 = ""
        
    str1 = str(str1).strip()
    str2 = str(str2).strip()
    
    if str1 == "" and str2 == "":
        return 1.0
    if str1 == "" or str2 == "":
        return 0.0
        
    return difflib.SequenceMatcher(None, str1, str2).ratio()

def apply_excel_styling(file_path):
    """
    openpyxl을 이용하여 Excel 보고서에 네이비 계열의 임원 보고용 스타일 적용
    """
    if not OPENPYXL_AVAILABLE:
        return
        
    import openpyxl
    wb = openpyxl.load_workbook(file_path)
    
    # 색상 테마 정의 (Navy & Mint)
    navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    mint_fill = PatternFill(start_color="E8F8F5", end_color="E8F8F5", fill_type="solid")
    white_font = Font(name="Malgun Gothic", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Malgun Gothic", size=11, bold=True)
    normal_font = Font(name="Malgun Gothic", size=10)
    title_font = Font(name="Malgun Gothic", size=16, bold=True, color="1B365D")
    
    thin_border = Border(
        left=Side(style='thin', color='D3D3D3'),
        right=Side(style='thin', color='D3D3D3'),
        top=Side(style='thin', color='D3D3D3'),
        bottom=Side(style='thin', color='D3D3D3')
    )
    
    # 1. Summary 시트 꾸미기
    if "Summary" in wb.sheetnames:
        ws = wb["Summary"]
        ws.views.sheetView[0].showGridLines = True
        
        # 타이틀 셀 삽입 및 스타일링
        ws.insert_rows(1, 2)
        ws["A1"] = "OCR 품질 검증 종합 요약 보고서 (OCR Quality Report)"
        ws["A1"].font = title_font
        ws.row_dimensions[1].height = 30
        
        # 헤더 스타일 지정 (3행이 원래 1행 헤더였음)
        ws.row_dimensions[3].height = 24
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=3, column=col_idx)
            cell.fill = navy_fill
            cell.font = white_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            
        # 데이터 행 서식
        for row_idx in range(4, ws.max_row + 1):
            ws.row_dimensions[row_idx].height = 20
            is_even = (row_idx % 2 == 0)
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.font = normal_font
                cell.border = thin_border
                
                # 수치 정렬 및 포맷팅
                if col_idx in [1, 2]:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    # 백분율 포맷 적용 (단, 수치 자체가 백분율 형식으로 들어 있는 경우 대비)
                    if isinstance(cell.value, (int, float)) and cell.value <= 1.0:
                        cell.number_format = '0.0%'
                    elif isinstance(cell.value, (int, float)):
                        cell.number_format = '#,##0.0'
                        
                if is_even:
                    cell.fill = mint_fill

    # 2. Detail 시트 꾸미기
    if "Detail" in wb.sheetnames:
        ws = wb["Detail"]
        ws.views.sheetView[0].showGridLines = True
        
        # 헤더 스타일 지정 (1행)
        ws.row_dimensions[1].height = 26
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = navy_fill
            cell.font = white_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            
        # 데이터 행 서식
        for row_idx in range(2, ws.max_row + 1):
            ws.row_dimensions[row_idx].height = 18
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.font = normal_font
                cell.border = thin_border
                
                # 정렬 및 포맷팅
                val = cell.value
                if col_idx in [1, 2, 5, 8, 11, 13, 15, 20, 21]: # ID, 유형, 매칭여부, 해상도 등 코드형 필드
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    
                if col_idx in [6, 7]: # 금액
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if isinstance(val, (int, float)) and not pd.isna(val):
                        cell.number_format = '#,##0'
                elif col_idx == 17: # 유사도 비율
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if isinstance(val, (int, float)):
                        cell.number_format = '0.0%'
                elif col_idx == 18: # confidence
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    if isinstance(val, (int, float)):
                        cell.number_format = '0.00'
                        
    # 열 너비 자동 조정
    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                # 줄바꿈 고려한 최고 길이 산출
                lines_val = str(cell.value or '').split('\n')
                for line in lines_val:
                    # 한글 인코딩 시 문자열 실 폭이 크므로 가중치 부여
                    val_len = sum(2 if ord(c) > 127 else 1 for c in line)
                    if val_len > max_len:
                        max_len = val_len
            ws.column_dimensions[col_letter].width = max(max_len + 3, 10)
            
    wb.save(file_path)

def main():
    raw_ocr_path = "data/ocr/ocr_extracted_raw.csv"
    gt_csv_path = "data/source_structured/ground_truth_multimodal_240.csv"
    report_xlsx_path = "reports/ocr_quality_report.xlsx"
    summary_txt_path = "reports/ocr_quality_summary.txt"
    
    # 1. 파일 확인
    if not os.path.exists(raw_ocr_path):
        print(f"Error: OCR raw data not found at {raw_ocr_path}")
        sys.exit(1)
    if not os.path.exists(gt_csv_path):
        print(f"Error: Ground Truth CSV not found at {gt_csv_path}")
        sys.exit(1)
        
    # 2. 로드 및 정제
    try:
        df_ocr = pd.read_csv(raw_ocr_path, encoding='utf-8-sig')
    except Exception:
        df_ocr = pd.read_csv(raw_ocr_path, encoding='cp949')
        
    try:
        df_gt = pd.read_csv(gt_csv_path, encoding='utf-8-sig')
    except Exception:
        df_gt = pd.read_csv(gt_csv_path, encoding='cp949')
        
    df_ocr.columns = [col.strip() for col in df_ocr.columns]
    df_gt.columns = [col.strip() for col in df_gt.columns]
    
    # 3. record_id 기준 병합
    merged = pd.merge(df_gt, df_ocr, on="record_id", suffixes=('_gt', '_ocr'))
    
    # 4. 정오 분석 및 지표 산출을 위한 세부 연산
    details = []
    
    total_count = len(merged)
    receipt_count = len(merged[merged['document_type_gt'] == 'receipt'])
    survey_count = len(merged[merged['document_type_gt'] == 'survey'])
    
    for idx, row in merged.iterrows():
        rid = row['record_id']
        dtype = row['document_type_gt']
        is_low_res = row.get('is_low_resolution', False)
        has_noise = row.get('has_noise', False)
        
        # 4.1 날짜 비교
        gt_date = str(row['doc_date']) if not pd.isna(row['doc_date']) else ""
        ocr_date = str(row['extracted_date']) if not pd.isna(row['extracted_date']) else ""
        # 문자열 공백, 특수기호 제거 후 동일성 체크
        def clean_date_str(s):
            return re.sub(r'[^0-9]', '', s)
        date_match = clean_date_str(gt_date) == clean_date_str(ocr_date) and (gt_date != "")
        
        # 4.2 금액 비교 (영수증 한정)
        gt_amount = row['total_amount']
        ocr_amount = row['extracted_amount']
        amount_match = False
        if dtype == 'receipt':
            if not pd.isna(gt_amount) and not pd.isna(ocr_amount):
                amount_match = float(gt_amount) == float(ocr_amount)
                
        # 4.3 설문 점수 비교 (설문지 한정)
        gt_sat = row['satisfaction_score']
        gt_usb = row['usability_score']
        gt_spd = row['speed_score']
        
        ocr_sat, ocr_usb, ocr_spd = parse_extracted_scores(row['extracted_scores'])
        
        sat_match, usb_match, spd_match = False, False, False
        if dtype == 'survey':
            if not pd.isna(gt_sat) and not pd.isna(ocr_sat):
                sat_match = int(gt_sat) == int(ocr_sat)
            if not pd.isna(gt_usb) and not pd.isna(ocr_usb):
                usb_match = int(gt_usb) == int(ocr_usb)
            if not pd.isna(gt_spd) and not pd.isna(ocr_spd):
                spd_match = int(gt_spd) == int(ocr_spd)
                
        # 4.4 수기 메모 텍스트 유사도 산출 (전체 대상)
        gt_note = row['handwritten_note']
        ocr_note = row['extracted_note']
        note_similarity = get_text_similarity(gt_note, ocr_note)
        note_exact_match = (note_similarity == 1.0)
        
        # 신뢰도 및 에러 확인
        confidence = row['confidence']
        err_msg = row['error_message'] if not pd.isna(row['error_message']) else ""
        ocr_succ = (err_msg == "") and (confidence > 0.0)
        
        details.append({
            "record_id": rid,
            "document_type": dtype,
            "is_low_res": is_low_res,
            "has_noise": has_noise,
            "ocr_success": ocr_succ,
            "true_date": gt_date,
            "extracted_date": ocr_date,
            "date_match": date_match,
            "true_amount": gt_amount if dtype == 'receipt' else np.nan,
            "extracted_amount": ocr_amount if dtype == 'receipt' else np.nan,
            "amount_match": amount_match if dtype == 'receipt' else np.nan,
            "true_satisfaction": gt_sat if dtype == 'survey' else np.nan,
            "extracted_satisfaction": ocr_sat if dtype == 'survey' else np.nan,
            "satisfaction_match": sat_match if dtype == 'survey' else np.nan,
            "true_usability": gt_usb if dtype == 'survey' else np.nan,
            "extracted_usability": ocr_usb if dtype == 'survey' else np.nan,
            "usability_match": usb_match if dtype == 'survey' else np.nan,
            "true_speed": gt_spd if dtype == 'survey' else np.nan,
            "extracted_speed": ocr_spd if dtype == 'survey' else np.nan,
            "speed_match": spd_match if dtype == 'survey' else np.nan,
            "true_note": gt_note,
            "extracted_note": ocr_note,
            "note_similarity": note_similarity,
            "note_exact_match": note_exact_match,
            "confidence": confidence,
            "error_message": err_msg
        })
        
    details_df = pd.DataFrame(details)
    
    # 5. 종합 통계 지표 계산 (일반 vs 저해상도/노이즈 교차 분석 포함)
    def calc_stats(sub_df):
        total = len(sub_df)
        if total == 0:
            return {}
            
        success_count = sub_df['ocr_success'].sum()
        ocr_success_rate = success_count / total
        
        # 영수증 특화
        receipts = sub_df[sub_df['document_type'] == 'receipt']
        r_total = len(receipts)
        amount_acc = receipts['amount_match'].sum() / r_total if r_total > 0 else np.nan
        r_date_acc = receipts['date_match'].sum() / r_total if r_total > 0 else np.nan
        
        # 설문지 특화
        surveys = sub_df[sub_df['document_type'] == 'survey']
        s_total = len(surveys)
        sat_acc = surveys['satisfaction_match'].sum() / s_total if s_total > 0 else np.nan
        usb_acc = surveys['usability_match'].sum() / s_total if s_total > 0 else np.nan
        spd_acc = surveys['speed_match'].sum() / s_total if s_total > 0 else np.nan
        s_date_acc = surveys['date_match'].sum() / s_total if s_total > 0 else np.nan
        
        # 수기메모 유사도 및 일치율
        note_sim_avg = sub_df['note_similarity'].mean()
        note_exact_rate = sub_df['note_exact_match'].sum() / total
        
        # 평균 신뢰도 (에러 발생 제외)
        active_confidence = sub_df[sub_df['ocr_success'] == True]['confidence'].mean()
        
        return {
            "Total": total,
            "OCR Success Rate": ocr_success_rate,
            "Date Accuracy (Receipt)": r_date_acc,
            "Amount Accuracy (Receipt)": amount_acc,
            "Date Accuracy (Survey)": s_date_acc,
            "Satisfaction Accuracy (Survey)": sat_acc,
            "Usability Accuracy (Survey)": usb_acc,
            "Speed Accuracy (Survey)": spd_acc,
            "Note Similarity (Avg)": note_sim_avg,
            "Note Exact Match Rate": note_exact_rate,
            "Mean Confidence": active_confidence
        }
        
    stats_overall = calc_stats(details_df)
    stats_clean = calc_stats(details_df[(details_df['is_low_res'] == False) & (details_df['has_noise'] == False)])
    stats_noisy = calc_stats(details_df[(details_df['is_low_res'] == True) | (details_df['has_noise'] == True)])
    
    summary_rows = []
    keys_labels = [
        ("Total", "분석 수량 (건)", "{:.0f}"),
        ("OCR Success Rate", "OCR 판독 성공률", "{:.1%}"),
        ("Date Accuracy (Receipt)", "영수증 일자 인식률", "{:.1%}"),
        ("Amount Accuracy (Receipt)", "영수증 합계금액 인식률", "{:.1%}"),
        ("Date Accuracy (Survey)", "설문지 응답일 인식률", "{:.1%}"),
        ("Satisfaction Accuracy (Survey)", "설문 만족도 인식률", "{:.1%}"),
        ("Usability Accuracy (Survey)", "설문 편의성 인식률", "{:.1%}"),
        ("Speed Accuracy (Survey)", "설문 처리속도 인식률", "{:.1%}"),
        ("Note Similarity (Avg)", "수기 메모 평균 텍스트 유사도", "{:.1%}"),
        ("Note Exact Match Rate", "수기 메모 완전 일치율", "{:.1%}"),
        ("Mean Confidence", "OCR 평균 신뢰도 (Confidence)", "{:.3f}")
    ]
    
    for key, name, fmt in keys_labels:
        summary_rows.append({
            "평가 메트릭": name,
            "전체 데이터 (Overall)": stats_overall.get(key, np.nan),
            "일반 고화질 이미지": stats_clean.get(key, np.nan),
            "저해상도/노이즈 이미지": stats_noisy.get(key, np.nan)
        })
        
    summary_df = pd.DataFrame(summary_rows)
    
    # 6. 보고서 파일 저장
    # 6.1 엑셀 리포트 저장 (Summary 및 Detail 분리)
    os.makedirs(os.path.dirname(report_xlsx_path), exist_ok=True)
    with pd.ExcelWriter(report_xlsx_path) as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        details_df.to_excel(writer, sheet_name="Detail", index=False)
        
    # openpyxl 스타일링 적용
    if OPENPYXL_AVAILABLE:
        apply_excel_styling(report_xlsx_path)
        
    # 6.2 텍스트 요약 보고서 저장
    lines = []
    lines.append("==========================================================================================")
    lines.append("                         [Project 2] OCR 품질 성능 평가 요약 리포트                       ")
    lines.append("==========================================================================================")
    lines.append(f" 생성 일시: {pd.Timestamp.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append(f" 분석 데이터 총수: {total_count}건 (영수증 {receipt_count}건, 설문지 {survey_count}건)")
    lines.append("------------------------------------------------------------------------------------------")
    lines.append(f" 1. 종합 요약 지표")
    lines.append(f"   - 전체 OCR 판독 성공률: {stats_overall['OCR Success Rate']:.1%}")
    lines.append(f"   - 이미지 전처리 사용 비율: {merged['preprocessing_used'].mean():.1%}")
    lines.append(f"   - OCR 추출 평균 신뢰도: {stats_overall['Mean Confidence']:.3f}")
    lines.append("------------------------------------------------------------------------------------------")
    lines.append(f" 2. 문서 유형별 세부 정확도 (영수증)")
    lines.append(f"   - 영수증 일자 인식률: {stats_overall['Date Accuracy (Receipt)']:.1%}")
    lines.append(f"   - 영수증 금액 인식률: {stats_overall['Amount Accuracy (Receipt)']:.1%}")
    lines.append("------------------------------------------------------------------------------------------")
    lines.append(f" 3. 문서 유형별 세부 정확도 (설문지)")
    lines.append(f"   - 설문지 응답일 인식률: {stats_overall['Date Accuracy (Survey)']:.1%}")
    lines.append(f"   - 설문 전체만족도 인식률: {stats_overall['Satisfaction Accuracy (Survey)']:.1%}")
    lines.append(f"   - 설문 사용편의성 인식률: {stats_overall['Usability Accuracy (Survey)']:.1%}")
    lines.append(f"   - 설문 응답속도 인식률: {stats_overall['Speed Accuracy (Survey)']:.1%}")
    lines.append("------------------------------------------------------------------------------------------")
    lines.append(f" 4. 수기 메모(한글 텍스트) 추출 정밀도")
    lines.append(f"   - 수기 메모 평균 문자 유사도(LCS 기반): {stats_overall['Note Similarity (Avg)']:.1%}")
    lines.append(f"   - 수기 메모 100% 완전 일치율: {stats_overall['Note Exact Match Rate']:.1%}")
    lines.append("------------------------------------------------------------------------------------------")
    lines.append(f" 5. 품질 한계 분석 (이미지 화질에 따른 편차)")
    lines.append(f"   - 일반 고화질 이미지의 판독 성공률: {stats_clean['OCR Success Rate']:.1%}")
    lines.append(f"   - 저해상도/노이즈 이미지의 판독 성공률: {stats_noisy['OCR Success Rate']:.1%}")
    lines.append(f"   - 일반 고화질 수기 메모 유사도: {stats_clean['Note Similarity (Avg)']:.1%}")
    lines.append(f"   - 저해상도/노이즈 수기 메모 유사도: {stats_noisy['Note Similarity (Avg)']:.1%}")
    lines.append("==========================================================================================")
    lines.append("                         보고서 자동 생성 완료 - reports/                       ")
    lines.append("==========================================================================================")
    
    summary_text = "\n".join(lines)
    with open(summary_txt_path, "w", encoding="utf-8") as f:
        f.write(summary_text)
        
    print(summary_text)
    print(f"\n[성공] 품질 분석 보고서가 저장되었습니다.")
    print(f" -> 엑셀 보고서 (스타일 적용 완료): {report_xlsx_path}")
    print(f" -> 텍스트 요약 리포트: {summary_txt_path}")

if __name__ == "__main__":
    main()

