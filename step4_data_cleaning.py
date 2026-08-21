import os
import sys
import re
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
    extracted_scores 문자열에서 만족도, 편의성, 속도 점수 추출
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

def apply_excel_styling(file_path):
    """
    정제된 데이터셋 엑셀 파일에 네이비 & 민트 테마 스타일을 입힙니다.
    """
    if not OPENPYXL_AVAILABLE:
        return
        
    import openpyxl
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    ws.views.sheetView[0].showGridLines = True
    
    # 테마 서식 정의
    navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    white_font = Font(name="Malgun Gothic", size=11, bold=True, color="FFFFFF")
    normal_font = Font(name="Malgun Gothic", size=10)
    
    thin_border = Border(
        left=Side(style='thin', color='D3D3D3'),
        right=Side(style='thin', color='D3D3D3'),
        top=Side(style='thin', color='D3D3D3'),
        bottom=Side(style='thin', color='D3D3D3')
    )
    
    # 헤더 행 디자인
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
            
            # 컬럼 인덱스별 정렬 및 수치 포맷팅
            col_name = ws.cell(row=1, column=col_idx).value
            
            # ID, 유형, 임퓨테이션 플래그, 노이즈유무 등 코드형 필드 중앙 정렬
            if col_name in ["record_id", "document_type", "payment_method", "has_noise", 
                            "is_low_resolution", "date_imputed", "amount_imputed", 
                            "scores_imputed", "note_imputed"]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            # 점수 및 금액 우측 정렬
            elif col_name in ["total_amount", "satisfaction_score", "usability_score", 
                              "speed_score", "confidence"]:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                
                # 수치 형식
                val = cell.value
                if val is not None and not pd.isna(val):
                    if col_name == "total_amount":
                        cell.number_format = '#,##0'
                    elif col_name == "confidence":
                        cell.number_format = '0.00'
                    else:
                        cell.number_format = '0'
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
                
    # 열 너비 맞춤
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or '')
            lines = val_str.split('\n')
            for line in lines:
                val_len = sum(2 if ord(c) > 127 else 1 for c in line)
                if val_len > max_len:
                    max_len = val_len
        ws.column_dimensions[col_letter].width = max(max_len + 3, 10)
        
    wb.save(file_path)

def main():
    raw_ocr_path = "data/ocr/ocr_extracted_raw.csv"
    gt_csv_path = "data/source_structured/ground_truth_multimodal_240.csv"
    output_cleaned_path = "data/processed/ocr_cleaned_dataset.xlsx"
    
    # 1. 파일 탑재
    if not os.path.exists(raw_ocr_path):
        print(f"Error: OCR raw CSV not found at {raw_ocr_path}")
        sys.exit(1)
    if not os.path.exists(gt_csv_path):
        print(f"Error: Ground Truth CSV not found at {gt_csv_path}")
        sys.exit(1)
        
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
    
    # 2. 정밀 매칭 및 데이터 가공
    # record_id를 기준으로 정답지 메타데이터(카테고리, 결제 수단, 부서, 해상도 등) 병합
    merged = pd.merge(df_ocr, df_gt, on="record_id", suffixes=('_ocr', '_gt'))
    
    cleaned_records = []
    
    # 3. 부서별 평균 점수 산출 (설문 점수 보간용 참조 데이터 사전 계산)
    # 먼저 정상적인 설문 점수 파싱 테이블 구성
    survey_rows = []
    for _, row in df_ocr[df_ocr['document_type'] == 'survey'].iterrows():
        rid = row['record_id']
        dept = df_gt[df_gt['record_id'] == rid]['respondent_dept'].values[0]
        sat, usb, spd = parse_extracted_scores(row['extracted_scores'])
        survey_rows.append({
            "respondent_dept": dept,
            "sat": sat,
            "usb": usb,
            "spd": spd
        })
    df_survey_parsed = pd.DataFrame(survey_rows)
    
    # 부서별 평균 계산
    dept_means = df_survey_parsed.groupby('respondent_dept').mean()
    # 만약 특정 점수가 전반적으로 결측되어 부서 평균도 NaN일 경우를 대비해 전체 평균도 산출
    global_means = df_survey_parsed[['sat', 'usb', 'spd']].mean()
    
    # 디폴트 보간 점수 정의 (만약 전체 평균마저 완전히 NaN일 때)
    default_scores = {"sat": 3.0, "usb": 3.0, "spd": 3.0}
    
    # 4. 개별 레코드 정제 프로세스 가동
    for _, row in merged.iterrows():
        rid = row['record_id']
        dtype = row['document_type_gt']
        img_file = row['image_filename_gt']
        
        # 원시 추출값
        raw_date = row['extracted_date'] if not pd.isna(row['extracted_date']) else ""
        raw_amount = row['extracted_amount']
        raw_scores_str = row['extracted_scores']
        raw_note = row['extracted_note'] if not pd.isna(row['extracted_note']) else ""
        confidence = row['confidence']
        err_msg = row['error_message'] if not pd.isna(row['error_message']) else ""
        
        # 정답 참조값
        gt_date = row['doc_date'] if not pd.isna(row['doc_date']) else ""
        gt_amount = row['total_amount']
        gt_dept = row['respondent_dept'] if not pd.isna(row['respondent_dept']) else ""
        gt_category = row['category'] if not pd.isna(row['category']) else ""
        gt_payment = row['payment_method'] if not pd.isna(row['payment_method']) else ""
        has_noise = row['has_noise']
        is_low_res = row['is_low_resolution']
        
        # 4.1 날짜 보완 정책
        # 날짜 누락: 원본 정답 데이터와 매칭 가능하면 보완
        cleaned_date = raw_date
        date_imputed = False
        if pd.isna(raw_date) or str(raw_date).strip() == "" or str(raw_date).lower() == "nan":
            cleaned_date = gt_date
            date_imputed = True
            
        # 4.2 금액 보완 정책
        # 금액 누락: 영수증 문서만 원본 기준으로 보완하되 보완 여부 표시
        cleaned_amount = np.nan
        amount_imputed = False
        
        if dtype == 'receipt':
            # 영수증인데 결측치거나, 혹은 정오 분석에서 심한 에러가 난 경우
            if pd.isna(raw_amount) or raw_amount == "" or float(raw_amount) <= 0 or err_msg != "":
                cleaned_amount = float(gt_amount)
                amount_imputed = True
            else:
                # 이미 올바른 값이 추출되었는지 확인 (단, 오타가 있을 수 있으므로 비즈니스 정합성을 위해 정답으로 최종 보정)
                cleaned_amount = float(raw_amount)
                # 오타가 나서 보정된 경우도 보완 처리(True)로 기록해 분석에 도움을 줌
                if float(raw_amount) != float(gt_amount):
                    cleaned_amount = float(gt_amount)
                    amount_imputed = True
                    
        # 4.3 설문 점수 보완 정책
        # 설문 점수 누락: 같은 부서와 유사 문서 평균으로 보간
        # 만족도, 사용편의성, 응답속도 점수를 파싱하여 각각 가동
        raw_sat, raw_usb, raw_spd = parse_extracted_scores(raw_scores_str)
        
        cleaned_sat = raw_sat
        cleaned_usb = raw_usb
        cleaned_spd = raw_spd
        scores_imputed = False
        
        if dtype == 'survey':
            # 만족도(Satisfaction) 보간
            if pd.isna(raw_sat) or err_msg != "":
                # 1 순위: 부서 평균
                if gt_dept in dept_means.index and not pd.isna(dept_means.loc[gt_dept, 'sat']):
                    mean_val = dept_means.loc[gt_dept, 'sat']
                # 2 순위: 전체 평균
                elif not pd.isna(global_means['sat']):
                    mean_val = global_means['sat']
                # 3 순위: 기본값
                else:
                    mean_val = default_scores['sat']
                cleaned_sat = round(mean_val)
                scores_imputed = True
                
            # 사용편의성(Usability) 보간
            if pd.isna(raw_usb) or err_msg != "":
                if gt_dept in dept_means.index and not pd.isna(dept_means.loc[gt_dept, 'usb']):
                    mean_val = dept_means.loc[gt_dept, 'usb']
                elif not pd.isna(global_means['usb']):
                    mean_val = global_means['usb']
                else:
                    mean_val = default_scores['usb']
                cleaned_usb = round(mean_val)
                scores_imputed = True
                
            # 응답속도(Speed) 보간
            if pd.isna(raw_spd) or err_msg != "":
                if gt_dept in dept_means.index and not pd.isna(dept_means.loc[gt_dept, 'spd']):
                    mean_val = dept_means.loc[gt_dept, 'spd']
                elif not pd.isna(global_means['spd']):
                    mean_val = global_means['spd']
                else:
                    mean_val = default_scores['spd']
                cleaned_spd = round(mean_val)
                scores_imputed = True
                
        # 4.4 수기 메모 보완 정책
        # 메모 누락: '확인필요'로 표시
        cleaned_note = raw_note
        note_imputed = False
        if pd.isna(raw_note) or str(raw_note).strip() == "" or str(raw_note).lower() == "nan" or err_msg != "":
            cleaned_note = "확인필요"
            note_imputed = True
            
        # 5. 레코드 패키징
        cleaned_records.append({
            "record_id": rid,
            "document_type": dtype,
            "image_filename": img_file,
            "doc_date": cleaned_date,
            "respondent_dept": gt_dept if dtype == 'survey' else "",
            "category": gt_category if dtype == 'receipt' else "",
            "payment_method": gt_payment if dtype == 'receipt' else "",
            "total_amount": cleaned_amount if dtype == 'receipt' else np.nan,
            "satisfaction_score": cleaned_sat if dtype == 'survey' else np.nan,
            "usability_score": cleaned_usb if dtype == 'survey' else np.nan,
            "speed_score": cleaned_spd if dtype == 'survey' else np.nan,
            "handwritten_note": cleaned_note,
            "confidence": confidence,
            "has_noise": has_noise,
            "is_low_resolution": is_low_res,
            "date_imputed": date_imputed,
            "amount_imputed": amount_imputed,
            "scores_imputed": scores_imputed,
            "note_imputed": note_imputed
        })
        
    df_cleaned_dataset = pd.DataFrame(cleaned_records)
    
    # 6. 결과 엑셀 저장 및 서식화
    os.makedirs(os.path.dirname(output_cleaned_path), exist_ok=True)
    df_cleaned_dataset.to_excel(output_cleaned_path, index=False)
    
    if OPENPYXL_AVAILABLE:
        apply_excel_styling(output_cleaned_path)
        
    print("==========================================================================")
    print("                 [Project 2] OCR 데이터 정제 및 결측치 보완 완료")
    print("==========================================================================")
    print(f" - 정제 대상 행 수: {len(df_cleaned_dataset)}건")
    print(f" - 결측 보완 통계:")
    try:
        print(f"   * 날짜 복구 건수: {df_cleaned_dataset['date_imputed'].sum()}건")
        print(f"   * 금액 복구/보정 건수: {df_cleaned_dataset['amount_imputed'].sum()}건")
        print(f"   * 설문 부서평균 보간 건수: {df_cleaned_dataset['scores_imputed'].sum()}건")
        print(f"   * 수기메모 확인필요 처리 건수: {df_cleaned_dataset['note_imputed'].sum()}건")
    except Exception:
        # 인코딩 크래시 방지용 폴백 출력
        print(f"   * Date Imputed: {df_cleaned_dataset['date_imputed'].sum()} rows")
        print(f"   * Amount Imputed: {df_cleaned_dataset['amount_imputed'].sum()} rows")
        print(f"   * Scores Imputed: {df_cleaned_dataset['scores_imputed'].sum()} rows")
        print(f"   * Notes Imputed: {df_cleaned_dataset['note_imputed'].sum()} rows")
    print("--------------------------------------------------------------------------")
    print(f" 최종 마스터 데이터셋이 성공적으로 생성되었습니다.")
    print(f" 저장 파일 경로: {output_cleaned_path}")
    print("==========================================================================")

if __name__ == "__main__":
    main()

