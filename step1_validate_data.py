import os
import pandas as pd

def main():
    csv_path = "data/source_structured/ground_truth_multimodal_240.csv"
    report_path = "reports/data_image_validation_report.txt"
    
    # 1. 파일 확인 및 로드
    if not os.path.exists(csv_path):
        print(f"Error: CSV file not found at {csv_path}")
        return
        
    try:
        # UTF-8 및 한글 호환을 위해 utf-8-sig로 읽음
        df = pd.read_csv(csv_path, encoding='utf-8-sig')
    except Exception as e:
        try:
            df = pd.read_csv(csv_path, encoding='cp949')
        except Exception as e2:
            print(f"Failed to read CSV: {e}\n{e2}")
            return
            
    # 컬럼 공백 제거
    df.columns = [col.strip() for col in df.columns]
    
    # 2. 검증 항목 초기화
    total_records = len(df)
    missing_images = []
    invalid_extensions = []
    duplicate_records = []
    
    # 3. 중복 record_id 검사
    id_counts = df['record_id'].value_counts()
    duplicates = id_counts[id_counts > 1]
    for rid, count in duplicates.items():
        duplicate_records.append({"record_id": rid, "count": count})
        
    # 4. 이미지 존재 여부 및 확장자 검사
    for idx, row in df.iterrows():
        rid = row['record_id']
        dtype = row['document_type']
        img_file = row['image_filename']
        
        if pd.isna(img_file):
            missing_images.append({"record_id": rid, "document_type": dtype, "image_filename": "N/A (Missing in CSV)"})
            continue
            
        img_file = str(img_file).strip()
        
        # 실제 경로 체크
        # os.path.exists가 윈도우 환경에서 경로 구분자(\ or /)를 잘 처리하지만 유연성을 위해 normpath 사용
        normalized_path = os.path.normpath(img_file)
        
        if not os.path.exists(normalized_path):
            missing_images.append({"record_id": rid, "document_type": dtype, "image_filename": img_file})
        
        # 확장자 체크
        _, ext = os.path.splitext(img_file)
        if ext.lower() not in ['.jpg', '.jpeg', '.png']:
            invalid_extensions.append({"record_id": rid, "image_filename": img_file, "extension": ext})

    # 5. 리포트 생성 및 저장
    os.makedirs(os.path.dirname(report_path), exist_ok=True)
    
    lines = []
    lines.append("======================================================================")
    lines.append("                Project 2 OCR 데이터 및 이미지 매칭 검증 보고서       ")
    lines.append("======================================================================")
    lines.append(f"1. 검증 요약")
    lines.append(f" - 총 정답 레코드 수: {total_records}건")
    lines.append(f" - 정상 매칭 이미지 수: {total_records - len(missing_images)}건")
    lines.append(f" - 누락 이미지 수: {len(missing_images)}건")
    lines.append(f" - 잘못된 확장자 수: {len(invalid_extensions)}건")
    lines.append(f" - 중복 Record ID 수: {len(duplicate_records)}건")
    lines.append("======================================================================")
    
    # 누락 이미지 표
    lines.append("\n2. 누락 이미지 목록")
    if missing_images:
        lines.append(f"| {'Record ID':<12} | {'Document Type':<15} | {'Expected Image Path':<60} |")
        lines.append(f"|{'-'*14}|{'-'*17}|{'-'*62}|")
        for item in missing_images:
            lines.append(f"| {item['record_id']:<12} | {item['document_type']:<15} | {item['image_filename']:<60} |")
    else:
        lines.append(" -> 누락된 이미지가 없습니다. (모든 이미지가 매칭 완료되었습니다!)")
        
    # 잘못된 확장자 표
    lines.append("\n3. 잘못된 확장자 목록")
    if invalid_extensions:
        lines.append(f"| {'Record ID':<12} | {'Extension':<10} | {'Expected Image Path':<60} |")
        lines.append(f"|{'-'*14}|{'-'*12}|{'-'*62}|")
        for item in invalid_extensions:
            lines.append(f"| {item['record_id']:<12} | {item['extension']:<10} | {item['image_filename']:<60} |")
    else:
        lines.append(" -> 잘못된 확장자를 가진 이미지가 없습니다.")
        
    # 중복 Record ID 표
    lines.append("\n4. 중복 Record ID 목록")
    if duplicate_records:
        lines.append(f"| {'Record ID':<15} | {'Count':<10} |")
        lines.append(f"|{'-'*17}|{'-'*12}|")
        for item in duplicate_records:
            lines.append(f"| {item['record_id']:<15} | {item['count']:<10} |")
    else:
        lines.append(" -> 중복된 Record ID가 없습니다. (고유성 검증 통과)")
        
    lines.append("\n======================================================================")
    lines.append("                         검증 작업 완료                               ")
    lines.append("======================================================================")
    
    report_content = "\n".join(lines)
    
    # 파일 저장
    with open(report_path, "w", encoding="utf-8") as f:
        f.write(report_content)
        
    # 콘솔 출력
    print(report_content)
    print(f"\n[성공] 검증 보고서가 '{report_path}'에 저장되었습니다.")

if __name__ == "__main__":
    main()

