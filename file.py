from openpyxl import load_workbook
import boto3
import json
import time

# Khởi tạo Bedrock client
bedrock = boto3.client('bedrock-runtime', region_name='us-east-1')

def translate_with_bedrock(text, source='Vietnamese', target='English'):
    """Dịch text sử dụng AWS Bedrock (Claude)"""
    if not text or not text.strip():
        return text
    
    try:
        prompt = f"""Translate the following {source} text to {target}. 
Only return the translated text, nothing else.

Text: {text}"""

        body = json.dumps({
            "anthropic_version": "bedrock-2023-05-31",
            "max_tokens": 1000,
            "messages": [
                {
                    "role": "user",
                    "content": prompt
                }
            ]
        })
        
        response = bedrock.invoke_model(
            modelId='anthropic.claude-3-haiku-20240307-v1:0',
            body=body
        )
        
        response_body = json.loads(response['body'].read())
        translated = response_body['content'][0]['text'].strip()
        
        return translated
        
    except Exception as e:
        print(f"Lỗi khi dịch '{text[:50]}...': {e}")
        return text

# Đọc file Excel
print("Đang đọc file Excel...")
wb = load_workbook('Human Resources (HR).xlsx', data_only=False)
ws = wb.active

# Đếm số ô cần dịch
total_cells = 0
for row in ws.iter_rows():
    for cell in row:
        if cell.value and isinstance(cell.value, str) and not str(cell.value).startswith('='):
            total_cells += 1

print(f"Tìm thấy {total_cells} ô cần dịch")
print("Bắt đầu dịch với AWS Bedrock...\n")

# Duyệt qua tất cả các ô
translated_count = 0
for row in ws.iter_rows():
    for cell in row:
        # Kiểm tra nếu ô có giá trị
        if cell.value:
            # Nếu là công thức (bắt đầu bằng =), giữ nguyên
            if isinstance(cell.value, str) and cell.value.startswith('='):
                print(f"Giữ nguyên công thức tại {cell.coordinate}: {cell.value}")
                continue
            
            # Nếu là text, dịch sang tiếng Anh
            if isinstance(cell.value, str) and cell.value.strip():
                original = cell.value
                print(f"Đang dịch {cell.coordinate}: {original[:50]}...")
                
                translated = translate_with_bedrock(cell.value)
                cell.value = translated
                translated_count += 1
                
                print(f"  → {translated[:50]}...")
                print(f"Tiến trình: {translated_count}/{total_cells}\n")
                
                # Delay nhỏ
                time.sleep(0.5)

# Lưu file mới
output_file = 'Human Resources (HR)_translated.xlsx'
wb.save(output_file)
print(f"\n✓ Hoàn thành! Đã dịch {translated_count} ô")
print(f"✓ File đã được lưu tại: {output_file}")
