from fastapi import FastAPI, File, UploadFile, HTTPException
from fastapi.responses import JSONResponse
import io
import csv
from docx import Document
from pypdf import PdfReader

app = FastAPI(title="Document Parser Service", version="1.1.0")


@app.get("/")
async def root():
    """Health check endpoint"""
    return {"status": "ok", "service": "Document Parser Service"}


@app.post("/parse")
async def parse_document(file: UploadFile = File(...)):
    """
    Parse uploaded document file (.docx, .pdf, or .csv) and extract text content.
    
    Args:
        file: Uploaded document file
        
    Returns:
        JSON with filename, content_type, and extracted text
    """
    
    # Get file extension
    filename = file.filename
    if not filename:
        raise HTTPException(status_code=400, detail="Filename is required")
    
    # Lấy đuôi file và chuyển về chữ thường
    file_ext = filename.lower().split('.')[-1]
    
    # Validate file type (Đã thêm 'csv')
    allowed_extensions = ['docx', 'pdf', 'csv']
    if file_ext not in allowed_extensions:
        raise HTTPException(
            status_code=400, 
            detail=f"Unsupported file type: .{file_ext}. Supported types: {', '.join(allowed_extensions)}"
        )
    
    try:
        # Read file content
        content = await file.read()
        file_stream = io.BytesIO(content)
        
        extracted_text = ""
        
        # --- LOGIC XỬ LÝ DOCX ---
        if file_ext == 'docx':
            doc = Document(file_stream)
            # Nối các đoạn văn bản lại với nhau
            extracted_text = '\n'.join([paragraph.text for paragraph in doc.paragraphs if paragraph.text.strip()])
            
        # --- LOGIC XỬ LÝ PDF ---
        elif file_ext == 'pdf':
            pdf_reader = PdfReader(file_stream)
            text_parts = []
            for page in pdf_reader.pages:
                page_text = page.extract_text()
                if page_text:
                    text_parts.append(page_text)
            extracted_text = '\n'.join(text_parts)

        # --- LOGIC XỬ LÝ CSV (MỚI) ---
        elif file_ext == 'csv':
            # Decode nội dung file csv (dùng utf-8-sig để xử lý BOM nếu file từ Excel)
            # Chuyển bytes thành string để thư viện csv đọc được
            csv_text = content.decode("utf-8-sig")
            
            # Dùng StringIO để giả lập file object từ string
            csv_reader = csv.DictReader(io.StringIO(csv_text))
            
            rows_text = []
            for row in csv_reader:
                # Format từng dòng CSV thành đoạn văn bản chuẩn
                # Cấu trúc này khớp với output của PDF/DOCX để AI dễ đọc
                
                # Lấy dữ liệu (dùng .get để tránh lỗi nếu thiếu cột)
                q_type = row.get("QuestionType", "Unknown Type")
                q_text = row.get("QuestionText", "")
                ans = row.get("CorrectAnswer", "")
                
                # Bắt đầu dựng text
                item_str = f"Loại: {q_type}\n"
                item_str += f"Câu hỏi: {q_text}\n"
                
                # Xử lý các lựa chọn A, B, C, D
                opts = []
                if row.get("OptionA"): opts.append(f"A. {row.get('OptionA')}")
                if row.get("OptionB"): opts.append(f"B. {row.get('OptionB')}")
                if row.get("OptionC"): opts.append(f"C. {row.get('OptionC')}")
                if row.get("OptionD"): opts.append(f"D. {row.get('OptionD')}")
                
                if opts:
                    # Nối các lựa chọn, mỗi lựa chọn một dòng có gạch đầu dòng
                    item_str += "\n".join([f"- {o}" for o in opts]) + "\n"
                
                # Thêm đáp án và đường kẻ phân cách
                item_str += f">>> Đáp án: {ans}\n"
                item_str += "-" * 30 # Đường kẻ ngang
                
                rows_text.append(item_str)
            
            extracted_text = "\n".join(rows_text)
        
        return JSONResponse(
            status_code=200,
            content={
                "filename": filename,
                "content_type": file.content_type,
                "text": extracted_text
            }
        )
        
    except Exception as e:
        # In lỗi ra console để debug nếu cần
        print(f"Error parsing file: {str(e)}")
        raise HTTPException(
            status_code=500,
            detail=f"Error parsing file: {str(e)}"
        )

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)