import os
import csv
from docx import Document
from fpdf import FPDF

# Danh sách 15 câu hỏi tiếng Việt kèm đáp án
quiz_data = [
    {"type": "Multiple Choice", "q": "1. Thủ đô của Việt Nam là thành phố nào?", "opts": ["A. TP. Hồ Chí Minh", "B. Hà Nội", "C. Đà Nẵng", "D. Huế"], "a": "Đáp án: B. Hà Nội"},
    {"type": "Multiple Choice", "q": "2. Hành tinh nào gần Mặt trời nhất?", "opts": ["A. Sao Kim", "B. Sao Hỏa", "C. Sao Thủy", "D. Trái Đất"], "a": "Đáp án: C. Sao Thủy"},
    {"type": "Multiple Choice", "q": "3. Tác giả của tác phẩm 'Truyện Kiều' là ai?", "opts": ["A. Đoàn Thị Điểm", "B. Nguyễn Trãi", "C. Nguyễn Du", "D. Xuân Diệu"], "a": "Đáp án: C. Nguyễn Du"},
    {"type": "Multiple Choice", "q": "4. Số nào là số nguyên tố chẵn duy nhất?", "opts": ["A. 0", "B. 1", "C. 2", "D. 4"], "a": "Đáp án: C. 2"},
    {"type": "Multiple Choice", "q": "5. Đỉnh núi nào cao nhất thế giới?", "opts": ["A. Fansipan", "B. Phú Sĩ", "C. Everest", "D. K2"], "a": "Đáp án: C. Everest"},
    {"type": "True/False", "q": "6. Nước sôi ở 100 độ C trong điều kiện áp suất tiêu chuẩn.", "opts": ["Đúng", "Sai"], "a": "Đáp án: Đúng"},
    {"type": "True/False", "q": "7. Cá voi là một loài cá.", "opts": ["Đúng", "Sai"], "a": "Đáp án: Sai (Cá voi là động vật có vú)"},
    {"type": "True/False", "q": "8. Việt Nam thuộc khu vực Đông Nam Á.", "opts": ["Đúng", "Sai"], "a": "Đáp án: Đúng"},
    {"type": "True/False", "q": "9. Ánh sáng truyền đi chậm hơn âm thanh.", "opts": ["Đúng", "Sai"], "a": "Đáp án: Sai"},
    {"type": "True/False", "q": "10. Hình vuông là một hình chữ nhật đặc biệt.", "opts": ["Đúng", "Sai"], "a": "Đáp án: Đúng"},
    {"type": "Short Answer", "q": "11. Kể tên 3 tỉnh thành giáp biển ở Việt Nam.", "opts": [], "a": "Đáp án: Đà Nẵng, Nha Trang, Vũng Tàu"},
    {"type": "Short Answer", "q": "12. Đơn vị đo cường độ dòng điện là gì?", "opts": [], "a": "Đáp án: Ampe (A)"},
    {"type": "Short Answer", "q": "13. Ai là người đầu tiên đặt chân lên Mặt Trăng?", "opts": [], "a": "Đáp án: Neil Armstrong"},
    {"type": "Short Answer", "q": "14. Công thức hóa học của muối ăn là gì?", "opts": [], "a": "Đáp án: NaCl"},
    {"type": "Short Answer", "q": "15. Quốc hoa của Việt Nam là hoa gì?", "opts": [], "a": "Đáp án: Hoa Sen"}
]

def create_docx():
    """Tạo file Word (.docx)"""
    doc = Document()
    doc.add_heading('BÀI KIỂM TRA TỔNG HỢP (TIẾNG VIỆT)', 0)
    
    for item in quiz_data:
        doc.add_heading(f"Loại: {item['type']}", level=2)
        doc.add_paragraph(item['q'])
        for opt in item['opts']:
            doc.add_paragraph(opt, style='List Bullet')
        p = doc.add_paragraph()
        p.add_run(item['a']).bold = True
        doc.add_paragraph("-" * 30)
        
    doc.save('quiz_tieng_viet.docx')
    print("✅ Đã tạo file: quiz_tieng_viet.docx")

def create_pdf():
    """Tạo file PDF (.pdf) - Đã fix lỗi font và lỗi dòng kẻ"""
    pdf = FPDF()
    pdf.add_page()

    # Cấu hình font cho Windows
    font_path = "C:\\Windows\\Fonts\\Arial.ttf"
    if os.path.exists(font_path):
        pdf.add_font("ArialVN", "", font_path)
        pdf.set_font("ArialVN", size=12)
    else:
        pdf.set_font("Helvetica", size=12)
        print("⚠️ Cảnh báo: Không tìm thấy Arial.ttf.")

    pdf.set_font("ArialVN", size=16)
    pdf.cell(190, 10, "BÀI KIỂM TRA TIẾNG VIỆT (15 CÂU)", ln=1, align="C")
    pdf.ln(10)

    for item in quiz_data:
        pdf.set_font("ArialVN", size=10)
        pdf.multi_cell(190, 8, f"Loại: {item['type']}")
        
        pdf.set_font("ArialVN", size=11)
        pdf.multi_cell(190, 8, item['q'])
        
        pdf.set_font("ArialVN", size=10)
        for opt in item['opts']:
            pdf.multi_cell(190, 8, f"   - {opt}")
        
        pdf.set_font("ArialVN", size=10)
        pdf.multi_cell(190, 8, f"   >>> {item['a']}")
        
        pdf.ln(2)
        x, y = pdf.get_x(), pdf.get_y()
        pdf.line(x, y, x + 190, y)
        pdf.ln(4)

    pdf.output("quiz_tieng_viet.pdf")
    print("✅ Đã tạo file: quiz_tieng_viet.pdf")

def create_csv():
    """Tạo file Excel (.csv) từ dữ liệu json"""
    filename = 'quiz_tieng_viet.csv'
    
    # Định nghĩa Header cho file CSV
    header = ["QuestionType", "QuestionText", "OptionA", "OptionB", "OptionC", "OptionD", "CorrectAnswer"]
    
    with open(filename, mode='w', newline='', encoding='utf-8-sig') as file:
        writer = csv.writer(file)
        writer.writerow(header)
        
        for item in quiz_data:
            # Xử lý options: Vì số lượng options không cố định (MC=4, TF=2, Short=0)
            # Ta cần chuẩn hóa thành 4 cột A, B, C, D
            opts = item['opts']
            
            # Tạo list tạm đủ 4 phần tử rỗng
            row_opts = ["", "", "", ""]
            
            # Điền các options có sẵn vào list tạm
            for i, opt in enumerate(opts):
                if i < 4:
                    row_opts[i] = opt
            
            # Làm sạch phần đáp án (Bỏ chữ 'Đáp án: ' để CSV gọn hơn)
            clean_ans = item['a'].replace("Đáp án: ", "")

            writer.writerow([
                item["type"],
                item["q"],
                row_opts[0], # Cột OptionA
                row_opts[1], # Cột OptionB
                row_opts[2], # Cột OptionC
                row_opts[3], # Cột OptionD
                clean_ans
            ])

    print("✅ Đã tạo file: quiz_tieng_viet.csv")

if __name__ == "__main__":
    try:
        print("⏳ Đang khởi tạo dữ liệu...")
        create_docx()
        create_pdf()
        create_csv()
        print("\n🎉 HOÀN TẤT! Đã tạo xong 3 file: .docx, .pdf, .csv")
    except Exception as e:
        print(f"\n❌ Có lỗi xảy ra: {e}")