import os
from pypdf import PdfReader, PdfWriter
import openpyxl

def split_pdf_from_excel(excel_path, pdf_path, output_dir="Output_PDFs"):
    """
    指定 Main 工作表 + 純 openpyxl 暴力讀取版
    """
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    print(f"\n正在讀取 Excel: {excel_path}...")
    
    # ==========================================
    # 1. 檢查並載入 PDF
    # ==========================================
    if not os.path.exists(pdf_path):
        print(f"❌ 錯誤：找不到 PDF 檔案 '{pdf_path}'！")
        print("請確認 PDF 檔案是否放在與 Python 程式同一個資料夾內，且檔名完全正確。")
        return
        
    print(f"正在載入 PDF: {pdf_path}")
    reader = PdfReader(pdf_path)
    total_pages = len(reader.pages)
    print(f"ℹ️ 讀取成功！這份 PDF 總共有 {total_pages} 頁。\n")

    # ==========================================
    # 2. 直接載入 Excel 工作表
    # ==========================================
    try:
        # data_only=True 確保讀到的是值而不是公式
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        
        # 🎯 已經為你精準鎖定 "Main" 工作表
        if "Main" not in wb.sheetnames:
            print("❌ 錯誤：找不到名為 'Main' 的工作表！")
            return
        ws = wb["Main"]
    except Exception as e:
        print(f"❌ 讀取 Excel 發生錯誤: {e}")
        return

    success_count = 0

    # ==========================================
    # 3. 逐行暴力讀取 A, B, C 欄位 (從第 2 列開始，跳過第一列標題)
    # ==========================================
    for row in range(2, ws.max_row + 1):
        # 直接指定：column=1(A欄), column=2(B欄), column=3(C欄)
        bill_code_val = ws.cell(row=row, column=1).value
        from_val = ws.cell(row=row, column=2).value
        to_val = ws.cell(row=row, column=3).value
        
        # 如果起始頁或結束頁是空白的，就跳過這行
        if from_val is None or to_val is None:
            continue
            
        try:
            start_page = int(from_val)  
            end_page = int(to_val)      
            
            if bill_code_val is not None:
                output_name = str(bill_code_val).strip()
            else:
                output_name = f"split_{start_page}_to_{end_page}"
                
        except ValueError:
            # 遇到無法轉成數字的資料會自動跳過
            continue

        # 檢查頁碼是否合理
        if start_page < 1 or end_page > total_pages or start_page > end_page:
            print(f"⚠️ 跳過 [{output_name}]: 頁碼設定有誤 (設定: {start_page}-{end_page}, PDF總頁數: {total_pages})")
            continue

        writer = PdfWriter()

        # 提取頁面 (Python 索引從 0 開始，所以 start_page 需減 1)
        for page_num in range(start_page - 1, end_page):
            writer.add_page(reader.pages[page_num])

        # 儲存檔案
        output_filepath = os.path.join(output_dir, f"{output_name}.pdf")
        with open(output_filepath, "wb") as output_pdf:
            writer.write(output_pdf)

        print(f"✅ 成功建立: {output_name}.pdf (第 {start_page} 到 {end_page} 頁)")
        success_count += 1

    if success_count == 0:
        print("\n⚠️ 程式執行完畢，但沒有建立任何檔案。")
    else:
        print(f"\n🎉 完美！成功分割了 {success_count} 個 PDF 檔案！請去 Output_PDFs 資料夾查看。")

# ==========================================
# 執行區塊：請在這裡填寫正確的 PDF 檔案名稱
# ==========================================
if __name__ == "__main__":
    EXCEL_FILE = "SOA project.xlsm"   
    # 👇 請務必將下面這行改成你實際的 PDF 檔名！
    SOURCE_PDF = "你的原始檔案.pdf"   
    
    split_pdf_from_excel(EXCEL_FILE, SOURCE_PDF)