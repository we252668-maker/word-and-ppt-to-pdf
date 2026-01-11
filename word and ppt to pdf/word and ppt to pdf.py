import os
import sys
import win32com.client
import pythoncom
from pathlib import Path

def convert_word_to_pdf(input_path, output_path=None):
    """
    將 Word 文件轉換為 PDF
    :param input_path: Word 文件路徑
    :param output_path: 輸出的 PDF 路徑 (可選)
    :return: 轉換後的 PDF 路徑
    """
    try:
        # 初始化 COM 庫
        pythoncom.CoInitialize()
        
        # 創建 Word 應用程序對象
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = False
        
        # 打開 Word 文件
        doc = word.Documents.Open(input_path)
        
        # 設置輸出 PDF 路徑
        if output_path is None:
            output_path = os.path.splitext(input_path)[0] + ".pdf"
        
        # 轉換為 PDF
        doc.SaveAs(output_path, FileFormat=17)  # 17 代表 PDF 格式
        
        # 關閉文件並退出 Word
        doc.Close()
        word.Quit()
        
        # 釋放 COM 資源
        pythoncom.CoUninitialize()
        
        print(f"轉換成功: {os.path.basename(input_path)} -> {os.path.basename(output_path)}")
        return output_path
        
    except Exception as e:
        print(f"轉換失敗: {str(e)}")
        return None

def convert_ppt_to_pdf(input_path, output_path=None):
    """
    將 PowerPoint 文件轉換為 PDF
    :param input_path: PowerPoint 文件路徑
    :param output_path: 輸出的 PDF 路徑 (可選)
    :return: 轉換後的 PDF 路徑
    """
    try:
        # 初始化 COM 庫
        pythoncom.CoInitialize()
        
        # 創建 PowerPoint 應用程序對象
        ppt = win32com.client.Dispatch("PowerPoint.Application")
        ppt.Visible = True
        
        # 打開 PowerPoint 文件
        presentation = ppt.Presentations.Open(input_path, WithWindow=False)
        
        # 設置輸出 PDF 路徑
        if output_path is None:
            output_path = os.path.splitext(input_path)[0] + ".pdf"
        
        # 轉換為 PDF
        presentation.SaveAs(output_path, 32)  # 32 代表 PDF 格式
        
        # 關閉文件並退出 PowerPoint
        presentation.Close()
        ppt.Quit()
        
        # 釋放 COM 資源
        pythoncom.CoUninitialize()
        
        print(f"轉換成功: {os.path.basename(input_path)} -> {os.path.basename(output_path)}")
        return output_path
        
    except Exception as e:
        print(f"轉換失敗: {str(e)}")
        return None

def get_valid_file_path(prompt, extensions):
    """
    獲取有效的文件路徑
    :param prompt: 提示信息
    :param extensions: 允許的文件擴展名
    :return: 文件路徑
    """
    while True:
        file_path = input(prompt).strip()
        
        if file_path.lower() == 'q':
            return None
            
        if not file_path:
            print("請輸入文件路徑！")
            continue
            
        # 檢查文件是否存在
        if not os.path.exists(file_path):
            print("文件不存在，請重新輸入！")
            continue
            
        # 檢查文件擴展名
        _, ext = os.path.splitext(file_path)
        if ext.lower() not in extensions:
            print(f"文件類型無效！請輸入 {', '.join(extensions)} 文件")
            continue
            
        return file_path

def main():
    print("=" * 50)
    print("Word/PPT 轉 PDF 轉檔工具")
    print("=" * 50)
    
    while True:
        print("\n請選擇操作：")
        print("1. Word 轉 PDF")
        print("2. PowerPoint 轉 PDF")
        print("3. 離開")
        
        choice = input("請輸入選擇 (1-3): ").strip()
        
        if choice == '1':
            # Word 轉 PDF
            file_path = get_valid_file_path(
                "\n請輸入 Word 文件路徑 (.doc, .docx) 或輸入 'q' 返回: ", 
                ['.doc', '.docx']
            )
            
            if file_path is None:
                continue
                
            output_path = input("請輸入輸出的 PDF 路徑 (直接按 Enter 使用預設名稱): ").strip()
            if not output_path:
                output_path = None
                
            convert_word_to_pdf(file_path, output_path)
            
        elif choice == '2':
            # PowerPoint 轉 PDF
            file_path = get_valid_file_path(
                "\n請輸入 PowerPoint 文件路徑 (.ppt, .pptx) 或輸入 'q' 返回: ", 
                ['.ppt', '.pptx']
            )
            
            if file_path is None:
                continue
                
            output_path = input("請輸入輸出的 PDF 路徑 (直接按 Enter 使用預設名稱): ").strip()
            if not output_path:
                output_path = None
                
            convert_ppt_to_pdf(file_path, output_path)
            
        elif choice == '3':
            print("\n感謝使用，再見！")
            break
            
        else:
            print("無效的選擇，請輸入 1-3！")

if __name__ == "__main__":
    # 添加當前目錄到系統路徑，確保能找到 win32com
    sys.path.append(os.path.dirname(os.path.abspath(__file__)))
    main()
