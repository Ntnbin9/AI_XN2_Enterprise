from tkinter import messagebox
import win32com.client


def open_excel_test():
    try:
        excel = win32com.client.Dispatch("Excel.Application")
        excel.Visible = True
        wb = excel.Workbooks.Add()
        ws = wb.Worksheets(1)
        ws.Range("A1").Value = "AI XN2 Enterprise"
        ws.Range("A3").Value = "STT"
        ws.Range("B3").Value = "Nội dung"
        ws.Range("C3").Value = "Trạng thái"
        ws.Range("A4").Value = 1
        ws.Range("B4").Value = "Kiểm tra Excel AI"
        ws.Range("C4").Value = "Thành công"
        ws.Columns("A:C").AutoFit()
    except Exception as e:
        messagebox.showerror("Lỗi Excel", str(e))
