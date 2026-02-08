#!/usr/bin/env python3
"""
請求書PDFを読み取り、Excelにまとめるスクリプト（GUI版）
"""
import pdfplumber
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
import re
from pathlib import Path
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox
import sys

def extract_invoice_data(pdf_path):
    """PDFから請求書情報を抽出"""
    data = {
        'ファイル名': Path(pdf_path).name,
        '請求先': '',
        '請求日': '',
        '請求書番号': '',
        '件名': '',
        '小計': '',
        '消費税': '',
        '合計金額': '',
        '支払期日': '',
        '明細': []
    }
    
    try:
        with pdfplumber.open(pdf_path) as pdf:
            # 全ページのテキストを結合
            text = ''
            for page in pdf.pages:
                text += page.extract_text() + '\n'
            
            # 請求先を抽出（「御中」の前の会社名）
            match = re.search(r'(.+?株式会社)\s*御中', text)
            if match:
                data['請求先'] = match.group(1).strip()
            
            # 請求日を抽出
            match = re.search(r'請求日\s*(\d{4}年\d{1,2}月\d{1,2}日)', text)
            if match:
                data['請求日'] = match.group(1)
            
            # 請求書番号を抽出
            match = re.search(r'請求書番号\s*(INV-\d+)', text)
            if match:
                data['請求書番号'] = match.group(1)
            
            # 件名を抽出
            match = re.search(r'件名\s*(.+?)(?:\n|小計)', text)
            if match:
                data['件名'] = match.group(1).strip()
            
            # 小計を抽出（内訳セクションから）
            match = re.search(r'10%対象\(税抜\)\s*(\d+,?\d*)円', text)
            if match:
                data['小計'] = match.group(1).replace(',', '')
            
            # 消費税を抽出（内訳セクションから）
            match = re.search(r'10%消費税\s*(\d+,?\d*)円', text)
            if match:
                data['消費税'] = match.group(1).replace(',', '')
            
            # 合計金額を抽出
            match = re.search(r'合計金額\s*(\d+,?\d*)円', text)
            if not match:
                match = re.search(r'(\d+,?\d*)円\s*支払期日', text)
            if match:
                data['合計金額'] = match.group(1).replace(',', '')
            
            # 支払期日を抽出（複数パターン対応）
            match = re.search(r'支払期日\s*(\d{4}年\d{1,2}月\d{1,2}日)', text)
            if not match:
                match = re.search(r'(\d{4}年\d{1,2}月\d{1,2}日)\s*(?:支店番号|振込先)', text)
            if match:
                data['支払期日'] = match.group(1)
            
            # 明細を抽出（表形式の場合）
            for page in pdf.pages:
                tables = page.extract_tables()
                for table in tables:
                    for row in table:
                        if row and len(row) >= 4:
                            # 「摘要」行や空行をスキップ
                            if row[0] and row[0] not in ['摘要', '内訳', '備考', '']:
                                # 数量・単価・金額が数字を含む行を明細として扱う
                                if any(re.search(r'\d', str(cell)) for cell in row[1:4] if cell):
                                    detail = {
                                        '摘要': str(row[0]).strip() if row[0] else '',
                                        '数量': str(row[1]).strip() if row[1] else '',
                                        '単価': str(row[2]).strip() if row[2] else '',
                                        '金額': str(row[3]).strip() if row[3] else ''
                                    }
                                    data['明細'].append(detail)
    
    except Exception as e:
        print(f"エラー: {pdf_path} - {str(e)}")
        data['エラー'] = str(e)
    
    return data

def create_excel(invoice_data_list, output_path):
    """抽出したデータをExcelに書き込み"""
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = '請求書一覧'
    
    # ヘッダー行
    headers = [
        'ファイル名', '請求先', '請求日', '請求書番号', '件名',
        '小計', '消費税', '合計金額', '支払期日', '明細'
    ]
    
    # ヘッダーを設定
    for col_idx, header in enumerate(headers, start=1):
        cell = sheet.cell(row=1, column=col_idx)
        cell.value = header
        cell.font = Font(bold=True)
        cell.fill = PatternFill(start_color='CCE5FF', end_color='CCE5FF', fill_type='solid')
        cell.alignment = Alignment(horizontal='center', vertical='center')
    
    # データを書き込み
    for row_idx, data in enumerate(invoice_data_list, start=2):
        sheet.cell(row=row_idx, column=1).value = data['ファイル名']
        sheet.cell(row=row_idx, column=2).value = data['請求先']
        sheet.cell(row=row_idx, column=3).value = data['請求日']
        sheet.cell(row=row_idx, column=4).value = data['請求書番号']
        sheet.cell(row=row_idx, column=5).value = data['件名']
        sheet.cell(row=row_idx, column=6).value = int(data['小計']) if data['小計'] else ''
        sheet.cell(row=row_idx, column=7).value = int(data['消費税']) if data['消費税'] else ''
        sheet.cell(row=row_idx, column=8).value = int(data['合計金額']) if data['合計金額'] else ''
        sheet.cell(row=row_idx, column=9).value = data['支払期日']
        
        # 明細をテキスト形式で結合
        details_text = '\n'.join([
            f"{d['摘要']} | {d['数量']} | {d['単価']} | {d['金額']}"
            for d in data['明細']
        ])
        sheet.cell(row=row_idx, column=10).value = details_text
    
    # 列幅を調整
    column_widths = {
        'A': 35,  # ファイル名
        'B': 25,  # 請求先
        'C': 15,  # 請求日
        'D': 20,  # 請求書番号
        'E': 30,  # 件名
        'F': 12,  # 小計
        'G': 12,  # 消費税
        'H': 12,  # 合計金額
        'I': 15,  # 支払期日
        'J': 50   # 明細
    }
    
    for col, width in column_widths.items():
        sheet.column_dimensions[col].width = width
    
    # 金額列の書式設定
    for row in range(2, len(invoice_data_list) + 2):
        for col in [6, 7, 8]:  # 小計、消費税、合計金額
            cell = sheet.cell(row=row, column=col)
            if cell.value:
                cell.number_format = '#,##0'
    
    wb.save(output_path)

def main():
    """メイン処理（GUI版）"""
    # GUIウィンドウを非表示にする
    root = tk.Tk()
    root.withdraw()
    
    # PDFフォルダを選択
    messagebox.showinfo(
        "請求書PDF変換ツール",
        "請求書PDFファイルが格納されているフォルダを選択してください"
    )
    
    pdf_folder = filedialog.askdirectory(
        title="請求書PDFフォルダを選択"
    )
    
    if not pdf_folder:
        messagebox.showwarning("キャンセル", "フォルダが選択されませんでした")
        return
    
    pdf_folder = Path(pdf_folder)
    
    # PDFファイルを検索
    pdf_files = list(pdf_folder.glob('*.pdf'))
    
    if not pdf_files:
        messagebox.showerror(
            "エラー",
            f"PDFファイルが見つかりませんでした。\n\n選択フォルダ: {pdf_folder}"
        )
        return
    
    # 処理確認
    result = messagebox.askyesno(
        "確認",
        f"{len(pdf_files)}個のPDFファイルが見つかりました。\n\n処理を開始しますか？"
    )
    
    if not result:
        return
    
    # 進捗表示用のウィンドウ（簡易版）
    progress_window = tk.Toplevel(root)
    progress_window.title("処理中...")
    progress_window.geometry("400x150")
    
    label = tk.Label(progress_window, text="PDFファイルを処理しています...", pady=20)
    label.pack()
    
    progress_label = tk.Label(progress_window, text="0 / 0", pady=10)
    progress_label.pack()
    
    root.update()
    
    # 各PDFから情報を抽出
    invoice_data_list = []
    for idx, pdf_file in enumerate(pdf_files, start=1):
        progress_label.config(text=f"{idx} / {len(pdf_files)}: {pdf_file.name}")
        root.update()
        
        data = extract_invoice_data(pdf_file)
        invoice_data_list.append(data)
    
    # 出力先を選択
    progress_window.destroy()
    
    output_path = filedialog.asksaveasfilename(
        title="Excelファイルの保存先を選択",
        defaultextension=".xlsx",
        filetypes=[("Excelファイル", "*.xlsx")],
        initialfile="請求書一覧.xlsx",
        initialdir=pdf_folder
    )
    
    if not output_path:
        messagebox.showwarning("キャンセル", "保存先が選択されませんでした")
        return
    
    # Excelファイルを作成
    try:
        create_excel(invoice_data_list, output_path)
        messagebox.showinfo(
            "完了",
            f"処理が完了しました！\n\n{len(pdf_files)}個のPDFを処理しました。\n\n保存先:\n{output_path}"
        )
    except Exception as e:
        messagebox.showerror("エラー", f"Excelファイルの作成中にエラーが発生しました:\n\n{str(e)}")

if __name__ == '__main__':
    main()
