#!/usr/bin/env python3
"""
請求書PDFを読み取り、Excelにまとめるスクリプト
"""
import pdfplumber
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
import re
from pathlib import Path
from datetime import datetime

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
    print(f"Excelファイルを作成しました: {output_path}")

def main():
    """メイン処理"""
    # PDFファイルがあるフォルダを指定
    pdf_folder = Path('/Users/taketoshi/Documents/TransformNavi事業関連/請求書/2期/') 
    
    # PDFファイルを検索
    pdf_files = list(pdf_folder.glob('*.pdf'))
    
    if not pdf_files:
        print("PDFファイルが見つかりませんでした")
        return
    
    print(f"{len(pdf_files)}個のPDFファイルを処理します...")
    
    # 各PDFから情報を抽出
    invoice_data_list = []
    for pdf_file in pdf_files:
        print(f"処理中: {pdf_file.name}")
        data = extract_invoice_data(pdf_file)
        invoice_data_list.append(data)
    
    # Excelファイルを作成
    output_path = '/Users/taketoshi/Documents/TransformNavi事業関連/請求書/2期/請求書一覧.xlsx'
    create_excel(invoice_data_list, output_path)
    
    print("処理完了!")

if __name__ == '__main__':
    main()
