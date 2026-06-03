# -*- coding: utf-8 -*-
import os
import sys
import json
import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# =========================================================================
# SpreadSheetBot: Google Sheets / Excel 自動整形生成プログラム
# =========================================================================

def get_drive_backup_path():
    """
    Google Driveのデスクトップ同期フォルダ（マイドライブ）のパスを動的に取得します。
    """
    try:
        if os.path.exists("G:\\"):
            # ドライブ直下の隠しフォルダ（.で始まるもの）を除外して本物のマイドライブを取得
            subdirs = [d.name for d in os.scandir("G:\\") if d.is_dir() and not d.name.startswith(".")]
            if subdirs:
                drive_path = os.path.join("G:\\", subdirs[0], "Backup_00_Apps")
                return drive_path
    except Exception as e:
        print(f"Warning: Failed to detect Google Drive path: {e}", file=sys.stderr)
    return None

def load_source_data():
    """
    ScrapeBotが収集した macbook_data.json を読み込みます。
    ファイルが存在しない場合は、ポートフォリオ動作用の高品質なダミーデータを生成して返します。
    """
    source_path = "s:\\00_Apps\\ScrapeBot\\macbook_data.json"
    if os.path.exists(source_path):
        try:
            with open(source_path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception as e:
            print(f"Error loading source file: {e}. Falling back to sample data.", file=sys.stderr)
            
    # フォールバック用の高品質サンプルデータ（本番に近い構造）
    return [
        {
            "name": "MacBook Air 13.6\" M4/16GB/256GB Midnight",
            "price": 169800,
            "status": "新品",
            "url": "https://store.shopping.yahoo.co.jp/sample-item-1",
            "shop_name": "トライスリー",
            "attributes": {"cpu": "M4", "memory": "16GB", "storage": "256GB"}
        },
        {
            "name": "MacBook Air 13\" Early 2026 M5/16GB/512GB Skyblue",
            "price": 164800,
            "status": "中古Aランク",
            "url": "https://iosys.co.jp/sample-item-2",
            "shop_name": "イオシス",
            "attributes": {"cpu": "Apple M5", "memory": "16GB", "storage": "512GB"}
        },
        {
            "name": "MacBook Pro 14\" Late 2025 M5 Pro/32GB/1TB Spaceblack",
            "price": 299800,
            "status": "中古Aランク",
            "url": "https://iosys.co.jp/sample-item-3",
            "shop_name": "イオシス",
            "attributes": {"cpu": "Apple M5 Pro", "memory": "32GB", "storage": "1TB"}
        },
        {
            "name": "MacBook Air 15\" Early 2025 M4/16GB/512GB Silver",
            "price": 179800,
            "status": "中古Bランク",
            "url": "https://iosys.co.jp/sample-item-4",
            "shop_name": "イオシス",
            "attributes": {"cpu": "Apple M4", "memory": "16GB", "storage": "512GB"}
        },
        {
            "name": "MacBook Pro 16\" Early 2026 M5 Pro/48GB/1TB Spaceblack",
            "price": 465800,
            "status": "未使用品",
            "url": "https://iosys.co.jp/sample-item-5",
            "shop_name": "イオシス",
            "attributes": {"cpu": "Apple M5 Pro", "memory": "48GB", "storage": "1TB"}
        }
    ]

def build_excel_report(data, dest_path):
    """
    データを整理し、openpyxlを用いてデザイン性の高いフォーマット済みのExcelを作成します。
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "MacBook相場レポート"
    
    # グリッド線を表示する設定（一部のExcel環境で非表示になるのを防ぐため）
    ws.views.sheetView[0].showGridLines = True
    
    # --- カラーパレットと書式の定義 (Slate & Steel Palette) ---
    font_family = "Segoe UI"
    
    # フォント定義
    title_font = Font(name=font_family, size=16, bold=True, color="1F2937")
    subtitle_font = Font(name=font_family, size=9, italic=True, color="6B7280")
    header_font = Font(name=font_family, size=10, bold=True, color="FFFFFF")
    bold_font = Font(name=font_family, size=10, bold=True)
    normal_font = Font(name=font_family, size=10)
    small_font = Font(name=font_family, size=9, color="4B5563")
    
    # 背景色（塗りつぶし）定義
    header_fill = PatternFill(start_color="34495E", end_color="34495E", fill_type="solid") # シックなセイルブルー
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")  # 偶数行用の極薄グレー
    metric_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid") # 指標カード背景
    
    # 状態別のソフトカラータグ（条件付き書式に近い効果を目視用に適用）
    status_fills = {
        "新品": PatternFill(start_color="E6F4EA", end_color="E6F4EA", fill_type="solid"),      # ソフトグリーン
        "未使用品": PatternFill(start_color="E8F0FE", end_color="E8F0FE", fill_type="solid"),  # ソフトブルー
        "中古Aランク": PatternFill(start_color="FCF8E3", end_color="FCF8E3", fill_type="solid"),# ソフトイエロー
    }
    status_fonts = {
        "新品": Font(name=font_family, size=9, color="137333", bold=True),
        "未使用品": Font(name=font_family, size=9, color="1A73E8", bold=True),
        "中古Aランク": Font(name=font_family, size=9, color="B06000", bold=True),
    }
    
    # 罫線（極細ボーダー）の定義
    thin_border_side = Side(border_style="thin", color="E2E8F0")
    cell_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    double_bottom_border = Border(bottom=Side(border_style="double", color="34495E"))

    # --- 1. タイトルブロックの作成 ---
    ws["B2"] = "MacBook 市場相場自動解析レポート"
    ws["B2"].font = title_font
    
    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws["B3"] = f"出力日時: {now_str} | ScrapeBot データソース自動連携"
    ws["B3"].font = subtitle_font
    
    # --- 2. 統計情報カード（KPIブロック）の構築 ---
    # 動的にデータ数を取得して計算する数式を埋め込みます
    data_start_row = 10
    data_end_row = data_start_row + len(data) - 1
    
    ws["B5"] = "総アイテム数"
    ws["B6"] = f"=COUNTA(B{data_start_row}:B{data_end_row})"
    
    ws["C5"] = "平均価格"
    ws["C6"] = f"=AVERAGE(E{data_start_row}:E{data_end_row})"
    
    ws["D5"] = "最安値"
    ws["D6"] = f"=MIN(E{data_start_row}:E{data_end_row})"
    
    ws["E5"] = "最高値"
    ws["E6"] = f"=MAX(E{data_start_row}:E{data_end_row})"
    
    # KPIブロックの装飾ループ
    for col_char in ["B", "C", "D", "E"]:
        ws[f"{col_char}5"].font = small_font
        ws[f"{col_char}5"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{col_char}5"].fill = metric_fill
        ws[f"{col_char}5"].border = cell_border
        
        ws[f"{col_char}6"].font = bold_font
        ws[f"{col_char}6"].alignment = Alignment(horizontal="center", vertical="center")
        ws[f"{col_char}6"].border = cell_border
        if col_char in ["C", "D", "E"]:
            ws[f"{col_char}6"].number_format = '"¥"#,##0'
            
    # KPIエリアの高さを調整
    ws.row_dimensions[5].height = 20
    ws.row_dimensions[6].height = 28

    # --- 3. メインテーブルのヘッダー定義 ---
    headers = [
        "商品名", "ショップ名", "状態区分", "価格 (税込)", 
        "CPU", "メモリ", "ストレージ", "URL"
    ]
    
    header_row = 9
    for i, header in enumerate(headers, start=2): # B列（Index 2）から開始
        cell = ws.cell(row=header_row, column=i, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = cell_border
        
    ws.row_dimensions[header_row].height = 26

    # --- 4. データ行の流し込みと個別フォーマット ---
    for row_idx, item in enumerate(data, start=data_start_row):
        # 偶数行のみ薄い背景色を設定（ゼブラカラー）
        current_fill = zebra_fill if row_idx % 2 == 0 else PatternFill(fill_type=None)
        
        # 属性情報のパース（安全に値を取得）
        attrs = item.get("attributes", {})
        cpu = attrs.get("cpu", "-")
        mem = attrs.get("memory", "-")
        store = attrs.get("storage", "-")
        
        # セルへの値セット
        c_name  = ws.cell(row=row_idx, column=2, value=item.get("name", ""))
        c_shop  = ws.cell(row=row_idx, column=3, value=item.get("shop_name", ""))
        c_stat  = ws.cell(row=row_idx, column=4, value=item.get("status", ""))
        c_price = ws.cell(row=row_idx, column=5, value=item.get("price", 0))
        c_cpu   = ws.cell(row=row_idx, column=6, value=cpu)
        c_mem   = ws.cell(row=row_idx, column=7, value=mem)
        c_store = ws.cell(row=row_idx, column=8, value=store)
        
        # URLをハイパーリンク形式に変換して記述
        url_val = item.get("url", "")
        c_url   = ws.cell(row=row_idx, column=9)
        if url_val:
            c_url.value = f'=HYPERLINK("{url_val}", "リンクを開く")'
            c_url.font = Font(name=font_family, size=9, color="1A73E8", underline="single")
        else:
            c_url.value = "-"
            c_url.font = normal_font

        # 基本スタイルと罫線の適用
        for col_idx in range(2, 10):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = cell_border
            if cell != c_url and cell != c_stat: # 特別な個別フォントが指定されていないセル
                cell.font = normal_font
            if current_fill.fill_type:
                cell.fill = current_fill

        # 配置と表示形式の調整
        c_name.alignment = Alignment(horizontal="left", vertical="center")
        c_shop.alignment = Alignment(horizontal="center", vertical="center")
        c_stat.alignment = Alignment(horizontal="center", vertical="center")
        c_price.alignment = Alignment(horizontal="right", vertical="center")
        c_cpu.alignment = Alignment(horizontal="center", vertical="center")
        c_mem.alignment = Alignment(horizontal="center", vertical="center")
        c_store.alignment = Alignment(horizontal="center", vertical="center")
        c_url.alignment = Alignment(horizontal="center", vertical="center")
        
        # 金額を3桁カンマ区切りに設定
        c_price.number_format = '"¥"#,##0'
        
        # 状態別のカスタムカラータグ適用（見栄えの良さを追求）
        status_val = item.get("status", "")
        if status_val in status_fills:
            c_stat.fill = status_fills[status_val]
            c_stat.font = status_fonts[status_val]
            
        ws.row_dimensions[row_idx].height = 22

    # --- 5. 列幅の自動フィット調整 ---
    # 文字数に応じて最適な列幅を自動計算して反映します（URL数式や日本語対応）
    for col in range(2, 10):
        col_letter = get_column_letter(col)
        max_len = 0
        for cell in ws[col_letter]:
            if cell.row < header_row:
                continue # タイトルやKPI行の長い文字による列幅肥大化を防止
            if cell.value:
                # 日本語などのマルチバイト文字を考慮した簡易長さ計算（全角は2文字分とカウント）
                val_str = str(cell.value)
                if val_str.startswith("="): 
                    # 数式が入っている場合は、表示用ダミーの短めの長さを設定
                    char_len = 12
                else:
                    char_len = sum(2 if ord(c) > 127 else 1 for c in val_str)
                if char_len > max_len:
                    max_len = char_len
        # 最低幅12、最大幅50の範囲で自動フィット
        ws.column_dimensions[col_letter].width = max(min(max_len + 4, 50), 12)

    # A列および上部に少しマージンを設けるために幅・高さを調整
    ws.column_dimensions["A"].width = 3
    ws.row_dimensions[1].height = 15

    # 保存
    wb.save(dest_path)
    print(f"Success: Report generated at {dest_path}")

def main():
    print("SpreadSheetBot: Loading source data...")
    data = load_source_data()
    print(f"Loaded {len(data)} items.")

    # ローカルの実行ディレクトリ内に生成
    local_output = "macbook_market_report.xlsx"
    build_excel_report(data, local_output)

    # Google Drive がマウントされている場合はそちらにも自動転送
    drive_dir = get_drive_backup_path()
    if drive_dir:
        if not os.path.exists(drive_dir):
            os.makedirs(drive_dir, exist_ok=True)
        drive_output = os.path.join(drive_dir, "macbook_market_report.xlsx")
        build_excel_report(data, drive_output)
        print("Successfully synced report to Google Drive.")
    else:
        print("Google Drive backup path not detected. Skipping sync.")

if __name__ == "__main__":
    main()
