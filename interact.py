import os
import pandas as pd
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import PatternFill
from openpyxl import Workbook
import tkinter as tk
from tkinter import filedialog

# 讓使用者選檔
root = tk.Tk()
root.withdraw()
file_path = filedialog.askopenfilename(
    title="請選擇要處理的檔案",
    filetypes=[("Excel or CSV files", "*.xlsx *.csv")]
)
if not file_path:
    print("❌ 未選擇任何檔案，程式結束。")
    exit()

base_name = os.path.splitext(os.path.basename(file_path))[0]
wb = Workbook()
highlight_yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
empty_fill = PatternFill(fill_type=None)

output_excel_folder = './Range Data'
export_folder = os.path.join('./exported_charts', base_name)
os.makedirs(output_excel_folder, exist_ok=True)
os.makedirs(export_folder, exist_ok=True)

output_excel_path = os.path.join(output_excel_folder, f'{base_name}_range_result.xlsx')

# 資料讀取（含標籤）
if file_path.endswith(".csv"):
    df = pd.read_csv(file_path, header=None)
    # 保留完整資料，包括時間軸（第一個column）
    data = df.iloc[15:].reset_index(drop=True)
    # 只對非時間軸的column進行數值轉換
    for col in data.columns[1:]:
        data[col] = pd.to_numeric(data[col], errors='coerce')
    labels = df.iloc[1]
    ws = wb.active
    ws.title = base_name
    for row in df.itertuples(index=False):
        ws.append(row)
    sheets = [(data, base_name, ws, labels)]
else:
    # 讀取Excel檔案（只有一個工作表）
    df = pd.read_excel(file_path, header=None)
    
    # 保留完整資料，包括時間軸（第一個column）
    data = df.iloc[15:].reset_index(drop=True)
    # 只對非時間軸的column進行數值轉換
    for col in data.columns[1:]:
        data[col] = pd.to_numeric(data[col], errors='coerce')
    
    labels = df.iloc[1]  # 第2行包含肌肉名稱標籤
    
    ws = wb.active
    ws.title = base_name
    
    # 將完整資料寫入工作表
    for row in df.itertuples(index=False):
        ws.append(row)
    
    sheets = [(data, base_name, ws, labels)]

force_exit = False

def interactive_plot(data, muscle_name, ws, labels):
    global force_exit
    for col in data.columns[1:]:  # 跳過第一個時間軸column
        if force_exit:
            break
        label = str(labels[col]).strip()
        if label not in ['Left Adductor Hallucis', 'Right Adductor Hallucis']:
            print(f"⏩ 跳過欄位 {col+1}，標籤為: '{label}'")
            continue

        clicked_points = []

        def redraw():
            plt.cla()
            # 檢查第一個column是否為數值型態，決定使用什麼作為x軸
            try:
                # 嘗試將第一個column轉換為數值
                x_axis = pd.to_numeric(data.iloc[:, 0], errors='coerce')
                if x_axis.isna().all():
                    # 如果第一個column無法轉換為數值，使用索引
                    x_axis = data.index
                    use_index = True
                else:
                    use_index = False
            except:
                # 如果出現任何錯誤，使用索引
                x_axis = data.index
                use_index = True
                
            plt.plot(x_axis, data.iloc[:, col], label=f'Trial {col+1}')
            plt.title(f'{muscle_name} - Trial {col+1}')
            plt.xlabel('Time (samples)')
            plt.ylabel('Amplitude (µV)')
            plt.grid(True)
            plt.legend()
            plt.text(0.02, 0.9, 'Left Click: Multi-Select\nBackspace: Undo\nRight Click: Skip\nEnter: Next\nQ: Exit & Save',
                     transform=plt.gca().transAxes, fontsize=12, verticalalignment='top',
                     bbox=dict(boxstyle="round", facecolor='wheat', alpha=0.5))
            for x_idx, y_val in clicked_points:
                x_display = x_idx if use_index else x_axis.iloc[x_idx]
                plt.scatter(x_display, y_val, color='red')
            plt.draw()

        def onclick(event):
            nonlocal clicked_points
            if event.button == 3:
                print("✅ 已跳過此圖")
                plt.close()
                return
            if event.xdata is not None and event.ydata is not None:
                # 檢查使用什麼作為x軸並找到最接近的索引
                try:
                    x_axis = pd.to_numeric(data.iloc[:, 0], errors='coerce')
                    if x_axis.isna().all():
                        # 使用索引，直接取最接近的整數索引
                        x_idx = int(round(event.xdata))
                        x_idx = max(0, min(x_idx, len(data) - 1))
                    else:
                        # 使用數值時間軸，找最接近的點
                        distances = abs(x_axis - event.xdata)
                        x_idx = distances.idxmin()
                except:
                    # 出現錯誤時使用索引
                    x_idx = int(round(event.xdata))
                    x_idx = max(0, min(x_idx, len(data) - 1))
                
                if 0 <= x_idx < len(data):
                    y_val = data.iloc[x_idx, col]
                    clicked_points.append((x_idx, y_val))
                    print(f"已選取: x={x_idx}, y={y_val}")
                    if len(clicked_points) % 2 == 0:
                        idx1, _ = clicked_points[-2]
                        idx2, _ = clicked_points[-1]
                        for r in range(min(idx1, idx2), max(idx1, idx2)+1):
                            ws.cell(row=r + 15, column=col + 1).fill = highlight_yellow
                    redraw()

        def onkey(event):
            nonlocal clicked_points
            global force_exit
            if event.key == 'q':
                force_exit = True
                plt.close()
            elif event.key == 'enter':
                plt.close()
            elif event.key == 'backspace' and clicked_points:
                removed = clicked_points.pop()
                print(f"↩️ 取消標註: x={removed[0]}")
                if len(clicked_points) % 2 == 1:
                    idx1, _ = clicked_points[-1]
                    idx2, _ = removed
                    for r in range(min(idx1, idx2), max(idx1, idx2)+1):
                        ws.cell(row=r + 15, column=col + 1).fill = empty_fill
                redraw()

        plt.figure(figsize=(12, 6))
        redraw()
        cid = plt.gcf().canvas.mpl_connect('button_press_event', onclick)
        kid = plt.gcf().canvas.mpl_connect('key_press_event', onkey)
        plt.show()

        # 將原始數據寫入Excel
        for r in range(len(data)):
            ws.cell(row=r + 15, column=col + 1, value=data.iloc[r, col])

def get_color_code(cell):
    if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
        rgb = cell.fill.start_color.rgb
        if len(rgb) == 8:
            rgb = rgb[2:]
        return rgb.upper()
    return None

def export_charts(excel_path):
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        data_rows, color_rows = [], []
        for row in ws.iter_rows(min_row=15):
            data_row, color_row = [], []
            for cell in row:
                data_row.append(cell.value)
                color_row.append(get_color_code(cell))
            data_rows.append(data_row)
            color_rows.append(color_row)

        df = pd.DataFrame(data_rows)
        # 只對非時間軸的column進行數值轉換
        for col in df.columns[1:]:
            df[col] = pd.to_numeric(df[col], errors='coerce')
        color_df = pd.DataFrame(color_rows)

        all_dir = os.path.join(export_folder, sheet_name.replace(' ', '_'), 'all')
        sel_dir = os.path.join(export_folder, sheet_name.replace(' ', '_'), 'selected')
        os.makedirs(all_dir, exist_ok=True)
        os.makedirs(sel_dir, exist_ok=True)

        for col in df.columns[1:]:  # 跳過第一個時間軸column
            # 匯出完整圖
            plt.figure(figsize=(12, 6))
            # 檢查第一個column是否為數值
            try:
                x_axis = pd.to_numeric(df.iloc[:, 0], errors='coerce')
                if x_axis.isna().all():
                    x_axis = df.index
                    use_index = True
                else:
                    use_index = False
            except:
                x_axis = df.index
                use_index = True
                
            plt.plot(x_axis, df.iloc[:, col], label=f'{sheet_name} - Trial {col+1}')
            plt.title(f'{sheet_name} - Trial {col+1}')
            plt.xlabel('Time (samples)')
            plt.ylabel('Amplitude (µV)')
            plt.grid(True)
            plt.legend()

            in_yellow = False
            for idx in range(len(df)):
                color = color_df.iloc[idx, col]
                if color == 'FFFF00':
                    if not in_yellow:
                        start_idx = idx
                        in_yellow = True
                else:
                    if in_yellow:
                        if use_index:
                            plt.axvspan(start_idx, idx - 1, color='yellow', alpha=0.3)
                        else:
                            plt.axvspan(x_axis.iloc[start_idx], x_axis.iloc[idx - 1], color='yellow', alpha=0.3)
                        in_yellow = False
            if in_yellow:
                if use_index:
                    plt.axvspan(start_idx, len(df) - 1, color='yellow', alpha=0.3)
                else:
                    plt.axvspan(x_axis.iloc[start_idx], x_axis.iloc[len(df) - 1], color='yellow', alpha=0.3)

            filename_all = f"{sheet_name.replace(' ', '_')}_Trial_{col+1}.png"
            plt.savefig(os.path.join(all_dir, filename_all))
            plt.close()
            print(f"📤 匯出完整圖: {filename_all}")

            # 匯出被標記的區段圖
            yellow_regions = []
            in_region = False
            for idx in range(len(df)):
                if color_df.iloc[idx, col] == 'FFFF00':
                    if not in_region:
                        start_idx = idx
                        in_region = True
                else:
                    if in_region:
                        yellow_regions.append((start_idx, idx - 1))
                        in_region = False
            if in_region:
                yellow_regions.append((start_idx, len(df) - 1))

            for i, (start, end) in enumerate(yellow_regions):
                segment = df.iloc[start:end + 1, col]
                if use_index:
                    x_segment = range(start, end + 1)
                else:
                    x_segment = x_axis.iloc[start:end + 1]
                plt.figure(figsize=(12, 6))
                plt.plot(x_segment, segment, label=f'{sheet_name} - Trial {col+1} - Segment {i+1}')
                plt.title(f'{sheet_name} - Trial {col+1} - Segment {i+1}')
                plt.xlabel('Time (samples)')
                plt.ylabel('Amplitude (µV)')
                plt.grid(True)
                plt.legend()
                filename_sel = f"{sheet_name.replace(' ', '_')}_Trial_{col+1}_Segment_{i+1}.png"
                plt.savefig(os.path.join(sel_dir, filename_sel))
                plt.close()
                print(f"🎯 匯出標記圖: {filename_sel}")

def remove_non_mep_rows(data_rows):
    """
    移除第2行到第14行的非MEP訊號資料
    移除第1行（標題）和第1個column（時間軸）
    只保留純粹的MEP訊號數據
    """
    if len(data_rows) < 15:
        return data_rows
    
    # 只保留第15行以後（MEP資料），跳過標題行
    mep_data = data_rows[14:]    # 第15行以後
    
    # 移除每一行的第一個column（時間軸），只保留MEP訊號數據
    cleaned_rows = []
    for row in mep_data:
        if len(row) > 1:  # 確保row至少有2個column
            new_row = row[1:]  # 移除第一個column（時間軸）
            cleaned_rows.append(new_row)
        elif len(row) == 1:  # 如果只有1個column，則跳過這一行
            continue
        else:  # 空行也加入，保持資料完整性
            cleaned_rows.append(row)
    
    return cleaned_rows

def compact_columns(data_rows):
    """
    刪除空白column並將有數值的column排列相鄰
    """
    if not data_rows:
        return data_rows
    
    # 找出最大column數
    max_cols = max(len(row) for row in data_rows)
    
    # 檢查每個column是否為空白
    non_empty_cols = []
    for col_idx in range(max_cols):
        has_value = False
        for row in data_rows:
            if col_idx < len(row) and row[col_idx] is not None and str(row[col_idx]).strip() != '':
                has_value = True
                break
        if has_value:
            non_empty_cols.append(col_idx)
    
    # 重新組織資料，只保留非空白column
    compacted_rows = []
    for row in data_rows:
        new_row = []
        for col_idx in non_empty_cols:
            if col_idx < len(row):
                new_row.append(row[col_idx])
            else:
                new_row.append(None)
        compacted_rows.append(new_row)
    
    return compacted_rows

def export_filtered_foot_data(excel_path):
    save_dir = r"./exported_foot_data/"
    os.makedirs(save_dir, exist_ok=True)
    print(f"📁 確保目標資料夾存在：{save_dir}")

    wb = openpyxl.load_workbook(excel_path, data_only=False)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        data_rows, label_row = [], None
        color_rows = []
        
        for i, row in enumerate(ws.iter_rows()):
            row_values = [cell.value for cell in row]
            if i == 1:
                label_row = row_values
            data_rows.append(row_values)
            
            # 從第15行開始收集顏色資訊（對應原始檔案的第15行）
            if i >= 14:  # 修改：從索引14開始（對應第15行）
                color_row = [get_color_code(cell) for cell in row]
                color_rows.append(color_row)

        # 找出腳部肌肉的column
        filtered_cols = [i for i, label in enumerate(label_row) if str(label).strip() in ['Left Adductor Hallucis', 'Right Adductor Hallucis']]
        if not filtered_cols:
            continue

        # 建立處理後的資料 - 只保留腳部肌肉及其Binary標註，移除時間軸
        processed_rows = []
        
        # 處理標題行 - 不包含時間軸
        header_row = []
        for j in filtered_cols:
            original_label = str(label_row[j]).strip()
            header_row.append(original_label)  # 原始標籤
            header_row.append(f"{original_label}_Binary")  # Binary標籤
        processed_rows.append(header_row)
        
        # 處理MEP資料行（從第15行開始，對應 data_rows 的索引14）
        # 修正：直接使用 color_rows 的索引，因為 color_rows 已經是從第15行開始的
        for i in range(len(color_rows)):  # color_rows 對應第15行開始的資料
            new_row = []
            data_row_idx = i  # 修改：對應到 data_rows 的實際索引（第15行開始）
            
            for j in filtered_cols:
                # 加入原始MEP數值（從第15行開始）
                new_row.append(data_rows[data_row_idx][j])
                
                # 加入對應的0/1標註
                if i < len(color_rows) and j < len(color_rows[i]):
                    if color_rows[i][j] == 'FFFF00':
                        new_row.append(1)
                    else:
                        new_row.append(0)
                else:
                    new_row.append(0)
            
            processed_rows.append(new_row)
        
        # 應用第一個函式：移除非MEP訊號行（保留標題行和MEP資料）
        print(f"🔧 正在移除非MEP訊號行...")
        cleaned_rows = remove_non_mep_rows_no_timeaxis(processed_rows)
        
        # 轉換為DataFrame並輸出CSV
        df_output = pd.DataFrame(cleaned_rows)
        
        # 設定輸出路徑（CSV格式）
        csv_filename = f"{os.path.splitext(os.path.basename(excel_path))[0]}_{sheet_name.replace(' ', '_')}_binary.csv"
        new_path = os.path.join(save_dir, csv_filename)
        
        # 輸出為CSV（不包含索引和標題）
        df_output.to_csv(new_path, index=False, header=False)
        
        print(f"✅ 完成 {sheet_name} 的資料處理")
        print(f"📁 已匯出腳部肌肉二進位資料至：{new_path}")

    print("✅ 所有CSV檔案匯出完成。")

def remove_non_mep_rows_no_timeaxis(data_rows):
    """
    移除第2行到第14行的非MEP訊號資料
    移除第1行（標題）
    只保留第15行以後（MEP資料）
    不包含時間軸column
    """
    if len(data_rows) < 15:
        return data_rows
    
    # 只保留第15行以後（MEP資料），不保留標題行
    mep_data = data_rows[14:]    # 第15行以後
    
    # 直接返回MEP資料，沒有標題行
    return mep_data

def remove_non_mep_rows_keep_structure(data_rows):
    """
    移除第2行到第14行的非MEP訊號資料
    保留第1行（標題）和第15行以後（MEP資料）
    保持完整的column結構，包括時間軸
    """
    if len(data_rows) < 15:
        return data_rows
    
    # 保留第1行（標題）和第15行以後（MEP資料）
    header_row = [data_rows[0]]  # 第1行
    mep_data = data_rows[14:]    # 第15行以後
    
    # 重新設定時間軸column（第一個column）從1開始
    for i, row in enumerate(mep_data):
        if len(row) > 0:  # 確保row不是空的
            row[0] = i + 1  # 從1開始計數
    
    cleaned_rows = header_row + mep_data
    
    return cleaned_rows

# ✅ 主流程
try:
    for data, name, ws, labels in sheets:
        interactive_plot(data, name, ws, labels)
finally:
    wb.save(output_excel_path)
    print("✅ 已儲存為:", output_excel_path)
    export_charts(output_excel_path)
    export_filtered_foot_data(output_excel_path)
    print("✅ 所有圖形與腳部二進位資料匯出完成。")