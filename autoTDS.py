import os
import glob
import time
import pandas as pd
import numpy as np

# --- MANDATORY THREAD FIX (Prevents GUI Errors) ---
import matplotlib
matplotlib.use('Agg') 
import matplotlib.pyplot as plt

from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

# 1. THE CORE PROCESSING ENGINE
def run_tds_analysis():
    print(f"\n[{time.strftime('%H:%M:%S')}] Change detected. Processing TDS.xlsx...")
    
    # Cleanup old reports to avoid "Ghost" files from previous runs
    for f in glob.glob("TDS_Report_Part_*.png") + ["TDS_Final_Averages.png"]:
        try:
            os.remove(f)
        except:
            pass

    try:
        # Wait for Excel to finish writing the file
        time.sleep(2)
        df_raw = pd.read_excel('TDS.xlsx', header=None, engine='openpyxl')
        
        # --- FIXED STARTING COORDINATES ---
        DATE_ROW = 4         # Row 5
        DATA_START_ROW = 15  # Row 16
        NAME_COL = 2         # Column C
        START_COL = 6        # Column G (Index 6)

        # --- DYNAMIC COLUMN SCANNER ---
        # We look at the Date Row from Column G to the very end of the sheet
        raw_dates = df_raw.iloc[DATE_ROW, START_COL:].tolist()
        valid_date_info = []
        date_names = []

        for i, d in enumerate(raw_dates):
            d_str = str(d).strip()
            # STOP scanning if we hit an empty column or a "Total" column
            if pd.isna(d) or d_str in ['nan', 'None', '', 'TOTAL', 'Total']:
                break
            
            if 'Unnamed' not in d_str and 'TDS' not in d_str:
                valid_date_info.append((START_COL + i, d_str))
                date_names.append(d_str)

        if not date_names:
            print("[Warning] No dates found. Check if Row 5 is empty.")
            return

        # Extract & Clean Data
        data_rows = df_raw.iloc[DATA_START_ROW:].copy()
        df_clean = pd.DataFrame({'SAMPLING_POINT': data_rows.iloc[:, NAME_COL].ffill()})
        
        for col_idx, d_name in valid_date_info:
            df_clean[d_name] = pd.to_numeric(df_raw.iloc[DATA_START_ROW:, col_idx], errors='coerce')

        # Filter "Billion-Value" Ghosts and empty points
        df_melted = pd.melt(df_clean, id_vars=['SAMPLING_POINT'], value_vars=date_names, var_name='Date', value_name='TDS_Value')
        df_plot = df_melted.dropna(subset=['TDS_Value']).copy()
        
        # We allow up to 1500; anything higher is treated as an error/meta-data
        df_plot = df_plot[(df_plot['TDS_Value'] >= 0) & (df_plot['TDS_Value'] <= 1500)]
        df_plot = df_plot[df_plot['SAMPLING_POINT'].astype(str).str.strip() != '']

        # Color Logic
        def get_c(v): return '#FF0000' if v > 700 else ('#FFA500' if v >= 500 else '#2E8B57')
        df_plot['Point_Color'] = df_plot['TDS_Value'].apply(get_c)

        # 2. GENERATE SCATTER REPORTS (Automatic Batching)
        batch_size = 5
        for i in range(0, len(date_names), batch_size):
            batch_num = (i // batch_size) + 1
            curr_dates = date_names[i : i + batch_size]
            df_b = df_plot[df_plot['Date'].isin(curr_dates)].copy()
            if df_b.empty: continue

            df_b = df_b.sort_values(by=['Date', 'TDS_Value', 'SAMPLING_POINT'])
            df_b['collision_count'] = df_b.groupby(['Date', 'TDS_Value']).cumcount()

            plt.figure(figsize=(18, 11))
            plt.scatter(df_b['Date'], df_b['TDS_Value'], c=df_b['Point_Color'], s=250, edgecolors='black', zorder=3, alpha=0.8)

            for _, r in df_b.iterrows():
                offset = r['collision_count'] * 30
                plt.text(r['Date'], r['TDS_Value'] + offset, f" {r['SAMPLING_POINT']}", 
                         fontsize=8, fontweight='bold', va='bottom', bbox=dict(facecolor='white', alpha=0.6, edgecolor='none'))

            plt.axhline(y=500, color='orange', ls='--', label='Warning (500)')
            plt.axhline(y=700, color='red', ls='--', label='Danger (700)')
            plt.ylim(0, 1600)
            plt.title(f'TDS Analysis: {curr_dates[0]} to {curr_dates[-1]}', fontsize=20, pad=20)
            plt.ylabel('TDS (ppm)')
            plt.legend(loc='upper right')
            plt.tight_layout()
            plt.savefig(f'TDS_Report_Part_{batch_num}.png', dpi=120) 
            plt.close()

        # 3. GENERATE AVERAGES REPORT
        df_avg = df_plot.groupby('SAMPLING_POINT')['TDS_Value'].mean().reset_index().sort_values(by='TDS_Value')
        df_avg['Color'] = df_avg['TDS_Value'].apply(get_c)
        
        plt.figure(figsize=(12, len(df_avg) * 0.4))
        bars = plt.barh(df_avg['SAMPLING_POINT'], df_avg['TDS_Value'], color=df_avg['Color'], edgecolor='black')
        for b in bars:
            plt.text(b.get_width() + 10, b.get_y() + b.get_height()/2, f'{b.get_width():.1f} ppm', va='center', fontweight='bold')
        
        plt.axvline(x=500, color='orange', ls='--')
        plt.axvline(x=700, color='red', ls='--')
        plt.title('Overall Average TDS per Sampling Point', fontsize=18, pad=20)
        plt.xlim(0, 1600)
        plt.tight_layout()
        plt.savefig('TDS_Final_Averages.png', dpi=120)
        plt.close()

        print(f"[Success] {len(date_names)} columns processed. Reports updated.")

    except Exception as e:
        print(f"[Error] Failed to process Excel: {e}")

# 4. WATCHDOG EVENT HANDLER (With Hidden File Filter)
class ExcelHandler(FileSystemEventHandler):
    def on_modified(self, event):
        # Trigger only on the main file, ignore hidden Excel temp files (~$)
        if event.src_path.endswith("TDS.xlsx") and "~$" not in event.src_path:
            time.sleep(2) # Wait for Excel to finish its save dance
            if os.path.exists(event.src_path):
                run_tds_analysis()

# 5. START THE MONITOR
if __name__ == "__main__":
    print("-" * 50)
    print("TDS DYNAMIC LIVE MONITOR STARTING...")
    print("Instructions: Keep terminal open. Save TDS.xlsx to auto-update.")
    print("-" * 50)
    
    run_tds_analysis() 
    
    observer = Observer()
    # Path='.' means it monitors the folder the script is sitting in
    observer.schedule(ExcelHandler(), path='.', recursive=False)
    observer.start()

    try:
        while True:
            time.sleep(5)
    except KeyboardInterrupt:
        print("\nStopping monitor...")
        observer.stop()
    observer.join()