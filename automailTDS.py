import os
import glob
import time
import pandas as pd
import numpy as np
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

# --- MANDATORY THREAD FIX ---
import matplotlib
matplotlib.use('Agg') 
import matplotlib.pyplot as plt

from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

import os

import os
import time

# --- SECURE CREDENTIALS (Pulled from Windows Environment) ---
EMAIL_USER = os.getenv('MY_EMAIL_USER')
EMAIL_PASS = os.getenv('MY_EMAIL_PASS')

# --- FILE & DATA SETTINGS ---
TARGET_FILE = 'TDS.xlsx'   # Your Excel filename
DATE_ROW = 4               # Row 5 in Excel
DATA_START_ROW = 15        # Row 16 in Excel
NAME_COL = 2               # Column C (Sampling Point Names)
START_COL = 6              # Column G (Where dates/data start)

# Safety check for credentials
if not EMAIL_USER or not EMAIL_PASS:
    print("❌ ERROR: Email credentials not found in Windows Environment Variables!")
    print("Check your 'MY_EMAIL_USER' and 'MY_EMAIL_PASS' settings.")


def send_email_report(file_list, df_plot=None):
    """Sends reports with a summary of high TDS points in the email body."""
    print(f"[{time.strftime('%H:%M:%S')}] Preparing email summary...")
    
    msg = MIMEMultipart()
    msg['From'] = f"Matthew (TDS Auto-Monitor) <{EMAIL_USER}>"
    msg['To'] = f"{EMAIL_USER}, boss_email@company.com" # <--- Add her email here
    msg['Subject'] = f"📊 TDS Status Report: {time.strftime('%Y-%m-%d %H:%M')}"

    # --- GENERATE DYNAMIC BODY TEXT ---
    body = "The TDS analysis has been updated.\n\n"
    
    if df_plot is not None and not df_plot.empty:
        # Get the most recent entries (last date in the sheet)
        latest_date = df_plot['Date'].iloc[-1]
        latest_data = df_plot[df_plot['Date'] == latest_date]
        
        # Filter for points needing attention
        danger_points = latest_data[latest_data['TDS_Value'] > 700]
        warning_points = latest_data[(latest_data['TDS_Value'] >= 500) & (latest_data['TDS_Value'] <= 700)]
        
        body += f"Summary for {latest_date}:\n"
        body += "-" * 30 + "\n"
        
        if not danger_points.empty:
            body += "🚨 DANGER (>700 ppm):\n"
            for _, r in danger_points.iterrows():
                body += f"  • {r['SAMPLING_POINT']}: {r['TDS_Value']} ppm\n"
        
        if not warning_points.empty:
            body += "\n⚠️ WARNING (500-700 ppm):\n"
            for _, r in warning_points.iterrows():
                body += f"  • {r['SAMPLING_POINT']}: {r['TDS_Value']} ppm\n"
        
        if danger_points.empty and warning_points.empty:
            body += "✅ All sampling points are within normal limits.\n"
    
    body += "\nSee attached charts for full details."
    msg.attach(MIMEText(body, 'plain'))

    # --- ATTACH FILES ---
    for file_path in file_list:
        if os.path.exists(file_path):
            with open(file_path, "rb") as attachment:
                part = MIMEBase("application", "octet-stream")
                part.set_payload(attachment.read())
                encoders.encode_base64(part)
                part.add_header("Content-Disposition", f"attachment; filename= {file_path}")
                msg.attach(part)

    try:
        with smtplib.SMTP("smtp.gmail.com", 587) as server:
            server.starttls()
            server.login(EMAIL_USER, EMAIL_PASS)
            server.send_message(msg)
        print("[Email] Summary sent successfully!")
    except Exception as e:
        print(f"[Email Error] {e}")

# --- IMPORTANT: Update the call inside run_tds_analysis ---
# Find the line where you call the function and change it to:
# send_email_report(generated_files, df_plot)

def run_tds_analysis():
    print(f"\n[{time.strftime('%H:%M:%S')}] Change detected. Processing {TARGET_FILE}...")
    
    # Cleanup old reports
    for f in glob.glob("TDS_Report_Part_*.png") + ["TDS_Final_Averages.png"]:
        try: os.remove(f)
        except: pass

    try:
        # Robust Read: Handle Excel File Locks
        df_raw = None
        for i in range(5):
            try:
                df_raw = pd.read_excel(TARGET_FILE, header=None, engine='openpyxl')
                break
            except PermissionError:
                time.sleep(1)
        
        if df_raw is None:
            print("[Error] Could not access Excel file. It might be locked.")
            return

        # Coordinates
        DATE_ROW, DATA_START_ROW, NAME_COL, START_COL = 4, 15, 2, 6

        # Dynamic Column Scanner
        raw_dates = df_raw.iloc[DATE_ROW, START_COL:].tolist()
        valid_date_info, date_names = [], []

        for i, d in enumerate(raw_dates):
            d_str = str(d).strip()
            if pd.isna(d) or d_str in ['nan', 'None', '', 'TOTAL', 'Total']: break
            if 'Unnamed' not in d_str and 'TDS' not in d_str:
                valid_date_info.append((START_COL + i, d_str))
                date_names.append(d_str)

        if not date_names: return

        # Data Cleaning
        data_rows = df_raw.iloc[DATA_START_ROW:].copy()
        df_clean = pd.DataFrame({'SAMPLING_POINT': data_rows.iloc[:, NAME_COL].ffill()})
        for col_idx, d_name in valid_date_info:
            df_clean[d_name] = pd.to_numeric(df_raw.iloc[DATA_START_ROW:, col_idx], errors='coerce')

        df_melted = pd.melt(df_clean, id_vars=['SAMPLING_POINT'], value_vars=date_names, var_name='Date', value_name='TDS_Value')
        df_plot = df_melted.dropna(subset=['TDS_Value']).copy()
        df_plot = df_plot[(df_plot['TDS_Value'] >= 0) & (df_plot['TDS_Value'] <= 1500)]

        def get_c(v): return '#FF0000' if v > 700 else ('#FFA500' if v >= 500 else '#2E8B57')
        df_plot['Point_Color'] = df_plot['TDS_Value'].apply(get_c)

        # 1. SCATTER REPORTS
        batch_size = 5
        generated_files = []
        for i in range(0, len(date_names), batch_size):
            batch_num = (i // batch_size) + 1
            curr_dates = date_names[i : i + batch_size]
            df_b = df_plot[df_plot['Date'].isin(curr_dates)].copy()
            if df_b.empty: continue

            df_b = df_b.sort_values(by=['Date', 'TDS_Value', 'SAMPLING_POINT'])
            df_b['collision_count'] = df_b.groupby(['Date', 'TDS_Value']).cumcount()

            plt.figure(figsize=(18, 11))
            plt.grid(True, axis='y', linestyle='--', alpha=0.7, zorder=0) # GRIDLINE
            plt.scatter(df_b['Date'], df_b['TDS_Value'], c=df_b['Point_Color'], s=250, edgecolors='black', zorder=3, alpha=0.8)

            for _, r in df_b.iterrows():
                offset = r['collision_count'] * 30
                plt.text(r['Date'], r['TDS_Value'] + offset, f" {r['SAMPLING_POINT']}", 
                         fontsize=8, fontweight='bold', va='bottom', bbox=dict(facecolor='white', alpha=0.6, edgecolor='none'))

            plt.axhline(y=500, color='orange', ls='--', label='Warning (500)')
            plt.axhline(y=700, color='red', ls='--', label='Danger (700)')
            plt.ylim(0, 1600)
            plt.title(f'TDS Analysis: {curr_dates[0]} to {curr_dates[-1]}', fontsize=20, pad=20)
            plt.legend(loc='upper right')
            plt.tight_layout()
            fname = f'TDS_Report_Part_{batch_num}.png'
            plt.savefig(fname, dpi=120)
            generated_files.append(fname)
            plt.close()

        # 2. AVERAGES REPORT
        df_avg = df_plot.groupby('SAMPLING_POINT')['TDS_Value'].mean().reset_index().sort_values(by='TDS_Value')
        df_avg['Color'] = df_avg['TDS_Value'].apply(get_c)
        
        plt.figure(figsize=(12, len(df_avg) * 0.4))
        plt.grid(True, axis='x', linestyle=':', alpha=0.5, zorder=0) # GRIDLINE
        bars = plt.barh(df_avg['SAMPLING_POINT'], df_avg['TDS_Value'], color=df_avg['Color'], edgecolor='black', zorder=3)
        for b in bars:
            plt.text(b.get_width() + 10, b.get_y() + b.get_height()/2, f'{b.get_width():.1f} ppm', va='center', fontweight='bold')
        
        plt.axvline(x=500, color='orange', ls='--')
        plt.axvline(x=700, color='red', ls='--')
        plt.title('Overall Average TDS per Sampling Point', fontsize=18, pad=20)
        plt.xlim(0, 1600)
        plt.tight_layout()
        plt.savefig('TDS_Final_Averages.png', dpi=120)
        generated_files.append('TDS_Final_Averages.png')
        plt.close()

        # 3. SEND EMAIL
        send_email_report(generated_files)
        print(f"[Success] Processed {len(date_names)} columns. All reports sent.")

    except Exception as e:
        print(f"[Error] Global Failure: {e}")

class ExcelHandler(FileSystemEventHandler):
    last_run = 0
    def on_modified(self, event):
        if event.src_path.endswith(TARGET_FILE) and "~$" not in event.src_path:
            if time.time() - self.last_run > 5: # Debounce
                self.last_run = time.time()
                time.sleep(2) 
                run_tds_analysis()

if __name__ == "__main__":
    print("🚀 TDS LIVE MONITOR ACTIVE...")
    run_tds_analysis() 
    observer = Observer()
    observer.schedule(ExcelHandler(), path='.', recursive=False)
    observer.start()
    try:
        while True: time.sleep(5)
    except KeyboardInterrupt:
        observer.stop()
    observer.join()