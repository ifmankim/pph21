import uvicorn
from fastapi import FastAPI, UploadFile, File, Request, HTTPException, Query
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from fastapi.templating import Jinja2Templates
from fastapi.staticfiles import StaticFiles
import pandas as pd
import numpy as np
import os
import re
import shutil
import io
from datetime import datetime
from typing import Optional

# Inisialisasi App
app = FastAPI(title="Payroll PPh21 Processor")

# --- KONFIGURASI ---
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
OUTPUT_FOLDER = os.path.join(BASE_DIR, 'output')

# Konfigurasi Folder
UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'output'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# Setup Template (Pastikan ada folder 'templates' berisi index.html)
templates = Jinja2Templates(directory="templates")

# Nama file output sebagai konstanta
SUMMARY_FILENAME = "output_pph21_bulanan.xlsx"
TEMPLATE_FILENAME = "output_pph21_template_harian.xlsx"
DETAIL_FILENAME = "output_pph21_detail.xlsx"
INPUT_TEMPLATE_FILENAME = "template_input_payroll.xlsx"


# --- BAGIAN LOGIC (TIDAK BERUBAH DARI CODE LAMA) ---

def extract_month_year(periode):
    # ... (Logika sama persis dengan kode Flask Anda) ...
    bulan_map = {
        'januari': '01', 'februari': '02', 'maret': '03', 'april': '04',
        'mei': '05', 'juni': '06', 'juli': '07', 'agustus': '08',
        'september': '09', 'oktober': '10', 'november': '11', 'desember': '12'
    }
    
    if pd.isna(periode):
        return "Unknown 2025", "2025-01"
    
    periode = str(periode).lower().strip()
    tahun_match = re.search(r'\b(20\d{2})\b', periode)
    tahun = tahun_match.group(1) if tahun_match else '2025'
    
    bulan_nama = None
    for bulan, angka in bulan_map.items():
        if bulan in periode:
            bulan_nama = bulan
            break
    
    if bulan_nama:
        return f"{bulan_nama.capitalize()} {tahun}", f"{tahun}-{bulan_map[bulan_nama]}"
    else:
        return f"Unknown {tahun}", f"{tahun}-01"

def hitung_distribusi_gaji_harian(monthly_salary):
    # ... (Logika sama persis dengan kode Flask Anda) ...
    if monthly_salary <= 0:
        return {
            'hk': 0, 'daily_distribution': [], 'total_pph21': 0,
            'avg_pph21_per_day': 0, 'calculation_method': 'invalid',
            'daily_pph21': []
        }
    
    if monthly_salary <= 62500000:
        hk = 25
        calculation_method = 'ptkp_optimization'
        ptkp_harian = 450000
        maksimal_gaji_harian = 2500000
        gaji_harian = [ptkp_harian] * hk
        total_ptkp = ptkp_harian * hk
        sisa_gaji = monthly_salary - total_ptkp
        
        if sisa_gaji > 0:
            for i in range(hk - 1, -1, -1):
                if sisa_gaji <= 0: break
                maksimal_tambahan = maksimal_gaji_harian - gaji_harian[i]
                tambahan = min(sisa_gaji, maksimal_tambahan)
                gaji_harian[i] += tambahan
                sisa_gaji -= tambahan
        
        pph21_harian = []
        for gaji in gaji_harian:
            if gaji <= ptkp_harian:
                pph21_harian.append(0)
            else:
                pph21_harian.append((gaji - ptkp_harian) * 0.005)
    else:
        hk = 30
        calculation_method = 'flat_distribution'
        gaji_per_hari = monthly_salary / hk
        gaji_harian = [gaji_per_hari] * hk
        pph21_harian = [gaji_per_hari * 0.005] * hk
    
    total_pph21 = sum(pph21_harian)
    avg_pph21_per_day = total_pph21 / hk if hk > 0 else 0
    
    return {
        'hk': hk,
        'daily_distribution': gaji_harian,
        'daily_pph21': pph21_harian,
        'total_pph21': total_pph21,
        'avg_pph21_per_day': avg_pph21_per_day,
        'calculation_method': calculation_method
    }

def create_pph21_daily_template(monthly_grouped):
    # ... (Logika sama persis) ...
    daily_template_rows = []
    for _, row in monthly_grouped.iterrows():
        if row['Status'] == 'Kena PPh21' and row['Total PPh21'] > 0:
            distribusi = hitung_distribusi_gaji_harian(row['Total Salary'])
            for day_idx, (gaji_hari, pph21_hari) in enumerate(zip(distribusi['daily_distribution'], distribusi['daily_pph21'])):
                if pph21_hari > 0:
                    daily_template_rows.append({
                        'Bulan': row['Bulan_Display'],
                        'Hari_ke': day_idx + 1,
                        'Nama': row['Nama'],
                        'ID': row['ID Driver'],
                        'Hub': row['Hub'],
                        'Gaji_Hari': int(gaji_hari),
                        'PPh_per_hari': int(pph21_hari),
                        'Metode': row['Distribusi_Info']['calculation_method']
                    })
    return daily_template_rows

def clean_salary_value(value):
    # ... (Logika sama persis) ...
    if pd.isna(value): return 0.0
    value_str = str(value).strip()
    try:
        return float(value_str)
    except ValueError:
        pass
    value_str = value_str.replace('Rp', '').replace('IDR', '').replace(' ', '')
    if ',' in value_str and '.' in value_str:
        value_str = value_str.replace('.', '').replace(',', '.')
    elif ',' in value_str:
        value_str = value_str.replace(',', '.')
    elif '.' in value_str:
        parts = value_str.split('.')
        if len(parts) > 2 or (len(parts) == 2 and len(parts[1]) > 2):
            value_str = value_str.replace('.', '')
    try:
        return float(value_str)
    except ValueError:
        return 0.0

def format_rupiah(value):
    try:
        value = float(value)
        return f"Rp. {value:,.0f}".replace(",", ".")
    except (ValueError, TypeError):
        return "Rp. 0"

# --- BAGIAN ROUTES (FASTAPI) ---

@app.get('/')
async def index(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})

@app.post('/upload')
async def upload(file: UploadFile = File(...)):
    # Simpan file upload
    filepath = os.path.join(UPLOAD_FOLDER, file.filename)
    
    try:
        with open(filepath, "wb") as buffer:
            shutil.copyfileobj(file.file, buffer)
            
        # Baca file Excel/CSV
        if file.filename.endswith('.csv'):
            df = pd.read_csv(filepath)
        else:
            df = pd.read_excel(filepath)

        # Bersihkan nama kolom
        df.columns = df.columns.str.strip()

        # Mapping kolom
        column_mapping = {}
        for col in df.columns:
            col_lower = col.lower()
            if 'hub' in col_lower: column_mapping[col] = 'Hub'
            elif 'area' in col_lower: column_mapping[col] = 'Area'
            elif 'driver name' in col_lower or 'nama' in col_lower: column_mapping[col] = 'Nama'
            elif 'id driver' in col_lower or 'driver id' in col_lower: column_mapping[col] = 'ID Driver'
            elif 'attendence' in col_lower or 'attendance' in col_lower or 'kehadiran' in col_lower: column_mapping[col] = 'HK'
            elif 'total basic commission' in col_lower or 'salary' in col_lower or 'gaji' in col_lower: column_mapping[col] = 'Total Salary'
            elif 'periode' in col_lower or 'period' in col_lower: column_mapping[col] = 'Periode'

        df = df.rename(columns=column_mapping)

        required_columns = ['Hub', 'Area', 'Nama', 'ID Driver', 'HK', 'Total Salary', 'Periode']
        missing_columns = [col for col in required_columns if col not in df.columns]
        
        if missing_columns:
            raise HTTPException(status_code=400, detail=f"Missing columns: {', '.join(missing_columns)}")

        # Proses Data
        df['Total Salary'] = df['Total Salary'].apply(clean_salary_value)
        df['HK'] = pd.to_numeric(df['HK'], errors='coerce').fillna(0)
        
        df = df.dropna(subset=['Nama', 'ID Driver', 'Periode'])
        df = df[df['HK'] > 0]
        
        if df.empty:
            raise HTTPException(status_code=400, detail="No valid data found after cleaning")

        month_year_data = df['Periode'].apply(extract_month_year)
        df['Bulan_Display'] = month_year_data.apply(lambda x: x[0])
        df['Bulan_Sort'] = month_year_data.apply(lambda x: x[1])
        
        monthly_grouped = df.groupby(['Bulan_Display', 'Bulan_Sort', 'ID Driver']).agg({
            'Hub': 'first', 'Area': 'first', 'Nama': 'first',
            'HK': 'sum', 'Total Salary': 'sum'
        }).reset_index()
        
        monthly_grouped['Distribusi_Info'] = monthly_grouped['Total Salary'].apply(hitung_distribusi_gaji_harian)
        monthly_grouped['HK_Optimal'] = monthly_grouped['Distribusi_Info'].apply(lambda x: x['hk'])
        monthly_grouped['Total PPh21'] = monthly_grouped['Distribusi_Info'].apply(lambda x: x['total_pph21'])
        monthly_grouped['PPh21 Per Day'] = monthly_grouped['Distribusi_Info'].apply(lambda x: x['avg_pph21_per_day'])
        monthly_grouped['Calculation_Method'] = monthly_grouped['Distribusi_Info'].apply(lambda x: x['calculation_method'])
        
        monthly_grouped['Avg Per Day'] = monthly_grouped.apply(
            lambda row: row['Total Salary'] / row['HK_Optimal'] if row['HK_Optimal'] > 0 else 0, axis=1
        )
        
        monthly_grouped['Status'] = monthly_grouped['Total PPh21'].apply(
            lambda x: 'Tidak Kena PPh21' if x == 0 else 'Kena PPh21'
        )

        # Generate Preview
        preview_rows = []
        for _, row in monthly_grouped.iterrows():
            calc_method = row['Calculation_Method']
            if calc_method == 'ptkp_optimization':
                method_info = f"Optimasi PTKP: {row['HK_Optimal']} HK"
                status_info = "≤ 62.5jt (25 HK + Optimasi)"
            elif calc_method == 'flat_distribution':
                method_info = f"Bagi Rata: {row['HK_Optimal']} HK"
                status_info = "> 62.5jt (30 HK + Flat)"
            else:
                method_info = "Unknown"
                status_info = "Invalid"
            
            preview_rows.append({
                "Bulan": row['Bulan_Display'],
                "Hub": row['Hub'],
                "Area": row['Area'],
                "Nama": row['Nama'],
                "ID Driver": row['ID Driver'],
                "HK": f"{int(row['HK'])} → {int(row['HK_Optimal'])}",
                "Total Basic Commission": format_rupiah(row['Total Salary']),
                "Total Basic Commission Value": float(row['Total Salary']),
                "Avg Per Day Formatted": format_rupiah(row['Avg Per Day']),
                "Avg Per Day Value": float(row['Avg Per Day']),
                "PPh21 Bulanan": format_rupiah(row['Total PPh21']),
                "PPh21 Bulanan Value": float(row['Total PPh21']),
                "PPh21 Per Day Formatted": format_rupiah(row['PPh21 Per Day']),
                "PPh21 Per Day Value": float(row['PPh21 Per Day']),
                "PTKP Info": method_info,
                "Method Info": status_info,
                "Status": row['Status']
            })

        # Export Files
        # 1. Summary
        export_summary = monthly_grouped[[
            'Bulan_Display', 'Hub', 'Area', 'Nama', 'ID Driver', 'HK', 'HK_Optimal',
            'Total Salary', 'Avg Per Day', 'Total PPh21', 'PPh21 Per Day', 'Calculation_Method', 'Status'
        ]].copy()
        export_summary.columns = [
            'Bulan', 'Hub', 'Area', 'Nama', 'ID Driver', 'HK Asli', 'HK Optimal', 
            'Total Pendapatan Bulanan', 'Rata-rata Per Hari', 'PPh21 Bulanan', 
            'PPh21 Rata-rata Per Hari', 'Metode Perhitungan', 'Status'
        ]
        export_summary.sort_values(['Bulan', 'Nama']).to_excel(os.path.join(OUTPUT_FOLDER, SUMMARY_FILENAME), index=False)

        # 2. Template Harian
        daily_rows = create_pph21_daily_template(monthly_grouped)
        pd.DataFrame(daily_rows or [], columns=['Bulan', 'Hari_ke', 'Nama', 'ID', 'Hub', 'Gaji_Hari', 'PPh_per_hari', 'Metode']).to_excel(
            os.path.join(OUTPUT_FOLDER, TEMPLATE_FILENAME), index=False
        )

        # 3. Detail
        detail_rows = []
        for _, row in monthly_grouped.iterrows():
            dist = row['Distribusi_Info']
            for day_idx in range(int(dist['hk'])):
                detail_rows.append({
                    'Bulan': row['Bulan_Display'], 'Nama': row['Nama'], 'ID Driver': row['ID Driver'],
                    'Hub': row['Hub'], 'Area': row['Area'], 'Hari_ke': day_idx + 1,
                    'Gaji_Harian': float(dist['daily_distribution'][day_idx]),
                    'PPh21_Harian': float(dist['daily_pph21'][day_idx]),
                    'HK_Asli': int(row['HK']), 'HK_Optimal': int(row['HK_Optimal']),
                    'Total_Pendapatan': float(row['Total Salary']), 'Total_PPh21': float(row['Total PPh21']),
                    'Metode_Perhitungan': row['Calculation_Method'], 'Status': row['Status']
                })
        pd.DataFrame(detail_rows).sort_values(['Bulan', 'Nama', 'Hari_ke']).to_excel(
            os.path.join(OUTPUT_FOLDER, DETAIL_FILENAME), index=False
        )

        return JSONResponse({
            "preview": preview_rows,
            "download_url": "/download",
            "download_detail_url": "/download-detail",
            "total_records": len(preview_rows),
            "total_pph21": sum(r['PPh21 Bulanan Value'] for r in preview_rows),
            "available_months": sorted(list(set(r['Bulan'] for r in preview_rows)))
        })

    except Exception as e:
        import traceback
        print(traceback.format_exc())
        raise HTTPException(status_code=500, detail=f"Error processing file: {str(e)}")

async def create_excel_response(filepath: str, default_filename: str, bulan: Optional[str] = None):
    """Helper untuk membaca, memfilter (jika perlu), dan mengirim file Excel."""
    if not os.path.exists(filepath):
        raise HTTPException(status_code=404, detail=f"File not found: {default_filename}")

    if not bulan or bulan == 'all':
        return FileResponse(filepath, filename=default_filename)

    try:
        df = pd.read_excel(filepath)
        if 'Bulan' not in df.columns:
            raise HTTPException(status_code=400, detail="Column 'Bulan' not found for filtering.")
        
        df_filtered = df[df['Bulan'] == bulan]
        
        # Buat file di memori
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df_filtered.to_excel(writer, index=False)
        output.seek(0)
        
        filtered_filename = f'{default_filename.split(".")[0]}_{bulan.replace(" ", "_")}.xlsx'
        
        return StreamingResponse(
            output,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename={filtered_filename}"}
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error creating filtered file: {str(e)}")

@app.get('/download')
async def download(bulan: Optional[str] = Query(None)):
    filepath = os.path.join(OUTPUT_FOLDER, SUMMARY_FILENAME)
    return await create_excel_response(filepath, SUMMARY_FILENAME, bulan)

@app.get('/download-template')
async def download_template(bulan: Optional[str] = Query(None)):
    filepath = os.path.join(OUTPUT_FOLDER, TEMPLATE_FILENAME)
    return await create_excel_response(filepath, TEMPLATE_FILENAME, bulan)

@app.get('/download-detail')
async def download_detail(bulan: Optional[str] = Query(None)):
    filepath = os.path.join(OUTPUT_FOLDER, DETAIL_FILENAME)
    return await create_excel_response(filepath, DETAIL_FILENAME, bulan)

@app.get('/download-input-template')
async def download_input_template():
    try:
        columns = ['Periode', 'Hub', 'Area', 'Driver Name', 'ID Driver', 'Attendence', 'Total Basic Commission']
        df = pd.DataFrame(columns=columns)
        df.loc[0] = ['Juni 2025', 'Jakarta', 'Jakarta Selatan', 'Contoh Nama', 'DRV001', 25, 15000000]

        filepath = os.path.join(OUTPUT_FOLDER, INPUT_TEMPLATE_FILENAME)
        df.to_excel(filepath, index=False)
        
        return FileResponse(filepath, filename=INPUT_TEMPLATE_FILENAME)
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

# Untuk menjalankan: uvicorn app:app --reload
if __name__ == "__main__":
    uvicorn.run("app:app", host="127.0.0.1", port=8000, reload=True)