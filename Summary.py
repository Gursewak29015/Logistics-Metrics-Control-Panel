import pandas as pd
import numpy as np
import os
import glob
import requests
import urllib3
from datetime import datetime, timedelta
import random

# ===============================
# CORPORATE PROXY SSL FIX
# ===============================
# This stops Python from spamming your console with security warnings
# when bypassing the corporate firewall SSL certificate.
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ===============================
# CONFIGURATION
# ===============================

BASE_DIR = r"C:\Users\guruo\Downloads"

OUTPUT_FILE = os.path.join(BASE_DIR, "autometrik_logistics_master.csv")
COMPILED_SUMMARY_CSV = os.path.join(BASE_DIR, "autometrik_compiled_summary.csv")
COMPILED_SUMMARY_EXCEL = os.path.join(BASE_DIR, "autometrik_compiled_summary.xlsx")

# Your specific Apps Script Webhook URL
WEBHOOK_URL = "https://script.google.com/macros/s/AKfycbxO7pD0psowTS4u0KRgOG7M8l6sJGZjbT3zxa26QcxgsJz5za95eKalWc4FxFQnqj35/exec"

START_DATE = "2026-01-01"
RESET_OLD_DATA = False  # Set to True if you ever want to delete all files and start over!

# 300+ Indian Logistics Hubs
HUB_BASE_PERFORMANCE = {
    # Tier 1 & Major Metros
    "Delhi_Hub": 0.93, "Mumbai_Hub": 0.92, "Bangalore_Hub": 0.90, "Chennai_Hub": 0.91,
    "Hyderabad_Hub": 0.91, "Kolkata_Hub": 0.86, "Pune_Hub": 0.89, "Ahmedabad_Hub": 0.88,
   
    # North India
    "Chandigarh_Hub": 0.89, "Jaipur_Hub": 0.85, "Lucknow_Hub": 0.84, "Kanpur_Hub": 0.83,
    "Agra_Hub": 0.81, "Varanasi_Hub": 0.80, "Amritsar_Hub": 0.83, "Ludhiana_Hub": 0.84,
    "Dehradun_Hub": 0.82, "Jalandhar_Hub": 0.82, "Jammu_Hub": 0.79, "Srinagar_Hub": 0.75,
    "Gurgaon_Hub": 0.90, "Noida_Hub": 0.90, "Faridabad_Hub": 0.87, "Ghaziabad_Hub": 0.86,
    "Meerut_Hub": 0.81, "Allahabad_Hub": 0.80, "Bareilly_Hub": 0.79, "Moradabad_Hub": 0.78,
    "Aligarh_Hub": 0.79, "Saharanpur_Hub": 0.78, "Gorakhpur_Hub": 0.77, "Bikaner_Hub": 0.79,
    "Ajmer_Hub": 0.80, "Udaipur_Hub": 0.81, "Bhilwara_Hub": 0.78, "Alwar_Hub": 0.79,
    "Shimla_Hub": 0.76, "Rohtak_Hub": 0.81, "Panipat_Hub": 0.82, "Karnal_Hub": 0.81,
    "Hisar_Hub": 0.80, "Sonipat_Hub": 0.81, "Panchkula_Hub": 0.85, "Ambala_Hub": 0.82,
    "Yamunanagar_Hub": 0.80, "Bhatinda_Hub": 0.79, "Hoshiarpur_Hub": 0.78, "Moga_Hub": 0.77,
    "Pathankot_Hub": 0.79, "Batala_Hub": 0.76, "Kapurthala_Hub": 0.77, "Haldwani_Hub": 0.78,
    "Haridwar_Hub": 0.81, "Roorkee_Hub": 0.80, "Rishikesh_Hub": 0.78, "Mathura_Hub": 0.79,
    "Firozabad_Hub": 0.77, "Jhansi_Hub": 0.79, "Muzaffarnagar_Hub": 0.78, "Shahjahanpur_Hub": 0.76,
    "Etawah_Hub": 0.75, "Rampur_Hub": 0.76, "Orai_Hub": 0.74, "Bahraich_Hub": 0.73,
    "Unnao_Hub": 0.77, "Jaunpur_Hub": 0.75, "Sitapur_Hub": 0.74, "Faizabad_Hub": 0.76,
    "Banda_Hub": 0.73, "Lakhimpur_Hub": 0.72, "Hapur_Hub": 0.78, "Mirzapur_Hub": 0.75,
    "Bulandshahr_Hub": 0.77, "Sambhal_Hub": 0.74, "Amroha_Hub": 0.75, "Hardoi_Hub": 0.73,
    "Fatehpur_Hub": 0.74, "RaeBareli_Hub": 0.75, "Orai_Hub": 0.73, "Mainpuri_Hub": 0.72,
    "Gonda_Hub": 0.71, "Basti_Hub": 0.72, "Azamgarh_Hub": 0.73, "Deoria_Hub": 0.72,
    "Mau_Hub": 0.73, "Ghazipur_Hub": 0.72, "Ballia_Hub": 0.71, "Sikar_Hub": 0.78,
    "Pali_Hub": 0.77, "SriGanganagar_Hub": 0.78, "Bharatpur_Hub": 0.79, "Barmer_Hub": 0.74,
    "Jodhpur_Hub": 0.82, "Kota_Hub": 0.81, "Tonk_Hub": 0.75, "Kishangarh_Hub": 0.77,
   
    # West India
    "Surat_Hub": 0.87, "Vadodara_Hub": 0.86, "Rajkot_Hub": 0.84, "Bhavnagar_Hub": 0.82,
    "Jamnagar_Hub": 0.81, "Gandhinagar_Hub": 0.85, "Junagadh_Hub": 0.79, "Anand_Hub": 0.81,
    "Navsari_Hub": 0.80, "Morbi_Hub": 0.81, "Nadiad_Hub": 0.79, "Bharuch_Hub": 0.80,
    "Porbandar_Hub": 0.78, "Vapi_Hub": 0.83, "Bhuj_Hub": 0.77, "Gandhidham_Hub": 0.80,
    "Godhra_Hub": 0.76, "Palanpur_Hub": 0.77, "Valsad_Hub": 0.79, "Patan_Hub": 0.76,
    "Nagpur_Hub": 0.86, "Nashik_Hub": 0.85, "Aurangabad_Hub": 0.83, "Solapur_Hub": 0.81,
    "Amravati_Hub": 0.80, "Nanded_Hub": 0.79, "Kolhapur_Hub": 0.82, "Akola_Hub": 0.78,
    "Jalgaon_Hub": 0.80, "Latur_Hub": 0.78, "Dhule_Hub": 0.79, "Ahmednagar_Hub": 0.80,
    "Chandrapur_Hub": 0.77, "Parbhani_Hub": 0.76, "Jalna_Hub": 0.77, "Bhusawal_Hub": 0.78,
    "NaviMumbai_Hub": 0.89, "Thane_Hub": 0.88, "Kalyan_Hub": 0.85, "Vasai_Hub": 0.84,
    "Panvel_Hub": 0.83, "Bhiwandi_Hub": 0.86, "MiraBhayandar_Hub": 0.85, "Ulhasnagar_Hub": 0.82,
    "Satara_Hub": 0.79, "Sangli_Hub": 0.80, "Malegaon_Hub": 0.76, "Gondia_Hub": 0.75,
    "Yavatmal_Hub": 0.74, "Osmanabad_Hub": 0.73, "Nandurbar_Hub": 0.72, "Wardha_Hub": 0.75,
    "Beed_Hub": 0.73, "Bhandara_Hub": 0.74, "Washim_Hub": 0.72, "Hingoli_Hub": 0.71,
    "Goa_Hub": 0.84, "Panaji_Hub": 0.82, "Margao_Hub": 0.81, "Vasco_Hub": 0.80,
   
    # Central India
    "Indore_Hub": 0.87, "Bhopal_Hub": 0.85, "Jabalpur_Hub": 0.82, "Gwalior_Hub": 0.81,
    "Ujjain_Hub": 0.80, "Sagar_Hub": 0.78, "Dewas_Hub": 0.79, "Satna_Hub": 0.77,
    "Ratlam_Hub": 0.78, "Rewa_Hub": 0.76, "Murwara_Hub": 0.75, "Singrauli_Hub": 0.74,
    "Burhanpur_Hub": 0.76, "Khandwa_Hub": 0.77, "Bhind_Hub": 0.75, "Chhindwara_Hub": 0.76,
    "Guna_Hub": 0.74, "Shivpuri_Hub": 0.75, "Vidisha_Hub": 0.74, "Chhatarpur_Hub": 0.73,
    "Damoh_Hub": 0.74, "Mandsaur_Hub": 0.75, "Khargone_Hub": 0.74, "Neemuch_Hub": 0.73,
    "Pithampur_Hub": 0.81, "Hoshangabad_Hub": 0.75, "Itarsi_Hub": 0.76, "Sehore_Hub": 0.74,
    "Raipur_Hub": 0.83, "Bhilai_Hub": 0.82, "Bilaspur_Hub": 0.80, "Korba_Hub": 0.78,
    "Durg_Hub": 0.81, "Rajnandgaon_Hub": 0.79, "Raigarh_Hub": 0.77, "Jagdalpur_Hub": 0.74,
    "Ambikapur_Hub": 0.73, "Dhamtari_Hub": 0.72, "Mahasamund_Hub": 0.71, "Kanker_Hub": 0.70,

    # East & North East India
    "Patna_Hub": 0.81, "Gaya_Hub": 0.78, "Bhagalpur_Hub": 0.77, "Muzaffarpur_Hub": 0.78,
    "Purnia_Hub": 0.75, "Darbhanga_Hub": 0.76, "BiharSharif_Hub": 0.75, "Arrah_Hub": 0.74,
    "Begusarai_Hub": 0.75, "Katihar_Hub": 0.74, "Munger_Hub": 0.73, "Chapra_Hub": 0.74,
    "Danapur_Hub": 0.76, "Saharsa_Hub": 0.72, "Hajipur_Hub": 0.75, "Sasaram_Hub": 0.73,
    "Dehri_Hub": 0.72, "Siwan_Hub": 0.73, "Motihari_Hub": 0.72, "Nawada_Hub": 0.71,
    "Buxar_Hub": 0.72, "Kishanganj_Hub": 0.71, "Jamalpur_Hub": 0.73, "Jehanabad_Hub": 0.71,
    "Ranchi_Hub": 0.82, "Jamshedpur_Hub": 0.83, "Dhanbad_Hub": 0.80, "Bokaro_Hub": 0.79,
    "Deoghar_Hub": 0.76, "Phusro_Hub": 0.74, "Hazaribagh_Hub": 0.75, "Giridih_Hub": 0.73,
    "Ramgarh_Hub": 0.74, "Medininagar_Hub": 0.72, "Chirkunda_Hub": 0.71, "Dumka_Hub": 0.70,
    "Bhubaneswar_Hub": 0.84, "Cuttack_Hub": 0.82, "Rourkela_Hub": 0.81, "Brahmapur_Hub": 0.79,
    "Sambalpur_Hub": 0.78, "Puri_Hub": 0.77, "Balasore_Hub": 0.78, "Bhadrak_Hub": 0.76,
    "Baripada_Hub": 0.75, "Jharsuguda_Hub": 0.77, "Bargarh_Hub": 0.74, "Rayagada_Hub": 0.72,
    "Asansol_Hub": 0.81, "Siliguri_Hub": 0.82, "Durgapur_Hub": 0.80, "Bardhaman_Hub": 0.79,
    "Malda_Hub": 0.77, "Baharampur_Hub": 0.76, "Habra_Hub": 0.75, "Kharagpur_Hub": 0.78,
    "Shantipur_Hub": 0.74, "Dankuni_Hub": 0.79, "Haldia_Hub": 0.78, "Jalpaiguri_Hub": 0.75,
    "Kalyani_Hub": 0.77, "Darjeeling_Hub": 0.73, "CoochBehar_Hub": 0.74, "Purulia_Hub": 0.72,
    "Guwahati_Hub": 0.82, "Silchar_Hub": 0.76, "Dibrugarh_Hub": 0.75, "Jorhat_Hub": 0.74,
    "Nagaon_Hub": 0.73, "Tinsukia_Hub": 0.74, "Tezpur_Hub": 0.72, "Shillong_Hub": 0.75,
    "Agartala_Hub": 0.76, "Aizawl_Hub": 0.74, "Imphal_Hub": 0.73, "Kohima_Hub": 0.71,
    "Dimapur_Hub": 0.74, "Itanagar_Hub": 0.70, "Gangtok_Hub": 0.72,

    # South India
    "Coimbatore_Hub": 0.88, "Madurai_Hub": 0.86, "Tiruchirappalli_Hub": 0.85, "Salem_Hub": 0.84,
    "Tirunelveli_Hub": 0.83, "Tiruppur_Hub": 0.85, "Vellore_Hub": 0.82, "Erode_Hub": 0.83,
    "Thoothukudi_Hub": 0.81, "Dindigul_Hub": 0.80, "Thanjavur_Hub": 0.79, "Ranipet_Hub": 0.80,
    "Sivakasi_Hub": 0.78, "Karur_Hub": 0.79, "Ooty_Hub": 0.75, "Hosur_Hub": 0.84,
    "Nagercoil_Hub": 0.80, "Kanchipuram_Hub": 0.81, "Kumbakonam_Hub": 0.78, "Rajapalayam_Hub": 0.77,
    "Puducherry_Hub": 0.83, "Mysore_Hub": 0.86, "Hubli_Hub": 0.84, "Mangalore_Hub": 0.85,
    "Belgaum_Hub": 0.82, "Davanagere_Hub": 0.81, "Bellary_Hub": 0.80, "Bijapur_Hub": 0.78,
    "Shimoga_Hub": 0.79, "Tumkur_Hub": 0.81, "Raichur_Hub": 0.77, "Bidar_Hub": 0.76,
    "Hospet_Hub": 0.78, "Gadag_Hub": 0.77, "Hassan_Hub": 0.79, "Udupi_Hub": 0.81,
    "Kochi_Hub": 0.87, "Thiruvananthapuram_Hub": 0.86, "Kozhikode_Hub": 0.85, "Thrissur_Hub": 0.84,
    "Kollam_Hub": 0.82, "Alappuzha_Hub": 0.81, "Palakkad_Hub": 0.80, "Kottayam_Hub": 0.81,
    "Malappuram_Hub": 0.79, "Kannur_Hub": 0.80, "Pathanamthitta_Hub": 0.77, "Idukki_Hub": 0.74,
    "Visakhapatnam_Hub": 0.87, "Vijayawada_Hub": 0.86, "Guntur_Hub": 0.84, "Nellore_Hub": 0.83,
    "Kurnool_Hub": 0.81, "Rajahmundry_Hub": 0.82, "Kadapa_Hub": 0.79, "Kakinada_Hub": 0.81,
    "Tirupati_Hub": 0.83, "Anantapur_Hub": 0.79, "Vizianagaram_Hub": 0.80, "Eluru_Hub": 0.79,
    "Ongole_Hub": 0.78, "Nandyal_Hub": 0.77, "Machilipatnam_Hub": 0.78, "Adoni_Hub": 0.76,
    "Tenali_Hub": 0.77, "Proddatur_Hub": 0.76, "Chittoor_Hub": 0.78, "Hindupur_Hub": 0.75,
    "Warangal_Hub": 0.83, "Nizamabad_Hub": 0.81, "Karimnagar_Hub": 0.80, "Ramagundam_Hub": 0.78,
    "Khammam_Hub": 0.79, "Mahbubnagar_Hub": 0.77, "Nalgonda_Hub": 0.76, "Adilabad_Hub": 0.75,
    "Suryapet_Hub": 0.76, "Miryalaguda_Hub": 0.75, "Jagtial_Hub": 0.74, "Mancherial_Hub": 0.74
}

COURIERS = ["Courier_A", "Courier_B", "Courier_C", "Courier_D", "Courier_E"]
PAYMENT_MODES = ["COD", "Prepaid"]

AREA_MANAGERS = ["Rahul Sharma", "Amit Kumar", "Pooja Singh", "Karthik N", "Neha Gupta", "Vikram Rathore", "Priyanka Desai", "Arun Varghese", "Sneha Patil", "Imran Khan"]
REGIONAL_MANAGERS = ["Rajesh Khanna", "Meera Reddy", "Sanjay Kapoor", "Anil Joshi", "Kavita Menon", "Tariq Ahmed"]
GENERAL_MANAGERS = ["Ashok Singhania", "Sunita Rao", "Pramod Mahajan", "Ravi Pillai", "Gautam Bose"]

CITIES = [hub.replace("_Hub", "") for hub in HUB_BASE_PERFORMANCE.keys()]

# ===============================
# PERMANENT MANAGER MAPPING
# ===============================
HUB_MANAGERS_MAP = {}
sorted_hubs = sorted(list(HUB_BASE_PERFORMANCE.keys()))

for i, hub_name in enumerate(sorted_hubs):
    HUB_MANAGERS_MAP[hub_name] = {
        "AM": AREA_MANAGERS[i % len(AREA_MANAGERS)],
        "RM": REGIONAL_MANAGERS[i % len(REGIONAL_MANAGERS)],
        "GM": GENERAL_MANAGERS[i % len(GENERAL_MANAGERS)]
    }

# ===============================
# DYNAMIC VOLUME ENGINE
# ===============================

def dynamic_daily_volume(run_date):
    base_volume = np.random.randint(50000, 80001)
    if run_date.month in [10, 11, 12]:
        base_volume += np.random.randint(5000, 15000)
    if run_date.weekday() >= 5:
        base_volume -= np.random.randint(3000, 8000)
    return max(50000, min(base_volume, 80000))

def monthly_trend_factor(date):
    if date.month in [10, 11, 12]:
        return -0.03
    elif date.month in [6, 7]:
        return 0.01
    return 0

def performance_drift(date):
    start_of_year = datetime(date.year, 1, 1)
    days_passed = (date - start_of_year).days
    return days_passed * 0.00005

# ===============================
# DATA GENERATOR
# ===============================

def generate_daily_data(run_date):
    weekend_flag = run_date.weekday() >= 5
    volume = dynamic_daily_volume(run_date)

    print(f"  -> Generating {volume} rows for {run_date.date()}...")

    data = []
    hub_keys_list = list(HUB_BASE_PERFORMANCE.keys())

    for i in range(volume):
        order_id = f"{run_date.strftime('%Y%m%d')}_{i}"
        hub = random.choice(hub_keys_list)
        city = random.choice(CITIES)
        courier = random.choice(COURIERS)
        payment = random.choice(PAYMENT_MODES)
       
        am_name = HUB_MANAGERS_MAP[hub]["AM"]
        rm_name = HUB_MANAGERS_MAP[hub]["RM"]
        gm_name = HUB_MANAGERS_MAP[hub]["GM"]

        base_perf = HUB_BASE_PERFORMANCE[hub]
        trend_adj = monthly_trend_factor(run_date)
        drift_adj = performance_drift(run_date)
        weekend_adj = -0.02 if weekend_flag else 0

        final_perf = base_perf + trend_adj + drift_adj + weekend_adj
        final_perf += np.random.normal(0, 0.01)
        final_perf = max(min(final_perf, 0.98), 0.70)

        sla_breach = np.random.rand() > final_perf
        rto_prob = 0.18 if payment == "COD" else 0.05
        reverse_pickup = np.random.rand() < rto_prob
        escalation = sla_breach and np.random.rand() < 0.5

        if reverse_pickup:
            delivery_status = "RTO"
        elif sla_breach:
            delivery_status = "Delayed"
        else:
            delivery_status = "Delivered"

        order_value = round(np.random.uniform(300, 5000), 2)

        data.append([
            order_id, run_date.date(), hub, city, courier, payment, order_value,
            am_name, rm_name, gm_name, sla_breach, reverse_pickup, escalation, delivery_status
        ])

    columns = [
        "order_id", "order_date", "origin_hub", "destination_city",
        "courier_partner", "payment_mode", "order_value", "area_manager",
        "regional_manager", "general_manager", "sla_breach_flag",
        "reverse_pickup_flag", "escalation_flag", "delivery_status"
    ]

    return pd.DataFrame(data, columns=columns)

# ===============================
# DAILY SUMMARY ENGINE
# ===============================

def generate_daily_summary(df):
    df['order_date'] = pd.to_datetime(df['order_date'])
    df['Date'] = df['order_date'].dt.date
    df['Week'] = df['order_date'].dt.isocalendar().week
    df['Month'] = df['order_date'].dt.strftime('%b-%Y')

    df['is_forward'] = df['delivery_status'].isin(['Delivered', 'Delayed']).astype(int)
    df['is_reverse'] = (df['delivery_status'] == 'RTO').astype(int)
    df['is_delayed'] = (df['delivery_status'] == 'Delayed').astype(int)
    df['is_delivered'] = (df['delivery_status'] == 'Delivered').astype(int)
    df['is_rto'] = (df['delivery_status'] == 'RTO').astype(int)

    df['sla_breach_flag'] = df['sla_breach_flag'].astype(int)
    df['reverse_pickup_flag'] = df['reverse_pickup_flag'].astype(int)
    df['escalation_flag'] = df['escalation_flag'].astype(int)

    summary = df.groupby(
        ['Date', 'Week', 'Month', 'origin_hub', 'regional_manager', 'area_manager', 'general_manager']
    ).agg(
        Total_Forward_Count=('is_forward', 'sum'),
        Total_Reverse_Count=('is_reverse', 'sum'),
        SLA_Breach_Count=('sla_breach_flag', 'sum'),
        Reverse_Pickup_Count=('reverse_pickup_flag', 'sum'),
        Escalation_Count=('escalation_flag', 'sum'),
        Delayed_Count=('is_delayed', 'sum'),
        Delivered_Count=('is_delivered', 'sum'),
        RTO_Count=('is_rto', 'sum')
    ).reset_index()

    summary.rename(columns={
        'origin_hub': 'Hub_Name',
        'regional_manager': 'RM',
        'area_manager': 'AM',
        'general_manager': 'GM',
        'Total_Forward_Count': 'Total Forward count',
        'Total_Reverse_Count': 'Total reverse count',
        'SLA_Breach_Count': 'sla_breach_flag (Count)',
        'Reverse_Pickup_Count': 'reverse_pickup_flag (Count)',
        'Escalation_Count': 'escalation_flag (Count)',
        'Delayed_Count': 'Delayed (Count)',
        'Delivered_Count': 'Delivered (Count)',
        'RTO_Count': 'RTO (Count)'
    }, inplace=True)

    final_columns = [
        'Date', 'Week', 'Month', 'Hub_Name', 'RM', 'AM', 'GM',
        'Total Forward count', 'Total reverse count',
        'sla_breach_flag (Count)', 'reverse_pickup_flag (Count)',
        'escalation_flag (Count)', 'Delayed (Count)', 'Delivered (Count)', 'RTO (Count)'
    ]
   
    return summary[final_columns]

# ===============================
# COMPILED EXCEL EXPORT ENGINE
# ===============================

def export_compiled_excel():
    if not os.path.exists(COMPILED_SUMMARY_CSV):
        return
       
    print(f"\n--- Organizing compiled summary into Excel tabs ---")
    df = pd.read_csv(COMPILED_SUMMARY_CSV)
   
    with pd.ExcelWriter(COMPILED_SUMMARY_EXCEL, engine='openpyxl') as writer:
        for month_name, month_df in df.groupby('Month'):
            month_df.to_excel(writer, sheet_name=str(month_name), index=False)
           
    print(f"[*] Success! Compiled Excel file saved to: {COMPILED_SUMMARY_EXCEL}\n")

# ===============================
# GOOGLE SHEETS WEBHOOK ENGINE
# ===============================

def upload_to_google_sheets():
    if not os.path.exists(COMPILED_SUMMARY_CSV):
        print("No compiled summary found to upload.")
        return

    print("\n--- Uploading to Google Sheets ---")
    try:
        # Read the compiled CSV file as bytes
        with open(COMPILED_SUMMARY_CSV, 'rb') as f:
            csv_data = f.read()
           
        # Send it to the Google Sheet Webhook (verify=False bypasses corporate firewall SSL issues)
        response = requests.post(WEBHOOK_URL, data=csv_data, verify=False)
       
        if response.text == "Success":
            print("[*] Success! Dashboard data is instantly live on Google Sheets.\n")
        else:
            print(f"[!] Upload failed. Google responded with: {response.text}")
           
    except Exception as e:
        print(f"[!] Error uploading to Google Sheets: {e}")

# ===============================
# HISTORICAL BACKFILL EXECUTION
# ===============================

def run_auto():
    # Clean up old corrupted data if the flag is set to True
    if RESET_OLD_DATA:
        print("--- CLEANING UP OLD DATA ---")
        files_to_delete = [OUTPUT_FILE, COMPILED_SUMMARY_CSV, COMPILED_SUMMARY_EXCEL]
       
        files_to_delete.extend(glob.glob(os.path.join(BASE_DIR, "autometrik_summary_*.csv")))
        files_to_delete.extend(glob.glob(os.path.join(BASE_DIR, "autometrik_daily_summary*.csv")))
       
        for f in files_to_delete:
            if os.path.exists(f):
                try:
                    os.remove(f)
                    print(f"Deleted: {os.path.basename(f)}")
                except PermissionError:
                    print(f"\nERROR: Please close '{os.path.basename(f)}' in Excel before running the script!")
                    return
        print("Cleanup complete. Starting completely fresh!\n")

    start_date = datetime.strptime(START_DATE, "%Y-%m-%d")
    start_date = start_date.replace(hour=0, minute=0, second=0, microsecond=0)
   
    today = datetime.today()
    end_date = today - timedelta(days=1)
    end_date = end_date.replace(hour=0, minute=0, second=0, microsecond=0)

    existing_dates = []
    if os.path.exists(OUTPUT_FILE):
        existing = pd.read_csv(OUTPUT_FILE, usecols=["order_date"])
        existing_dates = pd.to_datetime(existing["order_date"]).dt.date.unique()

    current_date = start_date
    print(f"--- Running Data Generator from {start_date.date()} to {end_date.date()} ---")

    while current_date <= end_date:
        if current_date.date() in existing_dates:
            print(f"[*] Skipping {current_date.date()}: Data already exists.")
        else:
            print(f"[*] Processing {current_date.date()}...")
           
            df = generate_daily_data(current_date)
           
            if os.path.exists(OUTPUT_FILE):
                df.to_csv(OUTPUT_FILE, mode='a', header=False, index=False)
            else:
                df.to_csv(OUTPUT_FILE, index=False)
           
            summary_df = generate_daily_summary(df)
           
            if os.path.exists(COMPILED_SUMMARY_CSV):
                summary_df.to_csv(COMPILED_SUMMARY_CSV, mode='a', header=False, index=False)
            else:
                summary_df.to_csv(COMPILED_SUMMARY_CSV, index=False)
               
            print(f"  -> Successfully appended data for {current_date.date()}\n")
           
        current_date += timedelta(days=1)
       
    print("--- Execution Complete! ---")
   
    # Run Exporters
    export_compiled_excel()
    upload_to_google_sheets()

# ===============================
# RUN SCRIPT
# ===============================

if __name__ == "__main__":
    run_auto()