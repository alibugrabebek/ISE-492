import os
import sys
import shutil
import subprocess
import pandas as pd
import numpy as np

# ============================================================
# 0. GUROBI LICENSE SETUP - GOOGLE COLAB UYUMLU
# ============================================================

UPLOAD_GUROBI_LICENSE = True

try:
    from google.colab import files
    IN_COLAB = True
except Exception:
    IN_COLAB = False

if IN_COLAB and UPLOAD_GUROBI_LICENSE:
    print("Lütfen Gurobi lisans dosyanızı (gurobi.lic) yükleyin...")
    uploaded_license = files.upload()

    license_file = list(uploaded_license.keys())[0]
    print("Lisans dosyası yüklendi:", license_file)

    license_path = "/root/gurobi.lic"
    shutil.copy(license_file, license_path)

    os.environ["GRB_LICENSE_FILE"] = license_path

    print("GRB_LICENSE_FILE =", os.environ["GRB_LICENSE_FILE"])
    print("Lisans dosyası gerçekten var mı?", os.path.exists(license_path))

# ============================================================
# 0.1 GUROBIPY KURULUMU
# ============================================================

try:
    import gurobipy as gp
    from gurobipy import GRB
except ImportError:
    print("Gurobipy kuruluyor...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "gurobipy"])
    import gurobipy as gp
    from gurobipy import GRB

# ============================================================
# 0.2 OPENPYXL KURULUMU
# ============================================================

try:
    import openpyxl
except ImportError:
    print("openpyxl kuruluyor...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl

# ============================================================
# 0.3 GUROBI LICENSE KONTROLÜ
# ============================================================

print("\nGurobi version:", gp.gurobi.version())

print("\nGurobi lisansı kontrol ediliyor...")
env = gp.Env(empty=True)
env.start()

print("Gurobi environment başarıyla başladı.")

test_model = gp.Model("license_test", env=env)
test_x = test_model.addVar(lb=0, name="test_x")
test_model.setObjective(test_x, GRB.MAXIMIZE)
test_model.addConstr(test_x <= 1)
test_model.optimize()

print("\nLisans test modeli tamamlandı.")
print("Şimdi ana model kuruluyor...\n")

# ============================================================
# 1. PARAMETRE EXCEL DOSYASINI YÜKLEME
# ============================================================

if IN_COLAB:
    print("Lütfen parametre Excel dosyanızı yükleyin...")
    uploaded_data = files.upload()
    file_path = list(uploaded_data.keys())[0]
    print("Parametre dosyası yüklendi:", file_path)
else:
    file_path = "envdata-1.xlsx"

# ============================================================
# 2. EXCEL'DEN VERİLERİ OKUMA
# ============================================================

print("\n1. Aşama: Veriler Excel'den okunuyor...")

def read_sheet_clean(file_path, sheet_name, max_blank_rows=200):
    wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
    ws = wb[sheet_name]

    rows = []
    blank_count = 0

    for row in ws.iter_rows(values_only=True):
        if row is None or all(cell is None for cell in row):
            blank_count += 1
            if blank_count >= max_blank_rows:
                break
            continue

        blank_count = 0
        rows.append(list(row))

    wb.close()

    if len(rows) == 0:
        return pd.DataFrame()

    header = rows[0]
    data = rows[1:]

    df = pd.DataFrame(data, columns=header)
    df = df.dropna(how="all")
    df = df.dropna(axis=1, how="all")

    return df

required_sheets = [
    "safety_stock",
    "demand",
    "initial stock",
    "price",
    "holdingcost",
    "ordercost",
    "suppliers and products",
    "store cap",
    "warehouse cap",
    "arrivals"
]

wb_check = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
available_sheets = wb_check.sheetnames
wb_check.close()

missing_sheets = [s for s in required_sheets if s not in available_sheets]

if missing_sheets:
    raise ValueError(f"Eksik sheet var: {missing_sheets}")

df_ss = read_sheet_clean(file_path, "safety_stock")
df_demand = read_sheet_clean(file_path, "demand")
df_initial = read_sheet_clean(file_path, "initial stock")
df_price = read_sheet_clean(file_path, "price")
df_holding = read_sheet_clean(file_path, "holdingcost")
df_order_cost = read_sheet_clean(file_path, "ordercost")
df_supplier_match = read_sheet_clean(file_path, "suppliers and products")
df_cap_store = read_sheet_clean(file_path, "store cap")
df_cap_warehouse = read_sheet_clean(file_path, "warehouse cap")
df_arrivals = read_sheet_clean(file_path, "arrivals")

print("Excel okuma tamamlandı.")

# ============================================================
# 3. TEMİZLEME FONKSİYONLARI
# ============================================================

DEPOT_ID = 1

def clean_stock_code(x):
    if pd.isna(x):
        return x

    if isinstance(x, float) and x.is_integer():
        return str(int(x))

    if isinstance(x, int):
        return str(x)

    return str(x).strip()

def clean_location(x):
    if pd.isna(x):
        return x

    s = str(x).strip()

    s_upper = (
        s.upper()
        .replace("_", " ")
        .replace("İ", "I")
        .replace("İ", "I")
        .replace("Ğ", "G")
        .replace("Ü", "U")
        .replace("Ş", "S")
        .replace("Ö", "O")
        .replace("Ç", "C")
    )

    if "SOLMAZ" in s_upper or "DEPO" in s_upper:
        return DEPOT_ID

    return s

def clean_supplier(x):
    if pd.isna(x):
        return x
    return str(x).strip()

def to_numeric_safe(series):
    return pd.to_numeric(series, errors="coerce").fillna(0)

def normalize_store_name(x):
    s = str(x).strip().upper()

    s = (
        s.replace("İ", "I")
         .replace("İ", "I")
         .replace("Ğ", "G")
         .replace("Ü", "U")
         .replace("Ş", "S")
         .replace("Ö", "O")
         .replace("Ç", "C")
    )

    s = s.replace(" ", "_")

    store_name_map = {
        "AKASYA_YENI_MAGAZA": "akasya",
        "AKASYA": "akasya",
        "AKMERKEZ": "akmerkez",
        "AKBATI": "akbatı",
        "ZORLU": "zorlu",
        "PALLADIUM": "palladium",
        "TEMA_WORLD": "tema_world",
        "MALL_OF_ISTANBUL": "mall_of_istanbul",
        "FORUM_ISTANBUL": "forum_istanbul",
        "VADI_ISTANBUL": "vadi_istanbul",
        "ISTANBUL_HILLTOWN": "hilltown",
        "HILLTOWN": "hilltown",
        "ISTANBUL_ISTINYEPARK": "istinyepark",
        "ISTINYEPARK": "istinyepark",
        "CITY'S_ISTANBUL": "city_s",
        "CITYS_ISTANBUL": "city_s",
        "BAGDAT_CADDESI": "bagdat_caddesi",
    }

    return store_name_map.get(s, s.lower())

# ============================================================
# 4. KOLON İSİMLERİNİ MODEL NOTASYONUNA GÖRE DÜZENLEME
# ============================================================

df_demand = df_demand.rename(columns={
    "Sales Location": "location",
    "Stok Kodu": "product",
    "week_start": "week_start",
    "Demand_ijw": "demand"
})

df_initial = df_initial.rename(columns={
    "Sales Location": "location",
    "Stok Kodu": "product",
    "Inv_ij0": "initial_stock"
})

df_ss = df_ss.rename(columns={
    "Sales Location": "location",
    "Stok Kodu": "product",
    "ss_ij": "safety_stock"
})

df_cap_store = df_cap_store.rename(columns={
    "Sales Location": "location",
    "Stok Kodu": "product",
    "cap_ij": "capacity"
})

df_cap_warehouse = df_cap_warehouse.rename(columns={
    "Sales Location": "location",
    "Stok Kodu": "product",
    "cap_ij": "capacity"
})

df_price = df_price.rename(columns={
    "Stok Kodu": "product",
    "p_j": "price"
})

df_holding = df_holding.rename(columns={
    "Stok Kodu": "product",
    "h_j": "holding_cost"
})

df_order_cost = df_order_cost.rename(columns={
    "Supplier": "supplier",
    "domestic / international ": "supplier_type",
    "domestic / international": "supplier_type",
    "o_s": "order_cost",
    "leadtime(weeks)": "lead_time"
})

df_supplier_match = df_supplier_match.rename(columns={
    "Supplier": "supplier",
    "Stok Kodu": "product"
})

df_arrivals = df_arrivals.rename(columns={
    "Stok Kodu": "product",
    "Arrival week": "week",
    "Arrival_jw ": "arrival",
    "Arrival_jw": "arrival"
})

# ============================================================
# 5. ZORUNLU KOLON KONTROLÜ
# ============================================================

required_columns = {
    "demand": (df_demand, ["location", "product", "week_start", "demand"]),
    "initial stock": (df_initial, ["location", "product", "initial_stock"]),
    "safety_stock": (df_ss, ["location", "product", "safety_stock"]),
    "store cap": (df_cap_store, ["location", "product", "capacity"]),
    "warehouse cap": (df_cap_warehouse, ["location", "product", "capacity"]),
    "price": (df_price, ["product", "price"]),
    "holdingcost": (df_holding, ["product", "holding_cost"]),
    "ordercost": (df_order_cost, ["supplier", "supplier_type", "order_cost", "lead_time"]),
    "suppliers and products": (df_supplier_match, ["supplier", "product"]),
    "arrivals": (df_arrivals, ["product", "week", "arrival"])
}

for sheet_name, (df, cols) in required_columns.items():
    missing_cols = [c for c in cols if c not in df.columns]
    if missing_cols:
        raise ValueError(f"{sheet_name} sheet içinde eksik kolon var: {missing_cols}")

# ============================================================
# 6. TEMİZLEME UYGULA
# ============================================================

for df in [df_demand, df_initial, df_ss, df_cap_store, df_cap_warehouse]:
    df["location"] = df["location"].apply(clean_location)
    df["product"] = df["product"].apply(clean_stock_code)

for df in [df_price, df_holding, df_supplier_match, df_arrivals]:
    df["product"] = df["product"].apply(clean_stock_code)

df_order_cost["supplier"] = df_order_cost["supplier"].apply(clean_supplier)
df_supplier_match["supplier"] = df_supplier_match["supplier"].apply(clean_supplier)

df_demand["demand"] = to_numeric_safe(df_demand["demand"])
df_initial["initial_stock"] = to_numeric_safe(df_initial["initial_stock"])
df_ss["safety_stock"] = to_numeric_safe(df_ss["safety_stock"])
df_cap_store["capacity"] = to_numeric_safe(df_cap_store["capacity"])
df_cap_warehouse["capacity"] = to_numeric_safe(df_cap_warehouse["capacity"])
df_price["price"] = to_numeric_safe(df_price["price"])
df_holding["holding_cost"] = to_numeric_safe(df_holding["holding_cost"])
df_order_cost["order_cost"] = to_numeric_safe(df_order_cost["order_cost"])
df_order_cost["lead_time"] = to_numeric_safe(df_order_cost["lead_time"])
df_arrivals["week"] = to_numeric_safe(df_arrivals["week"]).astype(int)
df_arrivals["arrival"] = to_numeric_safe(df_arrivals["arrival"])

df_demand = df_demand.dropna(subset=["location", "product", "week_start"])
df_initial = df_initial.dropna(subset=["location", "product"])
df_ss = df_ss.dropna(subset=["location", "product"])
df_cap_store = df_cap_store.dropna(subset=["location", "product"])
df_cap_warehouse = df_cap_warehouse.dropna(subset=["location", "product"])
df_price = df_price.dropna(subset=["product"])
df_holding = df_holding.dropna(subset=["product"])
df_order_cost = df_order_cost.dropna(subset=["supplier"])
df_supplier_match = df_supplier_match.dropna(subset=["supplier", "product"])
df_arrivals = df_arrivals.dropna(subset=["product", "week"])

# ============================================================
# 7. WEEK_START'I 1, 2, 3, 4, 5 ŞEKLİNE ÇEVİR
# ============================================================

unique_dates = sorted(list(df_demand["week_start"].dropna().unique()))
date_to_week_map = {date: idx + 1 for idx, date in enumerate(unique_dates)}
week_to_date_map = {idx + 1: date for idx, date in enumerate(unique_dates)}

df_demand["week"] = df_demand["week_start"].map(date_to_week_map).astype(int)

print("\nHafta eşleştirmesi:")
for original_date, week_no in date_to_week_map.items():
    print(original_date, "-> Week", week_no)

# ============================================================
# 8. PARAMETRE SÖZLÜKLERİ
# ============================================================

Demand = df_demand.set_index(
    ["location", "product", "week"]
)["demand"].to_dict()

Inv_0 = df_initial.set_index(
    ["location", "product"]
)["initial_stock"].to_dict()

ss = df_ss.set_index(
    ["location", "product"]
)["safety_stock"].to_dict()

cap_store = df_cap_store.set_index(
    ["location", "product"]
)["capacity"].to_dict()

cap_warehouse = df_cap_warehouse.set_index(
    ["location", "product"]
)["capacity"].to_dict()

cap = {}
cap.update(cap_store)
cap.update(cap_warehouse)

p = df_price.set_index("product")["price"].to_dict()
h = df_holding.set_index("product")["holding_cost"].to_dict()

Pen = {j: 2 * h[j] for j in h.keys()}

o = df_order_cost.set_index("supplier")["order_cost"].to_dict()

Arrival = df_arrivals.set_index(
    ["product", "week"]
)["arrival"].to_dict()

# ============================================================
# 9. SETLERİN OLUŞTURULMASI
# ============================================================

W = sorted(list(set(df_demand["week"].unique())))

I = sorted(list(set([key[0] for key in Demand.keys()])), key=lambda x: str(x))

if DEPOT_ID not in I:
    I.append(DEPOT_ID)

S = sorted(list(set(df_order_cost["supplier"].dropna().unique())), key=lambda x: str(x))

J_s_raw = df_supplier_match.groupby("supplier")["product"].apply(list).to_dict()

df_supplier_full = pd.merge(
    df_supplier_match,
    df_order_cost[["supplier", "supplier_type", "lead_time"]],
    on="supplier",
    how="left"
)

df_supplier_full["supplier_type_clean"] = (
    df_supplier_full["supplier_type"]
    .astype(str)
    .str.lower()
    .str.strip()
)

products_from_demand = set(df_demand["product"].unique())
products_from_holding = set(df_holding["product"].unique())
products_from_price = set(df_price["product"].unique())
products_from_supplier = set(df_supplier_match["product"].unique())

products_classified = set(
    df_supplier_full[
        df_supplier_full["supplier_type_clean"].str.contains(
            "domestic|yerli|international|ithal|i̇thal",
            na=False
        )
    ]["product"]
)

J = sorted(list(
    products_from_demand
    & products_from_holding
    & products_from_price
    & products_from_supplier
    & products_classified
), key=lambda x: str(x))

J_s = {
    s: [j for j in J_s_raw.get(s, []) if j in J]
    for s in S
}

T_domestic = sorted(list(set(
    df_supplier_full[
        df_supplier_full["supplier_type_clean"].str.contains("domestic|yerli", na=False)
    ]["product"]
) & set(J)), key=lambda x: str(x))

T_international = sorted(list(set(
    df_supplier_full[
        df_supplier_full["supplier_type_clean"].str.contains("international|ithal|i̇thal", na=False)
    ]["product"]
) & set(J)), key=lambda x: str(x))

unclassified_products = sorted(list(
    (products_from_demand & products_from_supplier)
    - (set(T_domestic) | set(T_international))
), key=lambda x: str(x))

print("\n=== SET ÖZETİ ===")
print(f"Hafta sayısı: {len(W)} -> {W}")
print(f"Lokasyon sayısı: {len(I)}")
print(f"Ürün sayısı: {len(J)}")
print(f"Tedarikçi sayısı: {len(S)}")
print(f"Yerli ürün sayısı: {len(T_domestic)}")
print(f"İthal ürün sayısı: {len(T_international)}")
print(f"Sınıflandırılmamış ürün sayısı: {len(unclassified_products)}")

if len(J) == 0:
    raise ValueError("J seti boş oluştu. Demand, price, holdingcost ve supplier eşleşmelerini kontrol et.")

# ============================================================
# 10. PARAMETRE KONTROL RAPORU
# ============================================================

print("\n=== PARAMETRE KONTROL ===")

missing_price = sorted(list((products_from_demand & products_from_supplier) - products_from_price), key=lambda x: str(x))
missing_holding = sorted(list((products_from_demand & products_from_supplier) - products_from_holding), key=lambda x: str(x))

print("Price eksik ürün sayısı:", len(missing_price))
print("Holding cost eksik ürün sayısı:", len(missing_holding))

print("Demand içinde depo var mı?", DEPOT_ID in df_demand["location"].unique())
print("Initial stock içinde depo var mı?", DEPOT_ID in df_initial["location"].unique())
print("Safety stock içinde depo var mı?", DEPOT_ID in df_ss["location"].unique())
print("Warehouse cap içinde depo var mı?", DEPOT_ID in df_cap_warehouse["location"].unique())

df_parameter_check = pd.DataFrame([
    {"Check": "Number of weeks", "Value": len(W)},
    {"Check": "Number of locations including depot", "Value": len(I)},
    {"Check": "Number of products in model J", "Value": len(J)},
    {"Check": "Number of suppliers", "Value": len(S)},
    {"Check": "Domestic products", "Value": len(T_domestic)},
    {"Check": "International products", "Value": len(T_international)},
    {"Check": "Unclassified products", "Value": len(unclassified_products)},
    {"Check": "Missing price", "Value": len(missing_price)},
    {"Check": "Missing holding cost", "Value": len(missing_holding_cost)}])



