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
    file_path = "envdata1.xlsx"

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
        .replace("İ", "I")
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
         .replace("İ", "I")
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
# 7. WEEK_START'I 1, 2, 3, 4 ŞEKLİNE ÇEVİR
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
    {"Check": "Missing holding cost", "Value": len(missing_holding)},
])

# ============================================================
# 11. ANA MODELİN OLUŞTURULMASI
# ============================================================

print("\n2. Aşama: Matematiksel model kuruluyor...")

model = gp.Model("Minycenter_Inventory_Optimization_Weekly", env=env)

# ============================================================
# 12. DECISION VARIABLES
# ============================================================

x = model.addVars(I, J, W, vtype=GRB.INTEGER, lb=0, name="x")
q = model.addVars(I, J, W, vtype=GRB.INTEGER, lb=0, name="q")

u = model.addVars(S, W, vtype=GRB.BINARY, name="u")

z = model.addVars(J, W, vtype=GRB.INTEGER, lb=0, name="z")
v = model.addVars(J, W, vtype=GRB.INTEGER, lb=0, name="v")

model.update()

print("\nDeğişkenler oluşturuldu.")
print("Variable sayısı:", model.NumVars)

# ============================================================
# 13. OBJECTIVE FUNCTION
# ============================================================

obj = (
    gp.quicksum(
        o.get(s, 0) * u[s, w]
        for s in S
        for w in W
    )
    +
    gp.quicksum(
        p.get(j, 0) * v[j, w]
        for j in J
        for w in W
    )
    +
    gp.quicksum(
        h.get(j, 0) * x[i, j, w]
        for i in I
        for j in J
        for w in W
    )
    +
    gp.quicksum(
        Pen.get(j, 0) * x[i, j, w]
        for i in I
        if i != DEPOT_ID
        for j in J
        for w in W
    )
)

model.setObjective(obj, GRB.MINIMIZE)

# ============================================================
# 14. CONSTRAINTS
# ============================================================

print("\nKısıtlar ekleniyor...")

first_week = W[0]

# ------------------------------------------------------------
# C1: Store Inventory Balance
# x_ijw = x_ij(w-1) + q_ijw - Demand_ijw
# ∀ i>1, j, w>1
# ------------------------------------------------------------

model.addConstrs(
    (
        x[i, j, w] ==
        x[i, j, w - 1]
        + q[i, j, w]
        - Demand.get((i, j, w), 0)
        for i in I
        if i != DEPOT_ID
        for j in J
        for w in W
        if w > first_week
    ),
    name="C1_store_inventory_balance"
)

# ------------------------------------------------------------
# C2: Warehouse Inventory Balance
# x_1jw = x_1j(w-1) + z_jw - sum_i>1 q_ijw - Demand_1jw
# ∀ j, w>1
# ------------------------------------------------------------

model.addConstrs(
    (
        x[DEPOT_ID, j, w] ==
        x[DEPOT_ID, j, w - 1]
        + z[j, w]
        - gp.quicksum(q[i, j, w] for i in I if i != DEPOT_ID)
        - Demand.get((DEPOT_ID, j, w), 0)
        for j in J
        for w in W
        if w > first_week
    ),
    name="C2_warehouse_inventory_balance"
)

# ------------------------------------------------------------
# C3: Store Inventory Balance for Week 1
# x_ij1 = Inv_ij0 + q_ij1 - Demand_ij1
# ------------------------------------------------------------

model.addConstrs(
    (
        x[i, j, first_week] ==
        Inv_0.get((i, j), 0)
        + q[i, j, first_week]
        - Demand.get((i, j, first_week), 0)
        for i in I
        if i != DEPOT_ID
        for j in J
    ),
    name="C3_store_initial_inventory_balance"
)

# ------------------------------------------------------------
# C4: Warehouse Inventory Balance for Week 1
# x_1j1 = Inv_1j0 + z_j1 - sum_i>1 q_ij1 - Demand_1j1
# ------------------------------------------------------------

model.addConstrs(
    (
        x[DEPOT_ID, j, first_week] ==
        Inv_0.get((DEPOT_ID, j), 0)
        + z[j, first_week]
        - gp.quicksum(q[i, j, first_week] for i in I if i != DEPOT_ID)
        - Demand.get((DEPOT_ID, j, first_week), 0)
        for j in J
    ),
    name="C4_warehouse_initial_inventory_balance"
)

# ------------------------------------------------------------
# C5: Store Capacity Constraint for w>1
# x_ij(w-1) + q_ijw <= cap_ij
# ------------------------------------------------------------

model.addConstrs(
    (
        x[i, j, w - 1]
        + q[i, j, w]
        <= cap.get((i, j), 10**9)
        for i in I
        if i != DEPOT_ID
        for j in J
        for w in W
        if w > first_week
    ),
    name="C5_store_capacity"
)

# ------------------------------------------------------------
# C6: Store Capacity Constraint for Week 1
# Inv_ij0 + q_ij1 <= cap_ij
# ------------------------------------------------------------

model.addConstrs(
    (
        Inv_0.get((i, j), 0)
        + q[i, j, first_week]
        <= cap.get((i, j), 10**9)
        for i in I
        if i != DEPOT_ID
        for j in J
    ),
    name="C6_store_initial_capacity"
)

# ------------------------------------------------------------
# C7: Warehouse Inventory Capacity Constraint for w>1
# x_1j(w-1) + z_jw <= cap_1j
# ------------------------------------------------------------

model.addConstrs(
    (
        x[DEPOT_ID, j, w - 1]
        + z[j, w]
        <= cap.get((DEPOT_ID, j), 10**9)
        for j in J
        for w in W
        if w > first_week
    ),
    name="C7_warehouse_capacity"
)

# ------------------------------------------------------------
# C8: Warehouse Inventory Capacity Constraint for Week 1
# Inv_1j0 + z_j1 <= cap_1j
# ------------------------------------------------------------

model.addConstrs(
    (
        Inv_0.get((DEPOT_ID, j), 0)
        + z[j, first_week]
        <= cap.get((DEPOT_ID, j), 10**9)
        for j in J
    ),
    name="C8_warehouse_initial_capacity"
)

# ------------------------------------------------------------
# C9: Safety Stock Constraints
# x_ijw >= ss_ij
# ------------------------------------------------------------

model.addConstrs(
    (
        x[i, j, w] >= ss.get((i, j), 0)
        for i in I
        for j in J
        for w in W
    ),
    name="C9_safety_stock"
)

# ------------------------------------------------------------
# C10: Fixed Cost of Supplier
#
# Birinci kısıt: bir tedarikçiden o hafta herhangi bir miktar
# sipariş edilirse (v_jw > 0), o tedarikçinin ikili değişkeni
# u_sw aktive olmak zorundadır. M_j ürüne özgü büyük sayıdır.
#   v_jw <= M_j * u_sw            for s, j in Js, w
#
# İkinci kısıt (ters yön): u_sw ancak o tedarikçiye ait en az
# bir ürün o hafta sipariş edilmişse 1 olabilir.
#   sum_{j in Js} v_jw >= u_sw    for s, w
# ------------------------------------------------------------

# Big-M değerleri (ürüne özgü M_j)
M_order = {}
for j in J:
    total_demand_j = sum(
        Demand.get((i, j, w), 0)
        for i in I
        for w in W
    )

    total_ss_j = sum(
        ss.get((i, j), 0)
        for i in I
    )

    depot_cap_j = cap.get((DEPOT_ID, j), 0)

    M_order[j] = max(total_demand_j + total_ss_j + depot_cap_j, 1)

# C10a (üst): v_jw <= M_j * u_sw
model.addConstrs(
    (
        v[j, w] <= M_order[j] * u[s, w]
        for s in S
        for j in J_s.get(s, [])
        for w in W
    ),
    name="C10a_supplier_activation_upper"
)

# C10b (alt): sum_{j in Js} v_jw >= u_sw
model.addConstrs(
    (
        gp.quicksum(v[j, w] for j in J_s.get(s, [])) >= u[s, w]
        for s in S
        for w in W
        if len(J_s.get(s, [])) > 0
    ),
    name="C10b_supplier_activation_lower"
)

# ------------------------------------------------------------
# C11: No delivery for the warehouse
# q_1jw = 0
# ------------------------------------------------------------

model.addConstrs(
    (
        q[DEPOT_ID, j, w] == 0
        for j in J
        for w in W
    ),
    name="C11_no_delivery_for_warehouse"
)

# ------------------------------------------------------------
# C13: Past orders for products from domestic suppliers
# z_j1 = Arrival_j1
# ------------------------------------------------------------

model.addConstrs(
    (
        z[j, first_week] == Arrival.get((j, first_week), 0)
        for j in T_domestic
    ),
    name="C13_domestic_past_arrival_week1"
)

# ------------------------------------------------------------
# C14: Past orders for products from international suppliers
# z_j1 = Arrival_j1
# z_j2 = Arrival_j2
# ------------------------------------------------------------

model.addConstrs(
    (
        z[j, first_week] == Arrival.get((j, first_week), 0)
        for j in T_international
    ),
    name="C14a_international_past_arrival_week1"
)

if len(W) >= 2:
    second_week = W[1]

    model.addConstrs(
        (
            z[j, second_week] == Arrival.get((j, second_week), 0)
            for j in T_international
        ),
        name="C14b_international_past_arrival_week2"
    )

# ------------------------------------------------------------
# C15: Order arrivals for products from domestic suppliers
# z_jw = v_j(w-1), j in T_domestic, w>1
# ------------------------------------------------------------

model.addConstrs(
    (
        z[j, w] == v[j, w - 1]
        for j in T_domestic
        for w in W
        if w > first_week
    ),
    name="C15_domestic_order_arrival"
)

# ------------------------------------------------------------
# C16: Order arrivals for products from international suppliers
# z_jw = v_j(w-2), j in T_international, w>2
# ------------------------------------------------------------

if len(W) >= 3:
    model.addConstrs(
        (
            z[j, w] == v[j, w - 2]
            for j in T_international
            for w in W
            if w > W[1]
        ),
        name="C16_international_order_arrival"
    )

# ============================================================
# 15. MODEL SIZE KONTROLÜ
# ============================================================

model.update()

print("\nModel kısıtları kuruldu.")
print("Toplam variable sayısı:", model.NumVars)
print("Toplam constraint sayısı:", model.NumConstrs)

# ============================================================
# 16. MODELİ ÇÖZME
# ============================================================

print("\nGurobi çözüme başlıyor...\n")

model.optimize()

# ============================================================
# 17. SONUÇLARI RAPORLAMA
# ============================================================

if model.status == GRB.OPTIMAL:
    print("\nOptimal çözüm bulundu.")
    print(f"Toplam maliyet: {model.objVal:,.2f} TL")

    print("\nSonuçlar Excel dosyasına aktarılıyor...")

    q_results = [
        {
            "Lokasyon": i,
            "Stok Kodu": j,
            "Hafta": w,
            "Siparis_Miktari_q": q[i, j, w].X
        }
        for i in I
        for j in J
        for w in W
        if q[i, j, w].X > 0.01
    ]

    v_results = [
        {
            "Stok Kodu": j,
            "Hafta": w,
            "Tedarikci_Siparisi_v": v[j, w].X
        }
        for j in J
        for w in W
        if v[j, w].X > 0.01
    ]

    z_results = [
        {
            "Stok Kodu": j,
            "Hafta": w,
            "Depoya_Gelen_Miktar_z": z[j, w].X
        }
        for j in J
        for w in W
        if z[j, w].X > 0.01
    ]

    x_results = [
        {
            "Lokasyon": i,
            "Stok Kodu": j,
            "Hafta": w,
            "Kalan_Stok_x": x[i, j, w].X
        }
        for i in I
        for j in J
        for w in W
        if x[i, j, w].X > 0.01
    ]

    supplier_results = [
        {
            "Tedarikci": s,
            "Hafta": w,
            "Tedarikciden_Siparis_Verildi_mi_u": u[s, w].X
        }
        for s in S
        for w in W
        if u[s, w].X > 0.01
    ]

    arrival_results = [
        {
            "Stok Kodu": j,
            "Hafta": w,
            "Arrival_Input": amount
        }
        for (j, w), amount in Arrival.items()
        if j in J
    ]

    df_q = pd.DataFrame(q_results)
    df_v = pd.DataFrame(v_results)
    df_z = pd.DataFrame(z_results)
    df_x = pd.DataFrame(x_results)
    df_u = pd.DataFrame(supplier_results)
    df_arrival_out = pd.DataFrame(arrival_results)

    # ========================================================
    # WEEKLY INVENTORY OUTPUT FOR VRP PREPARATION
    #
    # Inventory modeli haftalık çalışır.
    # Bu yüzden bu çıktı günlük VRP input'u değildir.
    #
    # Format:
    # store | product | week | weekly_quantity_ijw | req_product_ijw
    #
    # Daha sonra bu haftalık quantity değerleri ayrı bir heuristic ile
    # day_id bazında günlük VRP input'una dönüştürülecek.
    # ========================================================

    weekly_vrp_rows = []

    for i in I:
        if i == DEPOT_ID:
            continue

        store_clean = normalize_store_name(i)

        for j in J:
            for w in W:
                weekly_quantity = int(round(q[i, j, w].X))

                original_week_value = week_to_date_map.get(w, w)

                try:
                    week_value = pd.to_datetime(original_week_value)
                except Exception:
                    week_value = original_week_value

                req_product = 1 if weekly_quantity > 0 else 0

                weekly_vrp_rows.append({
                    "store": store_clean,
                    "product": str(j),
                    "week": week_value,
                    "weekly_quantity_ijw": weekly_quantity,
                    "req_product_ijw": req_product
                })

    df_weekly_vrp_input = pd.DataFrame(weekly_vrp_rows)

    df_weekly_vrp_input = df_weekly_vrp_input[
        ["store", "product", "week", "weekly_quantity_ijw", "req_product_ijw"]
    ]

    df_weekly_vrp_input = df_weekly_vrp_input.sort_values(
        by=["store", "product", "week"]
    ).reset_index(drop=True)

    df_weekly_vrp_positive = df_weekly_vrp_input[
        df_weekly_vrp_input["weekly_quantity_ijw"] > 0
    ].copy()

    print("\nHaftalık VRP hazırlık input'u oluşturuldu.")
    print(df_weekly_vrp_input.head(20))

    print("\nHaftalık VRP input - sadece sevkiyat olan satırlar:")
    print(df_weekly_vrp_positive.head(20))

    # ========================================================
    # OBJECTIVE BREAKDOWN
    # ========================================================

    supplier_fixed_cost_value = sum(
        o.get(s, 0) * u[s, w].X
        for s in S
        for w in W
    )

    purchasing_cost_value = sum(
        p.get(j, 0) * v[j, w].X
        for j in J
        for w in W
    )

    holding_cost_value = sum(
        h.get(j, 0) * x[i, j, w].X
        for i in I
        for j in J
        for w in W
    )

    store_penalty_value = sum(
        Pen.get(j, 0) * x[i, j, w].X
        for i in I
        if i != DEPOT_ID
        for j in J
        for w in W
    )

    df_objective = pd.DataFrame([
        {"Cost Component": "Supplier fixed ordering cost", "Value": supplier_fixed_cost_value},
        {"Cost Component": "Purchasing cost", "Value": purchasing_cost_value},
        {"Cost Component": "Holding cost", "Value": holding_cost_value},
        {"Cost Component": "Store holding penalty", "Value": store_penalty_value},
        {"Cost Component": "Total objective", "Value": model.objVal},
    ])

    # ========================================================
    # EXCEL OUTPUT
    # ========================================================

    output_file = "Minycenter_Inventory_Weekly_Output.xlsx"

    with pd.ExcelWriter(output_file) as writer:
        df_parameter_check.to_excel(writer, sheet_name="Parameter_Check", index=False)
        df_objective.to_excel(writer, sheet_name="Objective_Breakdown", index=False)

        if not df_q.empty:
            df_q.to_excel(writer, sheet_name="Magaza_Siparisleri_q", index=False)

        if not df_v.empty:
            df_v.to_excel(writer, sheet_name="Tedarikci_Siparisleri_v", index=False)

        if not df_z.empty:
            df_z.to_excel(writer, sheet_name="Depoya_Gelen_z", index=False)

        if not df_x.empty:
            df_x.to_excel(writer, sheet_name="Donem_Sonu_Stok_x", index=False)

        if not df_u.empty:
            df_u.to_excel(writer, sheet_name="Tedarikci_Kullanim_u", index=False)

        if not df_arrival_out.empty:
            df_arrival_out.to_excel(writer, sheet_name="Arrival_Input", index=False)

        if not df_weekly_vrp_input.empty:
            df_weekly_vrp_input.to_excel(writer, sheet_name="Weekly_VRP_Input", index=False)

        if not df_weekly_vrp_positive.empty:
            df_weekly_vrp_positive.to_excel(writer, sheet_name="Weekly_VRP_Positive", index=False)

        if len(missing_price) > 0:
            pd.DataFrame({"Missing_Price_Product": missing_price}).to_excel(
                writer, sheet_name="Missing_Price", index=False
            )

        if len(missing_holding) > 0:
            pd.DataFrame({"Missing_Holding_Product": missing_holding}).to_excel(
                writer, sheet_name="Missing_Holding", index=False
            )

        if len(unclassified_products) > 0:
            pd.DataFrame({"Unclassified_Product": unclassified_products}).to_excel(
                writer, sheet_name="Unclassified_Products", index=False
            )

    print(f"\nSonuçlar '{output_file}' dosyasına kaydedildi.")

    if IN_COLAB:
        files.download(output_file)

elif model.status == GRB.INFEASIBLE:
    print("\nModel INFEASIBLE çıktı. Kısıtlar arasında çakışma var.")
    print("IIS raporu oluşturuluyor...")

    model.computeIIS()
    model.write("Minycenter_Inventory_Infeasible.ilp")

    print("Hata raporu 'Minycenter_Inventory_Infeasible.ilp' dosyasına kaydedildi.")

    if IN_COLAB:
        files.download("Minycenter_Inventory_Infeasible.ilp")

elif model.status == GRB.UNBOUNDED:
    print("\nModel UNBOUNDED çıktı. Amaç fonksiyonu sınırsız olabilir.")

elif model.status == GRB.INF_OR_UNBD:
    print("\nModel INFEASIBLE veya UNBOUNDED olabilir.")
    print("Daha net görmek için DualReductions kapatılıp tekrar çözülebilir.")

else:
    print(f"\nModel optimal değil. Durum kodu: {model.status}")