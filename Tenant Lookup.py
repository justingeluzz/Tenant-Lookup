import pandas as pd
import re
from rapidfuzz import process, fuzz

# -----------------------------
# Normalize address (light only)
# -----------------------------
def normalize_address(addr):
    if pd.isna(addr):
        return ""
    addr = addr.lower()
    addr = re.sub(r"[^\w\s]", " ", addr)  # remove punctuation
    addr = re.sub(r"\b(ne|nw|se|sw)\b", " ", addr)  # remove directions
    addr = re.sub(r"\s+", " ", addr).strip()
    return addr

# -----------------------------
# Extract ZIP code
# -----------------------------
def extract_zip(addr):
    match = re.search(r"\b\d{5}\b", str(addr))
    return match.group(0) if match else None

# -----------------------------
# Load File2
# -----------------------------
file2 = pd.read_excel("file2.xlsx")

file2["norm_location"] = file2["location"].apply(normalize_address)
file2["zip"] = file2["location"].apply(extract_zip)

# Group by ZIP (for smarter matching)
zip_groups = file2.groupby("zip")

# Fallback full list
all_locations = file2["norm_location"].tolist()
full_map = dict(zip(file2["norm_location"], file2["title"]))

# -----------------------------
# Matching function
# -----------------------------
def find_best_match(norm_addr, raw_addr, threshold=70):
    zip_code = extract_zip(raw_addr)

    # Try ZIP-based matching first
    if zip_code and zip_code in zip_groups.groups:
        subset = zip_groups.get_group(zip_code)
        choices = subset["norm_location"].tolist()
        local_map = dict(zip(subset["norm_location"], subset["title"]))
    else:
        # fallback to all
        choices = all_locations
        local_map = full_map

    match, score, _ = process.extractOne(
        norm_addr,
        choices,
        scorer=fuzz.token_set_ratio
    )

    return local_map.get(match) if score >= threshold else None

# -----------------------------
# Load File1 (ALL sheets)
# -----------------------------
file1_path = "file1.xlsx"
sheets = pd.read_excel(file1_path, sheet_name=None)

updated_sheets = {}

# -----------------------------
# Process each sheet
# -----------------------------
for sheet_name, df in sheets.items():

    if "Address" in df.columns:

        df["norm_address"] = df["Address"].apply(normalize_address)

        results = []
        for i, addr in enumerate(df["norm_address"]):
            raw_addr = df.loc[i, "Address"]
            result = find_best_match(addr, raw_addr)
            results.append(result)

        # Update Tenant Name column ONLY
        if "Tenant Name" in df.columns:
            df["Tenant Name"] = df["Tenant Name"].fillna(pd.Series(results))
        else:
            df["Tenant Name"] = results

        df.drop(columns=["norm_address"], inplace=True)

    updated_sheets[sheet_name] = df

# -----------------------------
# Save BACK to File1
# -----------------------------
with pd.ExcelWriter(file1_path, engine="openpyxl", mode="w") as writer:
    for sheet_name, df in updated_sheets.items():
        df.to_excel(writer, sheet_name=sheet_name, index=False)

print("File1 successfully updated (both sheets, Tenant Name filled)")