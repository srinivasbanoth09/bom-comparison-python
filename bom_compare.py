import pandas as pd

# STEP 1: Initialize UOM conversion table & load CSV files
UOM = {
    "G": ("KG", 0.001), "KG": ("KG", 1),
    "ML": ("L", 0.001), "L": ("L", 1),
    "MM": ("M", 0.001), "CM": ("M", 0.01), "M": ("M", 1),
    "EA": ("EA", 1), "PC": ("EA", 1), "PCS": ("EA", 1),
}
KEY = ["material", "component", "plant", "base_uom"]

old = pd.read_csv(r"C:\Users\91991\Downloads\test\BOM-OLD.csv", dtype=str, keep_default_na=False)
new = pd.read_csv(r"C:\Users\91991\Downloads\test\BOM-NEW.csv", dtype=str, keep_default_na=False)

# STEP 2: Clean column headers (trim spaces, lowercase)
old.columns = old.columns.str.strip().str.lower().str.replace(" ", "_")
new.columns = new.columns.str.strip().str.lower().str.replace(" ", "_")

# STEP 3: Clean text values & convert qty to numbers
for df in [old, new]:
    for col in ["material", "component", "plant", "uom"]:
        df[col] = df[col].astype(str).str.strip().str.upper()

    df["qty"] = pd.to_numeric(
        df["qty"].astype(str).str.strip().str.replace(",", "", regex=False),
        errors="raise"
    )

    # Stop if there is an unknown unit of measure
    unknown = set(df["uom"]) - set(UOM)
    if unknown:
        raise ValueError(f"Unknown UOM: {sorted(unknown)}")

# STEP 4: Convert all units to base units (e.g., 1000 G -> 1 KG)
for df in [old, new]:
    df["base_uom"] = df["uom"].map(lambda x: UOM[x][0])
    df["qty_base"] = df["qty"] * df["uom"].map(lambda x: UOM[x][1])

# STEP 5: Sum duplicate rows (e.g., 2 EA + 2 EA -> 4 EA)
old = old.groupby(KEY, as_index=False)["qty_base"].sum()
new = new.groupby(KEY, as_index=False)["qty_base"].sum()

# STEP 6: Merge both files & separate Added / Removed / Changed
merged = old.merge(new, on=KEY, how="outer", suffixes=("_old", "_new"), indicator=True)

added = merged[merged["_merge"] == "right_only"][KEY + ["qty_base_new"]].rename(columns={"qty_base_new": "qty_base"}).sort_values(KEY)
removed = merged[merged["_merge"] == "left_only"][KEY + ["qty_base_old"]].rename(columns={"qty_base_old": "qty_base"}).sort_values(KEY)

both = merged[merged["_merge"] == "both"].copy()
both["qty_diff"] = both["qty_base_new"] - both["qty_base_old"]

changed = both[both["qty_diff"].abs() > 1e-6][KEY + ["qty_base_old", "qty_base_new", "qty_diff"]].sort_values(KEY)
unchanged = both[both["qty_diff"].abs() <= 1e-6][KEY + ["qty_base_old", "qty_base_new"]].sort_values(KEY)

# STEP 7: Save results to Excel
with pd.ExcelWriter(r"C:\Users\91991\Downloads\test\BOM_Comparison.xlsx", engine="openpyxl") as writer:
    added.to_excel(writer, sheet_name="Added", index=False)
    removed.to_excel(writer, sheet_name="Removed", index=False)
    changed.to_excel(writer, sheet_name="Changed", index=False)
    unchanged.to_excel(writer, sheet_name="Unchanged", index=False)

print(f"Done! Added: {len(added)} | Removed: {len(removed)} | Changed: {len(changed)} | Unchanged: {len(unchanged)}")

# STEP 8: Two pytest checks (run with: pytest bom_compare.py)
def test_uom_conversion_matches():
    # Edge Case 1: 1000 G in old vs 1 KG in new should match as unchanged
    steel_row = unchanged[(unchanged["material"] == "PUMP100") & (unchanged["component"] == "STEEL")]
    assert len(steel_row) == 1
    assert abs(steel_row["qty_base_old"].iloc[0] - 1.0) < 1e-6
    assert abs(steel_row["qty_base_new"].iloc[0] - 1.0) < 1e-6

def test_duplicate_rows_summed():
    # Edge Case 2: Duplicate BOLT rows (2+2=4 vs 3+3=6 -> diff +2)
    bolt_row = changed[(changed["material"] == "PUMP100") & (changed["component"] == "BOLT")]
    assert len(bolt_row) == 1
    assert abs(bolt_row["qty_base_old"].iloc[0] - 4.0) < 1e-6
    assert abs(bolt_row["qty_base_new"].iloc[0] - 6.0) < 1e-6
    assert abs(bolt_row["qty_diff"].iloc[0] - 2.0) < 1e-6