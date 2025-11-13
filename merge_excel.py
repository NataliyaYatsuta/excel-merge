import pandas as pd

# List of Excel files
files = [
    "clients.xlsx",
    "inventory.xlsx",
    "orders.xlsx",
    "products.xlsx",
    "shipments.xlsx",
    "suppliers.xlsx"
]

# Load all files into a dictionary
dfs = {f: pd.read_excel(f) for f in files}

# Common key for merging
merge_key = "client_id"

# Start merging from the first file
merged_df = dfs[files[0]].copy()

for f in files[1:]:
    df = dfs[f]
    if merge_key in df.columns:
        # Merge dataframes on the common key (outer merge to keep all rows)
        merged_df = pd.merge(merged_df, df, on=merge_key, how="outer")
    else:
        # If the key does not exist, just add new columns
        merged_df = pd.concat([merged_df, df], axis=1)

# Remove duplicate rows
merged_df = merged_df.drop_duplicates()

# Generate a report of missing values
problematic_rows = []
for col in merged_df.columns:
    missing = merged_df[merged_df[col].isna()]
    for idx, row in missing.iterrows():
        problematic_rows.append({
            'merge_key': row.get(merge_key, None),
            'row_index': idx,
            'column': col
        })

# Save detailed report of problematic rows if any
if problematic_rows:
    pd.DataFrame(problematic_rows).to_csv("problematic_columns_detailed.csv", index=False)
    print("⚠️ Problematic rows saved to 'problematic_columns_detailed.csv'")

# Save the final merged file
merged_df.to_excel("merged_result.xlsx", index=False)
print("✅ Final merged file saved as 'merged_result.xlsx'")
