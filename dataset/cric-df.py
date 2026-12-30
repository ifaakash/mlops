from pathlib import Path
import pandas as pd

data_dir = Path("/Users/aakashmac/DevOps/Github/mlops/dataset")

# Grab only the ball-by-ball CSVs (ignore _info.csv files)
match_files = [
    f for f in data_dir.glob("*.csv")
    if not f.name.endswith("_info.csv")
]

# Read and combine into a single DataFrame
df = pd.concat((pd.read_csv(f, low_memory=False) for f in match_files), ignore_index=True)

print(df.shape)
print(df.head)
print(df.columns.tolist())
