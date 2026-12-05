"""Step 1: look at the data before training anything."""
from sklearn.datasets import fetch_california_housing

# as_frame=True -> pandas DataFrame instead of raw numpy arrays (easier to read)
data = fetch_california_housing(as_frame=True)
df = data.frame  # features + target in one table

print("Shape (rows, columns):", df.shape)
print("\nFeatures (X):", data.feature_names)
print("Target  (y):", data.target_names)
print("\nFirst 5 samples:\n", df.head())
print("\nSummary stats:\n", df.describe().round(2))
