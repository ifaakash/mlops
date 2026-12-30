import kagglehub

# Download latest version
path = kagglehub.dataset_download("adrianmcmahon/ipl-ball-by-ball-2008-2026")

print("Path to dataset files:", path)
