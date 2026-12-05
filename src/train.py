"""Step 4: train the chosen model, evaluate it, save it as an artifact."""
from pathlib import Path

import joblib
from sklearn.datasets import fetch_california_housing
from sklearn.ensemble import RandomForestRegressor
from sklearn.linear_model import LinearRegression
from sklearn.metrics import mean_absolute_error
from sklearn.model_selection import train_test_split

TEST_SIZE = 0.2      # 20% of rows hidden from the model during training
RANDOM_STATE = 42    # fixed seed -> same split every run

# Hyperparameters for RandomForest (you choose these; the model doesn't learn them)
N_ESTIMATORS = 100   # number of trees
MAX_DEPTH = 15       # chosen: ~$500 worse than unlimited depth, ~60MB vs ~145MB

MODEL_PATH = Path("models/model.joblib")

# X = features (inputs), y = target (what we predict). Price is in $100k units.
X, y = fetch_california_housing(return_X_y=True, as_frame=True)

X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=TEST_SIZE, random_state=RANDOM_STATE
)
print(f"Train rows: {len(X_train)} | Test rows: {len(X_test)}\n")

models = {
    "LinearRegression (baseline)": LinearRegression(),
    "RandomForest": RandomForestRegressor(
        n_estimators=N_ESTIMATORS,
        max_depth=MAX_DEPTH,
        random_state=RANDOM_STATE,  # trees use randomness too -> seed it
        n_jobs=-1,                  # use all CPU cores
    ),
}

for name, model in models.items():
    model.fit(X_train, y_train)  # training: model learns its parameters from train data only
    train_mae = mean_absolute_error(y_train, model.predict(X_train))
    test_mae = mean_absolute_error(y_test, model.predict(X_test))
    print(f"{name}")
    print(f"  Train MAE: {train_mae:.3f}  (~${train_mae * 100_000:,.0f})")
    print(f"  Test  MAE: {test_mae:.3f}  (~${test_mae * 100_000:,.0f})")
    print(f"  Gap (test - train): {test_mae - train_mae:.3f}\n")

# Only the chosen model becomes the artifact; the baseline is just for comparison
MODEL_PATH.parent.mkdir(exist_ok=True)
joblib.dump(models["RandomForest"], MODEL_PATH)
print(f"Saved RandomForest -> {MODEL_PATH}")
