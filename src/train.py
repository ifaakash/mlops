"""Step 2: split data -> train a model -> measure how good it is."""
from sklearn.datasets import fetch_california_housing
from sklearn.linear_model import LinearRegression
from sklearn.metrics import mean_absolute_error
from sklearn.model_selection import train_test_split

TEST_SIZE = 0.5      # 20% of rows hidden from the model during training
RANDOM_STATE = 42    # fixed seed -> same split every run

# X = features (inputs), y = target (what we predict). Price is in $100k units.
X, y = fetch_california_housing(return_X_y=True, as_frame=True)

X_train, X_test, y_train, y_test = train_test_split(
    X, y, test_size=TEST_SIZE, random_state=RANDOM_STATE
)
print(f"Train rows: {len(X_train)} | Test rows: {len(X_test)}")

model = LinearRegression()
model.fit(X_train, y_train)  # training: model learns its parameters from train data only

# Score on both sets: train = data it has seen, test = data it has never seen
train_mae = mean_absolute_error(y_train, model.predict(X_train))
test_mae = mean_absolute_error(y_test, model.predict(X_test))

print(f"Train MAE: {train_mae:.3f}  (~${train_mae * 100_000:,.0f} off on average)")
print(f"Test  MAE: {test_mae:.3f}  (~${test_mae * 100_000:,.0f} off on average)")
