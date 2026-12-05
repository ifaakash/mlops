"""Step 4: load the saved model and predict one house — no training here."""
import joblib
import pandas as pd

MODEL_PATH = "models/model.joblib"

model = joblib.load(MODEL_PATH)  # inference only needs the artifact, not the training data

# One new district, written by hand — this is what an API request will look like in Stage 1.
# Keys must match the training feature names exactly (the model's input schema).
sample = {
    "MedInc": 8.3,        # median income, in $10k
    "HouseAge": 41.0,
    "AveRooms": 7.0,
    "AveBedrms": 1.0,
    "Population": 322.0,
    "AveOccup": 2.5,
    "Latitude": 37.88,
    "Longitude": -122.23,
}

X = pd.DataFrame([sample])
price = model.predict(X)[0]
print(f"Predicted median house value: {price:.3f}  (~${price * 100_000:,.0f})")
