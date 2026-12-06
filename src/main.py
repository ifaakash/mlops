from contextlib import asynccontextmanager
from pathlib import Path

import joblib
import numpy as np
from fastapi import FastAPI, HTTPException
from pydantic import BaseModel, Field

MODEL_PATH = Path("models/model.joblib")
ml_models = {}


@asynccontextmanager
async def lifespan(app: FastAPI):
    # Runs once when the server starts
    if not MODEL_PATH.exists():
        raise RuntimeError(f"Model file not found at {MODEL_PATH}")
    ml_models["housing"] = joblib.load(MODEL_PATH)
    yield
    # Runs once when the server shuts down
    ml_models.clear()


app = FastAPI(title="Housing Price Predictor", lifespan=lifespan)


# 1. Input schema: validates all 8 features automatically
class HousingFeatures(BaseModel):
    MedInc: float = Field(..., gt=0, description="Median income in block group")
    HouseAge: float = Field(..., ge=0, description="Median house age in years")
    AveRooms: float = Field(..., gt=0, description="Average rooms per household")
    AveBedrms: float = Field(..., gt=0, description="Average bedrooms per household")
    Population: float = Field(..., gt=0, description="Block group population")
    AveOccup: float = Field(..., gt=0, description="Average household members")
    Latitude: float = Field(..., ge=-90, le=90)
    Longitude: float = Field(..., ge=-180, le=180)


# 2. Output schema: documents and enforces the response shape
class PredictionResponse(BaseModel):
    predicted_price: float


@app.get("/health")
def health_check():
    model_loaded = "housing" in ml_models
    return {
        "status": "ok" if model_loaded else "degraded",
        "model_loaded": model_loaded,
    }


@app.post("/predict", response_model=PredictionResponse)
def predict(features: HousingFeatures):
    model = ml_models.get("housing")
    if model is None:
        raise HTTPException(status_code=503, detail="Model is not loaded")

    # Convert validated Pydantic fields into a 2D array in training order
    input_array = np.array([[
        features.MedInc,
        features.HouseAge,
        features.AveRooms,
        features.AveBedrms,
        features.Population,
        features.AveOccup,
        features.Latitude,
        features.Longitude,
    ]])

    prediction = model.predict(input_array)[0]

    # Cast numpy float to native Python float for JSON serialization
    return PredictionResponse(predicted_price=float(prediction))
