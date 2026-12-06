# MLOps Glossary

One-line starter definitions. Deeper notes go in `stage-N.md` after seeing the term in action.

## Stage 0 — Train a model

| Term | Starter definition |
|---|---|
| Dataset | A table of examples the model learns from |
| Sample | One row of the dataset (one house / district) |
| Feature (X) | An input column the model uses (e.g., median income, house age) |
| Target (y) | The column we want to predict (house price) |
| Regression | Predicting a number (price). Classification = predicting a category (spam / not spam) |
| Model | A function learned from data that maps features → target |
| Training / `fit` | Showing the model data so it adjusts its internal numbers to match it |
| Parameters | The internal numbers the model **learns** during training (you don't set them) |
| Hyperparameters | Settings **you choose** before training (e.g., number of trees) |
| Train/test split | Keep some data hidden during training, then use it to check the model on unseen data |
| `test_size` | Fraction of data held out for testing (0.2 = 20%) |
| `random_state` | Seed for the random shuffle, so the same split happens every run (reproducibility) |
| Prediction / inference | Using a trained model to produce an answer for new input |
| Metric | A number that scores how good the predictions are |
| MAE (Mean Absolute Error) | Average of how far off each prediction is; lower is better |
| Overfitting | The model memorises training data: great on train, worse on test |
| Underfitting | The model is too simple: bad on both train and test |
| LinearRegression | A model that fits a straight-line relationship between features and target |
| RandomForest | A model made of many decision trees that average their answers |
| Model artifact | The saved trained model file (here `model.joblib`) that serving loads |
| Baseline | The first simple model whose score every later model must beat |
| Noise floor | How much the metric moves from randomness alone (e.g. changing the seed); smaller "improvements" aren't real |
| `n_estimators` | RandomForest hyperparameter: how many trees to build |
| `max_depth` | RandomForest hyperparameter: how many yes/no questions each tree can ask (`None` = unlimited) |
| Serialization | Turning an in-memory Python object (the trained model) into a file on disk. `joblib.dump` saves it, `joblib.load` reads it back |
| Input schema | The exact feature names (and order) the model was trained on. Every prediction request must match it |
| Out-of-distribution (OOD) | Input that falls outside the range the model saw during training; predictions there are unreliable |
| Extrapolation | Predicting beyond the training range. Tree models can't do it; they just return the edge value |
