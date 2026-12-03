
import pandas as pd
from sklearn.linear_model import LinearRegression


def forecast_demand(sales_data, days=30):

    if len(sales_data) < 2:
        return 0

    df = pd.DataFrame(sales_data, columns=["date", "quantity"])

    df["date"] = pd.to_datetime(df["date"])
    df["day_number"] = (
        df["date"] - df["date"].min()
    ).dt.days

    X = df[["day_number"]]
    y = df["quantity"]

    model = LinearRegression()
    model.fit(X, y)

    future_days = pd.DataFrame({
        "day_number": range(
            df["day_number"].max() + 1,
            df["day_number"].max() + days + 1
        )
    })

    predictions = model.predict(future_days)

    total_demand = predictions.sum()

    return max(0, round(total_demand))
