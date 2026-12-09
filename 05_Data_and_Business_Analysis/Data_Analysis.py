from pathlib import Path
import pandas as pd
import matplotlib.pyplot as plt

HERE = Path(__file__).resolve().parent
PROJECT = HERE.parent
DATA = HERE / "synthetic_orders.csv"
CHARTS = PROJECT / "10_Assets" / "charts"
CHARTS.mkdir(parents=True, exist_ok=True)

df = pd.read_csv(DATA, parse_dates=["Order_Date","Processing_Date","Dispatch_Date","Expected_Delivery_Date","Actual_Delivery_Date"], dtype=str)
# Numeric and derived fields
df["Order_Value"] = pd.to_numeric(df["Order_Value"], errors="coerce")
df["Processing_Days"] = (pd.to_datetime(df["Processing_Date"], errors="coerce") - pd.to_datetime(df["Order_Date"], errors="coerce")).dt.days
df["Fulfilment_Cycle_Days"] = (pd.to_datetime(df["Actual_Delivery_Date"], errors="coerce") - pd.to_datetime(df["Order_Date"], errors="coerce")).dt.days

valid_deliveries = df["Delivery_Status"].isin(["On Time","Late"])
print("Illustrative synthetic dataset: 1000 records")
print("On-time rate:", round((df.loc[valid_deliveries,"Delivery_Status"].eq("On Time").mean()*100),2), "%")
print("Late delivery rate:", round((df.loc[valid_deliveries,"Delivery_Status"].eq("Late").mean()*100),2), "%")
print("Pre-dispatch cancellation rate:", round((df["Cancellation_Status"].eq("Yes").mean()*100),2), "%")
print("Support enquiry rate:", round((df["Support_Enquiry"].eq("Yes").mean()*100),2), "%")
print("Repeat purchase indicator:", round((df["Customer_Returning_Status"].eq("Yes").mean()*100),2), "%")

category = df.groupby("Product_Category").agg(Orders=("Order_ID","count"), Late_Rate=("Delivery_Status",lambda s: (s=="Late").mean()), Enquiries=("Support_Enquiry",lambda s:(s=="Yes").mean()), Cancellation_Rate=("Cancellation_Status",lambda s:(s=="Yes").mean()))
print(category.round(3).to_string())

plt.figure(figsize=(8,4))
df.loc[valid_deliveries,"Delivery_Status"].value_counts().plot(kind="bar",color=["#17365D","#D9534F"])
plt.title("Illustrative Delivery Performance"); plt.ylabel("Orders"); plt.tight_layout(); plt.savefig(CHARTS/"delivery_performance.png"); plt.close()

plt.figure(figsize=(8,4))
df["Cancellation_Status"].value_counts().plot(kind="bar",color=["#17365D","#D9534F"])
plt.title("Illustrative Cancellation Distribution"); plt.ylabel("Orders"); plt.tight_layout(); plt.savefig(CHARTS/"cancellation_distribution.png"); plt.close()

plt.figure(figsize=(8,4))
df["Support_Enquiry"].value_counts().plot(kind="bar",color=["#17365D","#D9534F"])
plt.title("Illustrative Support Enquiries"); plt.ylabel("Orders"); plt.tight_layout(); plt.savefig(CHARTS/"support_enquiries.png"); plt.close()

plt.figure(figsize=(8,4))
df["Customer_Returning_Status"].value_counts().plot(kind="bar",color=["#17365D","#D9534F"])
plt.title("Illustrative Repeat Purchase Indicators"); plt.ylabel("Orders"); plt.tight_layout(); plt.savefig(CHARTS/"repeat_purchase_indicator.png"); plt.close()

category["Late_Rate"].plot(kind="bar",figsize=(8,4),color="#17365D")
plt.title("Illustrative Late Rate by Category"); plt.ylabel("Proportion"); plt.tight_layout(); plt.savefig(CHARTS/"category_performance.png"); plt.close()

summary = pd.DataFrame([
["Management baseline","Late delivery rate","18%","Reported by management","Not directly comparable to synthetic delivery mix"],
["Management baseline","Pre-dispatch cancellation rate","9%","Reported by management","Synthetic rate may differ"],
["Management baseline","Status enquiry rate","14%","Reported by management","Synthetic rate may differ"],
["Management baseline","90-day repeat purchase rate","22%","Reported by management","Synthetic indicator is illustrative"]
],columns=["Evidence type","Metric","Value","Source","Limitation"])
summary.to_excel(HERE/"Baseline_Analysis.xlsx",index=False)
