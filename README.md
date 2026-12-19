# MEDIFUND AI

MEDIFUND AI is a hospital budget and stock dashboard. It shows
budget use, unpaid invoices, procurement orders and medicine,
stores and generator stock, and gives budget and low-stock
alerts before money or essential stock runs out.

The system only alerts. Hospital management makes the final
decision. No order or payment is approved automatically.

## Data

The bundled file `MEDIFUND_AI.xlsx` contains dummy/sample data
for demonstration. It is not real hospital data.

To use other data, upload an Excel file from the dashboard menu,
or replace `MEDIFUND_AI.xlsx`. Sheet names, column names and
account codes must stay the same:

- Finance_Budget
- Finance_Invoices
- Procurement
- Medicine_Stock
- Cost_of_Other_Stores
- Generator_POL

Account heads:

- A03927 - Drugs & Medicines
- A03305 - Generator POL
- A03942 - Cost of Other Stores

Amounts are in Rs. million unless a column name says PKR.
Uploaded files are temporary and are not saved on the server.

## Features

- Overview with budget KPI cards, graphs and full alerts
- Departments section for each account head
- Budget section with yearly trend and monthly invoice/order lines
- Reports section with downloadable Excel and CSV reports
- Budget status: Safe below 80% used, Warning 80 to below 100%,
  Critical 100% and above
- Low-stock alerts, essential items first
- Ask AI panel for data questions, comparison and simple estimates

## How to run

Install the required libraries:

    pip install -r requirements.txt

Run the dashboard:

    streamlit run medifund-main.py

## Files

- `medifund-main.py` - main dashboard: layout, graphs, tables, alerts
- `medifund_ai.py` - AI answers, comparison and prediction estimates
- `MEDIFUND_AI.xlsx` - bundled sample data
- `requirements.txt` - required Python libraries
- `.streamlit/config.toml` - dark theme settings
- `LICENSE` - licence file, do not remove

## Credit and licence

MEDIFUND AI modifications by Ahmad and team. Based on the
open-source healthcare-dashboard project by sarina nemati,
used under the MIT License. See the LICENSE file.