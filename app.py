import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from dash import Dash, dcc, html, dash_table, Input, Output, State, ctx

# LOAD & CLEAN DATASET
file_path = "group2_cleaned_sales (2).xlsx"

df = pd.read_excel(file_path, sheet_name=0)

df.columns = df.columns.str.strip()

raw_dates = df["Date"].astype(str).str.strip()
parsed_dates = pd.to_datetime(raw_dates, errors="coerce")
if parsed_dates.isna().all():
    num_dates = pd.to_numeric(df["Date"], errors="coerce")
    parsed_dates = pd.to_datetime(num_dates, unit="D", origin="1899-12-30", errors="coerce")
if parsed_dates.isna().all():
    parsed_dates = pd.date_range(start="2025-01-01", periods=len(df), freq="D")

df["Date"] = parsed_dates.fillna(pd.Timestamp("2025-01-01"))

numeric_columns = ["Units_Sold", "Discount_Percent", "Unit_Price_ETB", "Revenue_ETB"]
for col in numeric_columns:
    df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

df = df.dropna(subset=["Region", "Product"]).copy()

categorical_columns = ["Region", "Product", "Sales_Channel", "Customer_Type", "Transaction_ID"]
for col in categorical_columns:
    df[col] = df[col].fillna("Unknown").astype(str).str.strip()

df["Month"] = df["Date"].dt.strftime("%B")
df["Month_Number"] = df["Date"].dt.month
df["Year_Month"] = df["Date"].dt.strftime("%Y-%m")
df = df.sort_values("Date")

# COLORS
NAVY = "#142B4A"
BLUE = "#2878B5"
CYAN = "#28A9C5"
GREEN = "#239B72"
ORANGE = "#F39C45"
PURPLE = "#8064A2"
RED = "#D9534F"
BACKGROUND = "#F3F6FA"
WHITE = "#FFFFFF"
TEXT = "#334155"

PALETTE = ["#2878B5", "#28A9C5", "#239B72", "#F39C45", "#8064A2", "#D9534F", "#5C8D89", "#A66DD4"]

# HELPER FUNCTIONS
def format_currency(value):
    return f"ETB {value:,.2f}"

def format_number(value):
    return f"{value:,.0f}"

def make_empty_chart():
    fig = go.Figure()
    fig.add_annotation(
        text="No data available for this selection",
        x=0.5, y=0.5, xref="paper", yref="paper",
        showarrow=False, font=dict(size=15, color="#64748B")
    )
    fig.update_layout(
        height=350, paper_bgcolor="white", plot_bgcolor="white",
        xaxis=dict(visible=False), yaxis=dict(visible=False),
        margin=dict(l=20, r=20, t=20, b=20)
    )
    return fig

def style_chart(fig):
    fig.update_layout(
        title=None, height=350, template="plotly_white",
        paper_bgcolor="white", plot_bgcolor="white",
        font=dict(family="Arial", size=12, color=TEXT),
        margin=dict(l=60, r=35, t=25, b=65),
        legend=dict(orientation="h", yanchor="bottom", y=-0.30, xanchor="center", x=0.5)
    )
    fig.update_xaxes(showgrid=True, gridcolor="#E8EDF3", zeroline=False)
    fig.update_yaxes(showgrid=False, zeroline=False)
    return fig

def chart_card(title, figure):
    return html.Div(
        [
            html.H3(title, style={"fontSize": "17px", "fontWeight": "bold", "color": NAVY, "margin": "0 0 12px 0"}),
            dcc.Graph(figure=figure, config={"displayModeBar": False, "responsive": True}, style={"height": "350px", "width": "100%"})
        ],
        style={
            "backgroundColor": WHITE, "padding": "20px", "borderRadius": "14px",
            "boxShadow": "0 3px 12px rgba(0,0,0,0.06)", "width": "100%",
            "minWidth": "0", "boxSizing": "border-box", "overflow": "hidden"
        }
    )

def kpi_card(title, value, color, description):
    return html.Div(
        [
            html.P(title, style={"fontSize": "14px", "color": "#64748B", "margin": "0 0 10px 0"}),
            html.H2(value, style={"fontSize": "24px", "fontWeight": "bold", "color": color, "margin": "0"}),
            html.P(description, style={"fontSize": "11px", "color": "#94A3B8", "marginTop": "8px"})
        ],
        style={
            "backgroundColor": WHITE, "padding": "20px", "borderRadius": "13px",
            "boxShadow": "0 3px 12px rgba(0,0,0,0.05)", "borderLeft": f"5px solid {color}", "minWidth": "0"
        }
    )

def filter_box(label, component):
    return html.Div(
        [
            html.Label(label, style={"fontWeight": "bold", "fontSize": "13px", "color": NAVY, "marginBottom": "7px", "display": "block"}),
            component
        ],
        style={"flex": "1", "minWidth": "170px"}
    )

# FILTER OPTIONS
regions = sorted(df["Region"].unique())
products = sorted(df["Product"].unique())
channels = sorted(df["Sales_Channel"].unique())
customer_types = sorted(df["Customer_Type"].unique())
months = df[["Month", "Month_Number"]].drop_duplicates().sort_values("Month_Number")["Month"].tolist()

# CREATE DASH APP
server = app.server

app.title = "Retail Sales Performance Dashboard"

# FILTER & SEARCH COMPONENTS
region_filter = dcc.Dropdown(id="region-filter", options=[{"label": r, "value": r} for r in regions], multi=True, placeholder="Select regions", clearable=True)
product_filter = dcc.Dropdown(id="product-filter", options=[{"label": p, "value": p} for p in products], multi=True, placeholder="Select products", clearable=True)
month_filter = dcc.Dropdown(id="month-filter", options=[{"label": m, "value": m} for m in months], multi=True, placeholder="Select months", clearable=True)
channel_filter = dcc.Dropdown(id="channel-filter", options=[{"label": c, "value": c} for c in channels], multi=True, placeholder="Select sales channels", clearable=True)
customer_filter = dcc.Dropdown(id="customer-filter", options=[{"label": c, "value": c} for c in customer_types], multi=True, placeholder="Select customer types", clearable=True)

search_input = dcc.Input(
    id="search-input", type="text",
    placeholder="Search product, region, transaction ID, channel, or customer...",
    debounce=False, n_submit=0,
    style={"width": "100%", "padding": "13px", "border": "1px solid #D9E2EC", "borderRadius": "8px", "fontSize": "14px", "outline": "none"}
)

search_button = html.Button(
    "Search", id="search-button", n_clicks=0,
    style={"backgroundColor": BLUE, "color": WHITE, "padding": "13px 25px", "border": "none", "borderRadius": "8px", "cursor": "pointer", "fontWeight": "bold"}
)

clear_search_button = html.Button(
    "Clear Search", id="clear-search-button", n_clicks=0,
    style={"backgroundColor": "#64748B", "color": WHITE, "padding": "13px 20px", "border": "none", "borderRadius": "8px", "cursor": "pointer", "fontWeight": "bold"}
)

# TABLES
product_summary_table = dash_table.DataTable(
    id="product-table",
    columns=[
        {"name": "Product", "id": "Product"},
        {"name": "Units Sold", "id": "Units Sold"},
        {"name": "Revenue (ETB)", "id": "Revenue (ETB)"},
        {"name": "Average Discount (%)", "id": "Average Discount (%)"}
    ],
    data=[], page_size=8, sort_action="native", style_table={"overflowX": "auto"},
    style_header={"backgroundColor": NAVY, "color": WHITE, "fontWeight": "bold", "padding": "13px", "textAlign": "left"},
    style_cell={"padding": "12px", "fontSize": "13px", "textAlign": "left", "whiteSpace": "normal", "height": "auto"},
    style_data_conditional=[{"if": {"row_index": "odd"}, "backgroundColor": "#F4F7FB"}]
)

transaction_details_table = dash_table.DataTable(
    id="transaction-table",
    columns=[{"name": col, "id": col} for col in ["Transaction_ID", "Date", "Region", "Product", "Sales_Channel", "Units_Sold", "Revenue_ETB"]],
    data=[], page_size=10, page_action="native", sort_action="native", filter_action="native",
    style_table={"overflowX": "auto"},
    style_header={"backgroundColor": NAVY, "color": WHITE, "fontWeight": "bold", "padding": "12px"},
    style_cell={"padding": "10px", "fontSize": "12px", "textAlign": "left", "minWidth": "100px"},
    style_data_conditional=[{"if": {"row_index": "odd"}, "backgroundColor": "#F4F7FB"}]
)

# LAYOUT
app.layout = html.Div(
    [
        html.Div(
            [
                html.Div(
                    [
                        html.H1("Retail Sales Performance Dashboard", style={"color": WHITE, "fontSize": "27px", "margin": "0", "fontWeight": "bold"}),
                        html.P("Sales Analysis and Business Intelligence", style={"color": "#DCE6F1", "fontSize": "14px", "marginTop": "8px"})
                    ]
                ),
                html.Div("RETAIL ANALYTICS", style={"backgroundColor": "#23466C", "color": WHITE, "padding": "10px 16px", "borderRadius": "8px", "fontWeight": "bold", "fontSize": "12px"})
            ],
            style={
                "background": "linear-gradient(120deg, #142B4A, #23618A)", "padding": "28px 32px",
                "borderRadius": "14px", "display": "flex", "justifyContent": "space-between",
                "alignItems": "center", "gap": "15px", "flexWrap": "wrap", "marginBottom": "22px"
            }
        ),
        html.Div(
            [
                html.Div(
                    [
                        html.H3("Dashboard Filters", style={"color": NAVY, "margin": "0", "fontSize": "18px"}),
                        html.Button("Reset Filters", id="reset-button", n_clicks=0, style={"backgroundColor": BLUE, "color": WHITE, "border": "none", "padding": "10px 18px", "borderRadius": "7px", "cursor": "pointer", "fontWeight": "bold"})
                    ],
                    style={"display": "flex", "justifyContent": "space-between", "alignItems": "center", "marginBottom": "18px"}
                ),
                html.Div(
                    [
                        filter_box("Region", region_filter),
                        filter_box("Product", product_filter),
                        filter_box("Month", month_filter),
                        filter_box("Sales Channel", channel_filter),
                        filter_box("Customer Type", customer_filter)
                    ],
                    style={"display": "flex", "gap": "15px", "flexWrap": "wrap"}
                )
            ],
            style={"backgroundColor": WHITE, "padding": "22px", "borderRadius": "14px", "boxShadow": "0 3px 12px rgba(0,0,0,0.05)", "marginBottom": "22px"}
            if __name__ == "__main__":
    app.run(debug=False, host="0.0.0.0", port=8050)

