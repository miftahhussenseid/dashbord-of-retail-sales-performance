import os
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from dash import Dash, dcc, html, dash_table, Input, Output, State, ctx, no_update

# ---------------------------------------------------------------
# LOAD & CLEAN DATASET
# Put the Excel file in the SAME folder as this app.py file.
# Tip: rename it to "sales.xlsx" to avoid problems with spaces/brackets.
# ---------------------------------------------------------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CANDIDATE_FILES = ["sales.xlsx", "group2_cleaned_sales (2).xlsx", "group2_cleaned_sales.xlsx"]

file_path = None
for name in CANDIDATE_FILES:
    p = os.path.join(BASE_DIR, name)
    if os.path.exists(p):
        file_path = p
        break
if file_path is None:
    raise FileNotFoundError(
        "Excel file not found. Put 'sales.xlsx' (or 'group2_cleaned_sales (2).xlsx') next to app.py"
    )

df = pd.read_excel(file_path, sheet_name=0)
df.columns = df.columns.str.strip()

raw_dates = df["Date"].astype(str).str.strip()
parsed_dates = pd.to_datetime(raw_dates, errors="coerce")
if parsed_dates.isna().all():
    num_dates = pd.to_numeric(df["Date"], errors="coerce")
    parsed_dates = pd.to_datetime(num_dates, unit="D", origin="1899-12-30", errors="coerce")
if parsed_dates.isna().all():
    parsed_dates = pd.Series(pd.date_range(start="2025-01-01", periods=len(df), freq="D"), index=df.index)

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
df = df.sort_values("Date").reset_index(drop=True)

# Combined text column used by the search box
df["_search"] = (
    df["Product"] + " " + df["Region"] + " " + df["Transaction_ID"] + " "
    + df["Sales_Channel"] + " " + df["Customer_Type"]
).str.lower()

# ---------------------------------------------------------------
# COLORS
# ---------------------------------------------------------------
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

# ---------------------------------------------------------------
# HELPER FUNCTIONS
# ---------------------------------------------------------------
def format_currency(value):
    return f"ETB {value:,.2f}"


def format_number(value):
    return f"{value:,.0f}"


def make_empty_chart():
    fig = go.Figure()
    fig.add_annotation(
        text="No data available for this selection",
        x=0.5, y=0.5, xref="paper", yref="paper",
        showarrow=False, font=dict(size=15, color="#64748B"),
    )
    fig.update_layout(
        height=350, paper_bgcolor="white", plot_bgcolor="white",
        xaxis=dict(visible=False), yaxis=dict(visible=False),
        margin=dict(l=20, r=20, t=20, b=20),
    )
    return fig


def style_chart(fig):
    fig.update_layout(
        title=None, height=350, template="plotly_white",
        paper_bgcolor="white", plot_bgcolor="white",
        font=dict(family="Arial", size=12, color=TEXT),
        margin=dict(l=60, r=35, t=25, b=65),
        legend=dict(orientation="h", yanchor="bottom", y=-0.30, xanchor="center", x=0.5),
    )
    fig.update_xaxes(showgrid=True, gridcolor="#E8EDF3", zeroline=False)
    fig.update_yaxes(showgrid=False, zeroline=False)
    return fig


def chart_card(title, graph_id):
    return html.Div(
        [
            html.H3(title, style={"fontSize": "17px", "fontWeight": "bold", "color": NAVY, "margin": "0 0 12px 0"}),
            dcc.Graph(
                id=graph_id, figure=make_empty_chart(),
                config={"displayModeBar": False, "responsive": True},
                style={"height": "350px", "width": "100%"},
            ),
        ],
        style={
            "backgroundColor": WHITE, "padding": "20px", "borderRadius": "14px",
            "boxShadow": "0 3px 12px rgba(0,0,0,0.06)", "width": "100%",
            "minWidth": "0", "boxSizing": "border-box", "overflow": "hidden",
        },
    )


def kpi_card(title, value, color, description):
    return html.Div(
        [
            html.P(title, style={"fontSize": "14px", "color": "#64748B", "margin": "0 0 10px 0"}),
            html.H2(value, style={"fontSize": "24px", "fontWeight": "bold", "color": color, "margin": "0"}),
            html.P(description, style={"fontSize": "11px", "color": "#94A3B8", "marginTop": "8px"}),
        ],
        style={
            "backgroundColor": WHITE, "padding": "20px", "borderRadius": "13px",
            "boxShadow": "0 3px 12px rgba(0,0,0,0.05)", "borderLeft": f"5px solid {color}", "minWidth": "0",
        },
    )


def filter_box(label, component):
    return html.Div(
        [
            html.Label(label, style={"fontWeight": "bold", "fontSize": "13px", "color": NAVY,
                                     "marginBottom": "7px", "display": "block"}),
            component,
        ],
        style={"flex": "1", "minWidth": "170px"},
    )


def apply_filters(regions_sel, products_sel, months_sel, channels_sel, customers_sel, query):
    d = df
    if regions_sel:
        d = d[d["Region"].isin(regions_sel)]
    if products_sel:
        d = d[d["Product"].isin(products_sel)]
    if months_sel:
        d = d[d["Month"].isin(months_sel)]
    if channels_sel:
        d = d[d["Sales_Channel"].isin(channels_sel)]
    if customers_sel:
        d = d[d["Customer_Type"].isin(customers_sel)]
    if query and query.strip():
        d = d[d["_search"].str.contains(query.strip().lower(), regex=False)]
    return d


# ---------------------------------------------------------------
# FILTER OPTIONS
# ---------------------------------------------------------------
regions = sorted(df["Region"].unique())
products = sorted(df["Product"].unique())
channels = sorted(df["Sales_Channel"].unique())
customer_types = sorted(df["Customer_Type"].unique())
months = df[["Month", "Month_Number"]].drop_duplicates().sort_values("Month_Number")["Month"].tolist()

# ---------------------------------------------------------------
# CREATE DASH APP  (server is what hosting platforms use)
# ---------------------------------------------------------------
app = Dash(__name__)
server = app.server
app.title = "Retail Sales Performance Dashboard"

# ---------------------------------------------------------------
# FILTER & SEARCH COMPONENTS
# ---------------------------------------------------------------
region_filter = dcc.Dropdown(id="region-filter", options=[{"label": r, "value": r} for r in regions],
                             multi=True, placeholder="Select regions", clearable=True)
product_filter = dcc.Dropdown(id="product-filter", options=[{"label": p, "value": p} for p in products],
                              multi=True, placeholder="Select products", clearable=True)
month_filter = dcc.Dropdown(id="month-filter", options=[{"label": m, "value": m} for m in months],
                            multi=True, placeholder="Select months", clearable=True)
channel_filter = dcc.Dropdown(id="channel-filter", options=[{"label": c, "value": c} for c in channels],
                              multi=True, placeholder="Select sales channels", clearable=True)
customer_filter = dcc.Dropdown(id="customer-filter", options=[{"label": c, "value": c} for c in customer_types],
                               multi=True, placeholder="Select customer types", clearable=True)

search_input = dcc.Input(
    id="search-input", type="text",
    placeholder="Search product, region, transaction ID, channel, or customer...",
    debounce=False, n_submit=0,
    style={"width": "100%", "padding": "13px", "border": "1px solid #D9E2EC",
           "borderRadius": "8px", "fontSize": "14px", "outline": "none", "boxSizing": "border-box"},
)

search_button = html.Button(
    "Search", id="search-button", n_clicks=0,
    style={"backgroundColor": BLUE, "color": WHITE, "padding": "13px 25px", "border": "none",
           "borderRadius": "8px", "cursor": "pointer", "fontWeight": "bold"},
)

clear_search_button = html.Button(
    "Clear Search", id="clear-search-button", n_clicks=0,
    style={"backgroundColor": "#64748B", "color": WHITE, "padding": "13px 20px", "border": "none",
           "borderRadius": "8px", "cursor": "pointer", "fontWeight": "bold"},
)

# ---------------------------------------------------------------
# TABLES
# ---------------------------------------------------------------
product_summary_table = dash_table.DataTable(
    id="product-table",
    columns=[
        {"name": "Product", "id": "Product"},
        {"name": "Units Sold", "id": "Units Sold"},
        {"name": "Revenue (ETB)", "id": "Revenue (ETB)"},
        {"name": "Average Discount (%)", "id": "Average Discount (%)"},
    ],
    data=[], page_size=8, sort_action="native", style_table={"overflowX": "auto"},
    style_header={"backgroundColor": NAVY, "color": WHITE, "fontWeight": "bold", "padding": "13px", "textAlign": "left"},
    style_cell={"padding": "12px", "fontSize": "13px", "textAlign": "left", "whiteSpace": "normal", "height": "auto"},
    style_data_conditional=[{"if": {"row_index": "odd"}, "backgroundColor": "#F4F7FB"}],
)

transaction_details_table = dash_table.DataTable(
    id="transaction-table",
    columns=[{"name": c, "id": c} for c in
             ["Transaction_ID", "Date", "Region", "Product", "Sales_Channel", "Units_Sold", "Revenue_ETB"]],
    data=[], page_size=10, page_action="native", sort_action="native", filter_action="native",
    style_table={"overflowX": "auto"},
    style_header={"backgroundColor": NAVY, "color": WHITE, "fontWeight": "bold", "padding": "12px"},
    style_cell={"padding": "10px", "fontSize": "12px", "textAlign": "left", "minWidth": "100px"},
    style_data_conditional=[{"if": {"row_index": "odd"}, "backgroundColor": "#F4F7FB"}],
)


def table_card(title, table):
    return html.Div(
        [
            html.H3(title, style={"fontSize": "17px", "fontWeight": "bold", "color": NAVY, "margin": "0 0 12px 0"}),
            table,
        ],
        style={"backgroundColor": WHITE, "padding": "20px", "borderRadius": "14px",
               "boxShadow": "0 3px 12px rgba(0,0,0,0.06)", "marginBottom": "22px",
               "boxSizing": "border-box", "overflow": "hidden"},
    )


GRID_2 = {"display": "grid", "gridTemplateColumns": "repeat(auto-fit, minmax(380px, 1fr))",
          "gap": "22px", "marginBottom": "22px"}

# ---------------------------------------------------------------
# LAYOUT
# ---------------------------------------------------------------
app.layout = html.Div(
    [
        dcc.Store(id="search-store", data=""),

        # Header
        html.Div(
            [
                html.Div(
                    [
                        html.H1("Retail Sales Performance Dashboard",
                                style={"color": WHITE, "fontSize": "27px", "margin": "0", "fontWeight": "bold"}),
                        html.P("Sales Analysis and Business Intelligence",
                               style={"color": "#DCE6F1", "fontSize": "14px", "marginTop": "8px"}),
                    ]
                ),
                html.Div("RETAIL ANALYTICS",
                         style={"backgroundColor": "#23466C", "color": WHITE, "padding": "10px 16px",
                                "borderRadius": "8px", "fontWeight": "bold", "fontSize": "12px"}),
            ],
            style={
                "background": "linear-gradient(120deg, #142B4A, #23618A)", "padding": "28px 32px",
                "borderRadius": "14px", "display": "flex", "justifyContent": "space-between",
                "alignItems": "center", "gap": "15px", "flexWrap": "wrap", "marginBottom": "22px",
            },
        ),

        # Filters
        html.Div(
            [
                html.Div(
                    [
                        html.H3("Dashboard Filters", style={"color": NAVY, "margin": "0", "fontSize": "18px"}),
                        html.Button("Reset Filters", id="reset-button", n_clicks=0,
                                    style={"backgroundColor": BLUE, "color": WHITE, "border": "none",
                                           "padding": "10px 18px", "borderRadius": "7px",
                                           "cursor": "pointer", "fontWeight": "bold"}),
                    ],
                    style={"display": "flex", "justifyContent": "space-between",
                           "alignItems": "center", "marginBottom": "18px"},
                ),
                html.Div(
                    [
                        filter_box("Region", region_filter),
                        filter_box("Product", product_filter),
                        filter_box("Month", month_filter),
                        filter_box("Sales Channel", channel_filter),
                        filter_box("Customer Type", customer_filter),
                    ],
                    style={"display": "flex", "gap": "15px", "flexWrap": "wrap"},
                ),
            ],
            style={"backgroundColor": WHITE, "padding": "22px", "borderRadius": "14px",
                   "boxShadow": "0 3px 12px rgba(0,0,0,0.05)", "marginBottom": "22px"},
        ),

        # Search
        html.Div(
            [
                html.H3("Search Transactions", style={"color": NAVY, "margin": "0 0 14px 0", "fontSize": "18px"}),
                html.Div(
                    [html.Div(search_input, style={"flex": "1", "minWidth": "250px"}),
                     search_button, clear_search_button],
                    style={"display": "flex", "gap": "12px", "flexWrap": "wrap", "alignItems": "center"},
                ),
            ],
            style={"backgroundColor": WHITE, "padding": "22px", "borderRadius": "14px",
                   "boxShadow": "0 3px 12px rgba(0,0,0,0.05)", "marginBottom": "22px"},
        ),

        # KPIs
        html.Div(
            id="kpi-container",
            style={"display": "grid", "gridTemplateColumns": "repeat(auto-fit, minmax(190px, 1fr))",
                   "gap": "18px", "marginBottom": "22px"},
        ),

        # Charts
        html.Div([chart_card("Revenue Trend by Month", "trend-chart"),
                  chart_card("Revenue by Region", "region-chart")], style=GRID_2),
        html.Div([chart_card("Revenue by Product", "product-chart"),
                  chart_card("Revenue by Sales Channel", "channel-chart")], style=GRID_2),
        html.Div([chart_card("Revenue by Customer Type", "customer-chart"),
                  chart_card("Units Sold by Month", "units-chart")], style=GRID_2),

        # Tables
        table_card("Product Summary", product_summary_table),
        table_card("Transaction Details", transaction_details_table),
    ],
    style={"backgroundColor": BACKGROUND, "minHeight": "100vh", "padding": "26px",
           "fontFamily": "Arial, sans-serif", "maxWidth": "1500px", "margin": "0 auto",
           "boxSizing": "border-box"},
)

# ---------------------------------------------------------------
# CALLBACKS
# ---------------------------------------------------------------
@app.callback(
    Output("region-filter", "value"),
    Output("product-filter", "value"),
    Output("month-filter", "value"),
    Output("channel-filter", "value"),
    Output("customer-filter", "value"),
    Output("search-input", "value"),
    Input("reset-button", "n_clicks"),
    Input("clear-search-button", "n_clicks"),
    prevent_initial_call=True,
)
def reset_controls(reset_clicks, clear_clicks):
    trigger = ctx.triggered_id
    if trigger == "reset-button":
        return None, None, None, None, None, ""
    if trigger == "clear-search-button":
        return no_update, no_update, no_update, no_update, no_update, ""
    return no_update, no_update, no_update, no_update, no_update, no_update


@app.callback(
    Output("search-store", "data"),
    Input("search-button", "n_clicks"),
    Input("search-input", "n_submit"),
    Input("clear-search-button", "n_clicks"),
    Input("reset-button", "n_clicks"),
    State("search-input", "value"),
    prevent_initial_call=True,
)
def commit_search(search_clicks, submits, clear_clicks, reset_clicks, value):
    if ctx.triggered_id in ("clear-search-button", "reset-button"):
        return ""
    return value or ""


@app.callback(
    Output("kpi-container", "children"),
    Output("trend-chart", "figure"),
    Output("region-chart", "figure"),
    Output("product-chart", "figure"),
    Output("channel-chart", "figure"),
    Output("customer-chart", "figure"),
    Output("units-chart", "figure"),
    Output("product-table", "data"),
    Output("transaction-table", "data"),
    Input("region-filter", "value"),
    Input("product-filter", "value"),
    Input("month-filter", "value"),
    Input("channel-filter", "value"),
    Input("customer-filter", "value"),
    Input("search-store", "data"),
)
def update_dashboard(region_v, product_v, month_v, channel_v, customer_v, query):
    d = apply_filters(region_v, product_v, month_v, channel_v, customer_v, query)

    if d.empty:
        kpis = [
            kpi_card("Total Revenue", format_currency(0), BLUE, "No matching data"),
            kpi_card("Units Sold", "0", GREEN, "No matching data"),
            kpi_card("Transactions", "0", ORANGE, "No matching data"),
            kpi_card("Avg. Revenue / Transaction", format_currency(0), PURPLE, "No matching data"),
            kpi_card("Average Discount", "0.0%", CYAN, "No matching data"),
        ]
        empty = make_empty_chart()
        return kpis, empty, empty, empty, empty, empty, empty, [], []

    total_rev = d["Revenue_ETB"].sum()
    total_units = d["Units_Sold"].sum()
    n_tx = d["Transaction_ID"].nunique()
    avg_rev = total_rev / n_tx if n_tx else 0
    avg_disc = d["Discount_Percent"].mean()

    kpis = [
        kpi_card("Total Revenue", format_currency(total_rev), BLUE, "Sum of revenue in selection"),
        kpi_card("Units Sold", format_number(total_units), GREEN, "Total units sold"),
        kpi_card("Transactions", format_number(n_tx), ORANGE, "Unique transaction IDs"),
        kpi_card("Avg. Revenue / Transaction", format_currency(avg_rev), PURPLE, "Revenue per transaction"),
        kpi_card("Average Discount", f"{avg_disc:.1f}%", CYAN, "Mean discount percent"),
    ]

    # Revenue trend
    trend = d.groupby("Year_Month", as_index=False)["Revenue_ETB"].sum().sort_values("Year_Month")
    trend_fig = px.line(trend, x="Year_Month", y="Revenue_ETB", markers=True,
                        color_discrete_sequence=[BLUE],
                        labels={"Year_Month": "Month", "Revenue_ETB": "Revenue (ETB)"})
    style_chart(trend_fig)
    trend_fig.update_yaxes(showgrid=True, gridcolor="#E8EDF3")

    # Region
    reg = d.groupby("Region", as_index=False)["Revenue_ETB"].sum().sort_values("Revenue_ETB", ascending=False)
    region_fig = px.bar(reg, x="Region", y="Revenue_ETB", color="Region",
                        color_discrete_sequence=PALETTE,
                        labels={"Revenue_ETB": "Revenue (ETB)"})
    style_chart(region_fig)
    region_fig.update_layout(showlegend=False)

    # Product
    prod = d.groupby("Product", as_index=False)["Revenue_ETB"].sum().sort_values("Revenue_ETB", ascending=True)
    product_fig = px.bar(prod, x="Revenue_ETB", y="Product", orientation="h", color="Product",
                         color_discrete_sequence=PALETTE,
                         labels={"Revenue_ETB": "Revenue (ETB)"})
    style_chart(product_fig)
    product_fig.update_layout(showlegend=False)

    # Channel
    ch = d.groupby("Sales_Channel", as_index=False)["Revenue_ETB"].sum()
    channel_fig = px.pie(ch, names="Sales_Channel", values="Revenue_ETB", hole=0.45,
                         color_discrete_sequence=PALETTE)
    style_chart(channel_fig)

    # Customer type
    cu = d.groupby("Customer_Type", as_index=False)["Revenue_ETB"].sum()
    customer_fig = px.pie(cu, names="Customer_Type", values="Revenue_ETB", hole=0.45,
                          color_discrete_sequence=PALETTE[2:] + PALETTE[:2])
    style_chart(customer_fig)

    # Units by month
    um = (d.groupby(["Month_Number", "Month"], as_index=False)["Units_Sold"].sum()
          .sort_values("Month_Number"))
    units_fig = px.bar(um, x="Month", y="Units_Sold", color_discrete_sequence=[GREEN],
                       labels={"Units_Sold": "Units Sold"})
    style_chart(units_fig)
    units_fig.update_xaxes(categoryorder="array", categoryarray=um["Month"].tolist())

    # Product summary table
    ps = (d.groupby("Product")
          .agg(**{"Units Sold": ("Units_Sold", "sum"),
                  "Revenue (ETB)": ("Revenue_ETB", "sum"),
                  "Average Discount (%)": ("Discount_Percent", "mean")})
          .reset_index()
          .sort_values("Revenue (ETB)", ascending=False))
    ps["Units Sold"] = ps["Units Sold"].map(format_number)
    ps["Revenue (ETB)"] = ps["Revenue (ETB)"].map(lambda v: f"{v:,.2f}")
    ps["Average Discount (%)"] = ps["Average Discount (%)"].map(lambda v: f"{v:.1f}")

    # Transaction table
    tx = d[["Transaction_ID", "Date", "Region", "Product", "Sales_Channel", "Units_Sold", "Revenue_ETB"]].copy()
    tx["Date"] = tx["Date"].dt.strftime("%Y-%m-%d")
    tx["Revenue_ETB"] = tx["Revenue_ETB"].round(2)

    return (kpis, trend_fig, region_fig, product_fig, channel_fig, customer_fig, units_fig,
            ps.to_dict("records"), tx.to_dict("records"))


# ---------------------------------------------------------------
# RUN
# ---------------------------------------------------------------
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8050))
    app.run(debug=False, host="0.0.0.0", port=port)
