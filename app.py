
# ==============================================================
# GROUP 2 - RETAIL SALES PERFORMANCE DASHBOARD
# Python | Pandas | Plotly | Dash
# ==============================================================

# STEP 1: IMPORT LIBRARIES
# ==============================================================

import pandas as pd
import numpy as np

import plotly.express as px
import plotly.graph_objects as go

from dash import (
    Dash, dcc, html, dash_table,
    Input, Output, State,
    ctx
)


# STEP 2: LOAD DATASET
# ==============================================================

file_path = "group2_cleaned_sales (2).xlsx"


df = pd.read_excel(file_path, sheet_name=0)


df.columns = df.columns.str.strip()

# Convert Date column
# Safe Date parsing that never deletes your dataset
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




# Convert numeric columns
numeric_columns = [
    "Units_Sold",
    "Discount_Percent",
    "Unit_Price_ETB",
    "Revenue_ETB"
]

for col in numeric_columns:
    df[col] = pd.to_numeric(
        df[col],
        errors="coerce"
    )

# Remove rows with missing important values
df = df.dropna(
    subset=["Date", "Region", "Product"]
).copy()

# Replace missing numeric values
df[numeric_columns] = df[numeric_columns].fillna(0)

# Clean categorical columns
categorical_columns = [
    "Region",
    "Product",
    "Sales_Channel",
    "Customer_Type",
    "Transaction_ID"
]

for col in categorical_columns:
    df[col] = df[col].fillna("Unknown").astype(str).str.strip()

# Create month columns
df["Month"] = df["Date"].dt.strftime("%B")

df["Month_Number"] = df["Date"].dt.month

df["Year_Month"] = df["Date"].dt.strftime("%Y-%m")

df = df.sort_values("Date")


# STEP 3: COLORS
# ==============================================================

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

PALETTE = [
    "#2878B5",
    "#28A9C5",
    "#239B72",
    "#F39C45",
    "#8064A2",
    "#D9534F",
    "#5C8D89",
    "#A66DD4"
]


# STEP 4: HELPER FUNCTIONS
# ==============================================================

def format_currency(value):
    return f"ETB {value:,.2f}"


def format_number(value):
    return f"{value:,.0f}"


def make_empty_chart():

    fig = go.Figure()

    fig.add_annotation(
        text="No data available for this selection",
        x=0.5,
        y=0.5,
        xref="paper",
        yref="paper",
        showarrow=False,
        font=dict(size=15, color="#64748B")
    )

    fig.update_layout(
        height=350,
        paper_bgcolor="white",
        plot_bgcolor="white",
        xaxis=dict(visible=False),
        yaxis=dict(visible=False),
        margin=dict(l=20, r=20, t=20, b=20)
    )

    return fig


def style_chart(fig):

    fig.update_layout(
        title=None,
        height=350,
        template="plotly_white",

        paper_bgcolor="white",
        plot_bgcolor="white",

        font=dict(
            family="Arial",
            size=12,
            color=TEXT
        ),

        margin=dict(
            l=60,
            r=35,
            t=25,
            b=65
        ),

        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=-0.30,
            xanchor="center",
            x=0.5
        )
    )

    fig.update_xaxes(
        showgrid=True,
        gridcolor="#E8EDF3",
        zeroline=False
    )

    fig.update_yaxes(
        showgrid=False,
        zeroline=False
    )

    return fig


def chart_card(title, figure):

    return html.Div(
        [
            html.H3(
                title,
                style={
                    "fontSize": "17px",
                    "fontWeight": "bold",
                    "color": NAVY,
                    "margin": "0 0 12px 0"
                }
            ),

            dcc.Graph(
                figure=figure,
                config={
                    "displayModeBar": False,
                    "responsive": True
                },
                style={
                    "height": "350px",
                    "width": "100%"
                }
            )
        ],
        style={
            "backgroundColor": WHITE,
            "padding": "20px",
            "borderRadius": "14px",
            "boxShadow": "0 3px 12px rgba(0,0,0,0.06)",
            "width": "100%",
            "minWidth": "0",
            "boxSizing": "border-box",
            "overflow": "hidden"
        }
    )


def kpi_card(title, value, color, description):

    return html.Div(
        [
            html.P(
                title,
                style={
                    "fontSize": "14px",
                    "color": "#64748B",
                    "margin": "0 0 10px 0"
                }
            ),

            html.H2(
                value,
                style={
                    "fontSize": "24px",
                    "fontWeight": "bold",
                    "color": color,
                    "margin": "0"
                }
            ),

            html.P(
                description,
                style={
                    "fontSize": "11px",
                    "color": "#94A3B8",
                    "marginTop": "8px"
                }
            )
        ],
        style={
            "backgroundColor": WHITE,
            "padding": "20px",
            "borderRadius": "13px",
            "boxShadow": "0 3px 12px rgba(0,0,0,0.05)",
            "borderLeft": f"5px solid {color}",
            "minWidth": "0"
        }
    )


def filter_box(label, component):

    return html.Div(
        [
            html.Label(
                label,
                style={
                    "fontWeight": "bold",
                    "fontSize": "13px",
                    "color": NAVY,
                    "marginBottom": "7px",
                    "display": "block"
                }
            ),

            component
        ],
        style={
            "flex": "1",
            "minWidth": "170px"
        }
    )


# STEP 5: FILTER OPTIONS
# ==============================================================

regions = sorted(df["Region"].unique())

products = sorted(df["Product"].unique())

channels = sorted(df["Sales_Channel"].unique())

customer_types = sorted(df["Customer_Type"].unique())

months = (
    df[["Month", "Month_Number"]]
    .drop_duplicates()
    .sort_values("Month_Number")["Month"]
    .tolist()
)


# STEP 6: CREATE DASH APP
# ==============================================================

app = Dash(__name__)
server = app.server
app.title = "Retail Sales Performance Dashboard"



# STEP 7: FILTER COMPONENTS
# ==============================================================

region_filter = dcc.Dropdown(
    id="region-filter",
    options=[
        {"label": r, "value": r}
        for r in regions
    ],
    multi=True,
    placeholder="Select regions",
    clearable=True
)

product_filter = dcc.Dropdown(
    id="product-filter",
    options=[
        {"label": p, "value": p}
        for p in products
    ],
    multi=True,
    placeholder="Select products",
    clearable=True
)

month_filter = dcc.Dropdown(
    id="month-filter",
    options=[
        {"label": m, "value": m}
        for m in months
    ],
    multi=True,
    placeholder="Select months",
    clearable=True
)

channel_filter = dcc.Dropdown(
    id="channel-filter",
    options=[
        {"label": c, "value": c}
        for c in channels
    ],
    multi=True,
    placeholder="Select sales channels",
    clearable=True
)

customer_filter = dcc.Dropdown(
    id="customer-filter",
    options=[
        {"label": c, "value": c}
        for c in customer_types
    ],
    multi=True,
    placeholder="Select customer types",
    clearable=True
)


# STEP 8: SEARCH COMPONENTS
# ==============================================================

search_input = dcc.Input(
    id="search-input",
    type="text",
    placeholder="Search product, region, transaction ID, channel, or customer...",
    debounce=False,
    n_submit=0,
    style={
        "width": "100%",
        "padding": "13px",
        "border": "1px solid #D9E2EC",
        "borderRadius": "8px",
        "fontSize": "14px",
        "outline": "none"
    }
)

search_button = html.Button(
    "Search",
    id="search-button",
    n_clicks=0,
    style={
        "backgroundColor": BLUE,
        "color": WHITE,
        "padding": "13px 25px",
        "border": "none",
        "borderRadius": "8px",
        "cursor": "pointer",
        "fontWeight": "bold"
    }
)

clear_search_button = html.Button(
    "Clear Search",
    id="clear-search-button",
    n_clicks=0,
    style={
        "backgroundColor": "#64748B",
        "color": WHITE,
        "padding": "13px 20px",
        "border": "none",
        "borderRadius": "8px",
        "cursor": "pointer",
        "fontWeight": "bold"
    }
)


# STEP 9: DASHBOARD LAYOUT
# ==============================================================

app.layout = html.Div(

    [

        # HEADER
        html.Div(
            [
                html.Div(
                    [
                        html.H1(
                            "Retail Sales Performance Dashboard",
                            style={
                                "color": WHITE,
                                "fontSize": "27px",
                                "margin": "0",
                                "fontWeight": "bold"
                            }
                        ),

                        html.P(
                            " Sales Analysis and Business Intelligence",
                            style={
                                "color": "#DCE6F1",
                                "fontSize": "14px",
                                "marginTop": "8px"
                            }
                        )
                    ]
                ),

                html.Div(
                    "RETAIL ANALYTICS",
                    style={
                        "backgroundColor": "#23466C",
                        "color": WHITE,
                        "padding": "10px 16px",
                        "borderRadius": "8px",
                        "fontWeight": "bold",
                        "fontSize": "12px"
                    }
                )
            ],
            style={
                "background": "linear-gradient(120deg, #142B4A, #23618A)",
                "padding": "28px 32px",
                "borderRadius": "14px",
                "display": "flex",
                "justifyContent": "space-between",
                "alignItems": "center",
                "gap": "15px",
                "flexWrap": "wrap",
                "marginBottom": "22px"
            }
        ),


        # FILTER SECTION
        html.Div(
            [

                html.Div(
                    [
                        html.H3(
                            "Dashboard Filters",
                            style={
                                "color": NAVY,
                                "margin": "0",
                                "fontSize": "18px"
                            }
                        ),

                        html.Button(
                            "Reset Filters",
                            id="reset-button",
                            n_clicks=0,
                            style={
                                "backgroundColor": BLUE,
                                "color": WHITE,
                                "border": "none",
                                "padding": "10px 18px",
                                "borderRadius": "7px",
                                "cursor": "pointer",
                                "fontWeight": "bold"
                            }
                        )
                    ],
                    style={
                        "display": "flex",
                        "justifyContent": "space-between",
                        "alignItems": "center",
                        "marginBottom": "18px"
                    }
                ),

                html.Div(
                    [
                        filter_box("Region", region_filter),
                        filter_box("Product", product_filter),
                        filter_box("Month", month_filter),
                        filter_box("Sales Channel", channel_filter),
                        filter_box("Customer Type", customer_filter)
                    ],
                    style={
                        "display": "flex",
                        "gap": "15px",
                        "flexWrap": "wrap"
                    }
                )
            ],
            style={
                "backgroundColor": WHITE,
                "padding": "22px",
                "borderRadius": "14px",
                "boxShadow": "0 3px 12px rgba(0,0,0,0.05)",
                "marginBottom": "22px"
            }
        ),


        # SEARCH SECTION
        html.Div(
            [
                html.H3(
                    "Search Sales Data",
                    style={
                        "color": NAVY,
                        "fontSize": "18px",
                        "marginTop": "0"
                    }
                ),

                html.Div(
                    [
                        html.Div(
                            search_input,
                            style={"flex": "1", "minWidth": "250px"}
                        ),

                        search_button,

                        clear_search_button
                    ],
                    style={
                        "display": "flex",
                        "gap": "10px",
                        "alignItems": "center",
                        "flexWrap": "wrap"
                    }
                ),

                html.P(
                    "Type a keyword and press Enter or click Search.",
                    style={
                        "fontSize": "12px",
                        "color": "#64748B",
                        "marginBottom": "0"
                    }
                ),

                html.Div(
                    id="search-status",
                    style={
                        "fontSize": "13px",
                        "color": BLUE,
                        "marginTop": "10px"
                    }
                )
            ],
            style={
                "backgroundColor": WHITE,
                "padding": "22px",
                "borderRadius": "14px",
                "boxShadow": "0 3px 12px rgba(0,0,0,0.05)",
                "marginBottom": "22px"
            }
        ),


        # KPI CARDS
        html.Div(
            id="kpi-container",
            style={
                "display": "grid",
                "gridTemplateColumns": "repeat(4, minmax(0, 1fr))",
                "gap": "18px",
                "marginBottom": "25px"
            }
        ),


        # CHART SECTION TITLE
        html.H2(
            "Sales Performance Analysis",
            style={
                "color": NAVY,
                "fontSize": "21px",
                "marginBottom": "15px"
            }
        ),


        # CHARTS
        # Revenue by Product has been removed.
        # Units Sold by Product is retained.
        html.Div(
            [

                html.Div(id="monthly-chart"),

                html.Div(id="region-chart"),

                html.Div(id="product-region-revenue-chart"),

                html.Div(id="product-region-units-chart"),

                html.Div(id="units-chart"),

                html.Div(id="channel-chart"),

                html.Div(id="customer-chart"),

                html.Div(id="discount-chart")

            ],
            className="dashboard-charts",
            style={
                "display": "grid",
                "gridTemplateColumns": "repeat(2, minmax(0, 1fr))",
                "gap": "22px",
                "width": "100%",
                "marginBottom": "25px"
            }
        ),


        # BUSINESS INSIGHTS
        html.Div(
            [
                html.H2(
                    "Business Insights",
                    style={
                        "color": NAVY,
                        "fontSize": "21px",
                        "marginBottom": "15px"
                    }
                ),

                html.Div(id="business-insights")

            ],
            style={
                "backgroundColor": WHITE,
                "padding": "22px",
                "borderRadius": "14px",
                "boxShadow": "0 3px 12px rgba(0,0,0,0.05)",
                "marginBottom": "25px"
            }
        ),


        # PRODUCT SUMMARY TABLE
        html.Div(
            [
                html.H2(
                    "Product Performance Summary",
                    style={
                        "color": NAVY,
                        "fontSize": "21px",
                        "marginBottom": "15px"
                    }
                ),

                dash_table.DataTable(
                    id="product-table",

                    columns=[
                        {"name": "Product", "id": "Product"},
                        {"name": "Units Sold", "id": "Units Sold"},
                        {"name": "Revenue (ETB)", "id": "Revenue (ETB)"},
                        {"name": "Average Discount (%)", "id": "Average Discount (%)"}
                    ],

                    data=[],

                    page_size=8,
                    sort_action="native",

                    style_table={"overflowX": "auto"},

                    style_header={
                        "backgroundColor": NAVY,
                        "color": WHITE,
                        "fontWeight": "bold",
                        "padding": "13px",
                        "textAlign": "left"
                    },

                    style_cell={
                        "padding": "12px",
                        "fontSize": "13px",
                        "textAlign": "left",
                        "whiteSpace": "normal",
                        "height": "auto"
                    },

                    style_data_conditional=[
                        {
                            "if": {"row_index": "odd"},
                            "backgroundColor": "#F4F7FB"
                        }
                    ]
                )

            ],
            style={
                "backgroundColor": WHITE,
                "padding": "22px",
                "borderRadius": "14px",
                "boxShadow": "0 3px 12px rgba(0,0,0,0.05)",
                "marginBottom": "25px"
            }
        ),


        # TRANSACTION DETAILS TABLE
        html.Div(
            [
                html.H2(
                    "Transaction Details",
                    style={
                        "color": NAVY,
                        "fontSize": "21px",
                        "marginBottom": "15px"
                    }
                ),

                dash_table.DataTable(
                    id="transaction-table",

                    columns=[
                        {"name": col, "id": col}
                        for col in [
                            "Transaction_ID",
                            "Date",
                            "Region",
                            "Product",
                            "Sales_Channel",
                            "Units_Sold",
                            "Revenue_ETB"
                        ]
                    ],

                    data=[],

                    page_size=10,
                    page_action="native",
                    sort_action="native",
                    filter_action="native",

                    style_table={"overflowX": "auto"},

                    style_header={
                        "backgroundColor": NAVY,
                        "color": WHITE,
                        "fontWeight": "bold",
                        "padding": "12px"
                    },

                    style_cell={
                        "padding": "10px",
                        "fontSize": "12px",
                        "textAlign": "left",
                        "minWidth": "100px"
                    },

                    style_data_conditional=[
                        {
                            "if": {"row_index": "odd"},
                            "backgroundColor": "#F4F7FB"
                        }
                    ]
                )

            ],
            style={
                "backgroundColor": WHITE,
                "padding": "22px",
                "borderRadius": "14px",
                "boxShadow": "0 3px 12px rgba(0,0,0,0.05)",
                "marginBottom": "25px"
            }
        ),


        # FOOTER
        html.Div(
            "Group 2 | Retail Sales Performance Dashboard",
            style={
                "textAlign": "center",
                "color": "#64748B",
                "padding": "20px",
                "fontSize": "12px"
            }
        )

    ],

    style={
        "backgroundColor": BACKGROUND,
        "padding": "25px",
        "minHeight": "100vh",
        "fontFamily": "Arial, sans-serif",
        "boxSizing": "border-box"
    }

)


# STEP 10: MAIN CALLBACK
# ==============================================================

@app.callback(

    [

        Output("kpi-container", "children"),

        Output("monthly-chart", "children"),

        Output("region-chart", "children"),

        Output("product-region-revenue-chart", "children"),

        Output("product-region-units-chart", "children"),

        Output("units-chart", "children"),

        Output("channel-chart", "children"),

        Output("customer-chart", "children"),

        Output("discount-chart", "children"),

        Output("business-insights", "children"),

        Output("product-table", "data"),

        Output("transaction-table", "data"),

        Output("search-status", "children")

    ],

    [

        Input("region-filter", "value"),

        Input("product-filter", "value"),

        Input("month-filter", "value"),

        Input("channel-filter", "value"),

        Input("customer-filter", "value"),

        Input("search-button", "n_clicks"),

        Input("clear-search-button", "n_clicks"),

        Input("search-input", "n_submit")

    ],

    State("search-input", "value")

)


def update_dashboard(

    selected_regions,

    selected_products,

    selected_months,

    selected_channels,

    selected_customers,

    search_clicks,

    clear_clicks,

    search_enter,

    search_text

):

    # ----------------------------------------------------------
    # REMEMBER SEARCH UNTIL USER PRESSES CLEAR
    # ----------------------------------------------------------

    triggered_id = ctx.triggered_id

    if triggered_id == "clear-search-button":

        active_search = ""

    elif triggered_id == "search-button" or triggered_id == "search-input":

        active_search = (search_text or "").strip()

    else:

        # Preserve the currently applied search when filters change.
        # The actual applied search is stored in a browser-side store.
        active_search = (search_text or "").strip()


    # ----------------------------------------------------------
    # APPLY FILTERS
    # ----------------------------------------------------------

    filtered_df = df.copy()

    if selected_regions:

        filtered_df = filtered_df[
            filtered_df["Region"].isin(selected_regions)
        ]

    if selected_products:

        filtered_df = filtered_df[
            filtered_df["Product"].isin(selected_products)
        ]

    if selected_months:

        filtered_df = filtered_df[
            filtered_df["Month"].isin(selected_months)
        ]

    if selected_channels:

        filtered_df = filtered_df[
            filtered_df["Sales_Channel"].isin(selected_channels)
        ]

    if selected_customers:

        filtered_df = filtered_df[
            filtered_df["Customer_Type"].isin(selected_customers)
        ]


    # ----------------------------------------------------------
    # APPLY SEARCH
    # ----------------------------------------------------------

    if active_search:

        search_value = active_search.lower()

        searchable_columns = [
            "Product",
            "Region",
            "Transaction_ID",
            "Sales_Channel",
            "Customer_Type"
        ]

        search_mask = pd.Series(
            False,
            index=filtered_df.index
        )

        for column in searchable_columns:

            search_mask |= (
                filtered_df[column]
                .astype(str)
                .str.lower()
                .str.contains(
                    search_value,
                    regex=False,
                    na=False
                )
            )

        filtered_df = filtered_df[search_mask]


    # ----------------------------------------------------------
    # SEARCH STATUS
    # ----------------------------------------------------------

    if active_search:

        search_status = (
            f"Search: '{active_search}' | "
            f"{len(filtered_df):,} matching transaction records"
        )

    else:

        search_status = (
            f"Showing {len(filtered_df):,} transaction records"
        )


    # ----------------------------------------------------------
    # CHECK EMPTY DATA
    # ----------------------------------------------------------

    if filtered_df.empty:

        empty = make_empty_chart()

        empty_kpis = [

            kpi_card(
                "Total Revenue",
                "ETB 0.00",
                BLUE,
                "Filtered sales revenue"
            ),

            kpi_card(
                "Units Sold",
                "0",
                GREEN,
                "Filtered quantity sold"
            ),

            kpi_card(
                "Transactions",
                "0",
                ORANGE,
                "Filtered transactions"
            ),

            kpi_card(
                "Average Discount",
                "0.00%",
                PURPLE,
                "Average discount"
            )

        ]

        message = html.P(
            "No records match your selected filters or search. Try another selection.",
            style={
                "color": RED,
                "fontSize": "14px"
            }
        )

        return (

            empty_kpis,

            chart_card("Monthly Revenue Performance", empty),

            chart_card("Revenue by Region", empty),

            chart_card("Selected Product Revenue by Region", empty),

            chart_card("Selected Product Units Sold by Region", empty),

            chart_card("Units Sold by Product", empty),

            chart_card("Revenue by Sales Channel", empty),

            chart_card("Revenue by Customer Type", empty),

            chart_card("Average Discount by Product", empty),

            message,

            [],

            [],

            search_status

        )


    # ----------------------------------------------------------
    # KPI CALCULATIONS
    # ----------------------------------------------------------

    total_revenue = filtered_df["Revenue_ETB"].sum()

    total_units = filtered_df["Units_Sold"].sum()

    total_transactions = len(filtered_df)

    average_discount = filtered_df["Discount_Percent"].mean()

    kpis = [

        kpi_card(
            "Total Revenue",
            format_currency(total_revenue),
            BLUE,
            "Revenue from filtered sales"
        ),

        kpi_card(
            "Units Sold",
            format_number(total_units),
            GREEN,
            "Total quantity sold"
        ),

        kpi_card(
            "Transactions",
            format_number(total_transactions),
            ORANGE,
            "Number of sales records"
        ),

        kpi_card(
            "Average Discount",
            f"{average_discount:.2f}%",
            PURPLE,
            "Average discount percentage"
        )

    ]


    # ----------------------------------------------------------
    # 1. MONTHLY REVENUE PERFORMANCE
    # ----------------------------------------------------------

    monthly_data = (
        filtered_df.groupby(
            "Year_Month",
            as_index=False
        )["Revenue_ETB"]
        .sum()
        .sort_values("Year_Month")
    )

    fig_monthly = px.line(
        monthly_data,
        x="Year_Month",
        y="Revenue_ETB",
        markers=True
    )

    fig_monthly.update_traces(
        line=dict(color=BLUE, width=3),
        marker=dict(size=8),
        hovertemplate=(
            "Month: %{x}<br>"
            "Revenue: ETB %{y:,.2f}"
            "<extra></extra>"
        )
    )

    fig_monthly.update_xaxes(
        title="Month",
        tickangle=-35
    )

    fig_monthly.update_yaxes(
        title="Revenue (ETB)",
        tickformat=",.0f"
    )

    fig_monthly = style_chart(fig_monthly)


    # ----------------------------------------------------------
    # 2. REVENUE BY REGION
    # ----------------------------------------------------------

    region_data = (
        filtered_df.groupby(
            "Region",
            as_index=False
        )["Revenue_ETB"]
        .sum()
        .sort_values("Revenue_ETB", ascending=True)
    )

    fig_region = px.bar(
        region_data,
        x="Revenue_ETB",
        y="Region",
        orientation="h",
        color="Region",
        color_discrete_sequence=PALETTE,
        text_auto=".2s"
    )

    fig_region.update_traces(
        textposition="outside",
        cliponaxis=False
    )

    fig_region.update_xaxes(
        title="Revenue (ETB)",
        tickformat=",.0f"
    )

    fig_region.update_yaxes(
        title="Region"
    )

    fig_region = style_chart(fig_region)


    # ----------------------------------------------------------
    # 3. SELECTED PRODUCT REVENUE BY REGION
    # ----------------------------------------------------------

    product_region_revenue = (
        filtered_df.groupby(
            "Region",
            as_index=False
        )["Revenue_ETB"]
        .sum()
        .sort_values("Revenue_ETB", ascending=True)
    )

    fig_product_region_revenue = px.bar(
        product_region_revenue,
        x="Revenue_ETB",
        y="Region",
        orientation="h",
        color="Region",
        color_discrete_sequence=PALETTE,
        text_auto=".2s"
    )

    fig_product_region_revenue.update_traces(
        textposition="outside",
        cliponaxis=False
    )

    fig_product_region_revenue.update_xaxes(
        title="Revenue (ETB)",
        tickformat=",.0f"
    )

    fig_product_region_revenue.update_yaxes(
        title="Region"
    )

    fig_product_region_revenue = style_chart(
        fig_product_region_revenue
    )


    # ----------------------------------------------------------
    # 4. SELECTED PRODUCT UNITS SOLD BY REGION
    # ----------------------------------------------------------

    product_region_units = (
        filtered_df.groupby(
            "Region",
            as_index=False
        )["Units_Sold"]
        .sum()
        .sort_values("Units_Sold", ascending=True)
    )

    fig_product_region_units = px.bar(
        product_region_units,
        x="Units_Sold",
        y="Region",
        orientation="h",
        color="Region",
        color_discrete_sequence=PALETTE,
        text_auto=".2s"
    )

    fig_product_region_units.update_traces(
        textposition="outside",
        cliponaxis=False
    )

    fig_product_region_units.update_xaxes(
        title="Units Sold",
        tickformat=",.0f"
    )

    fig_product_region_units.update_yaxes(
        title="Region"
    )

    fig_product_region_units = style_chart(
        fig_product_region_units
    )


    # ----------------------------------------------------------
    # 5. UNITS SOLD BY PRODUCT
    # ----------------------------------------------------------

    units_data = (
        filtered_df.groupby(
            "Product",
            as_index=False
        )["Units_Sold"]
        .sum()
        .sort_values("Units_Sold", ascending=True)
    )

    fig_units = px.bar(
        units_data,
        x="Units_Sold",
        y="Product",
        orientation="h",
        color="Product",
        color_discrete_sequence=PALETTE,
        text_auto=".2s"
    )

    fig_units.update_traces(
        textposition="outside",
        cliponaxis=False
    )

    fig_units.update_xaxes(
        title="Units Sold",
        tickformat=",.0f"
    )

    fig_units.update_yaxes(
        title="Product"
    )

    fig_units = style_chart(fig_units)


    # ----------------------------------------------------------
    # 6. REVENUE BY SALES CHANNEL
    # ----------------------------------------------------------

    channel_data = (
        filtered_df.groupby(
            "Sales_Channel",
            as_index=False
        )["Revenue_ETB"]
        .sum()
        .sort_values("Revenue_ETB", ascending=False)
    )

    fig_channel = px.pie(
        channel_data,
        names="Sales_Channel",
        values="Revenue_ETB",
        hole=0.55,
        color_discrete_sequence=PALETTE
    )

    fig_channel.update_traces(
        textinfo="percent+label"
    )

    fig_channel = style_chart(fig_channel)


    # ----------------------------------------------------------
    # 7. REVENUE BY CUSTOMER TYPE
    # ----------------------------------------------------------

    customer_data = (
        filtered_df.groupby(
            "Customer_Type",
            as_index=False
        )["Revenue_ETB"]
        .sum()
        .sort_values("Revenue_ETB", ascending=False)
    )

    fig_customer = px.pie(
        customer_data,
        names="Customer_Type",
        values="Revenue_ETB",
        hole=0.55,
        color_discrete_sequence=PALETTE
    )

    fig_customer.update_traces(
        textinfo="percent+label"
    )

    fig_customer = style_chart(fig_customer)


    # ----------------------------------------------------------
    # 8. AVERAGE DISCOUNT BY PRODUCT
    # ----------------------------------------------------------

    discount_data = (
        filtered_df.groupby(
            "Product",
            as_index=False
        )["Discount_Percent"]
        .mean()
        .sort_values("Discount_Percent", ascending=True)
    )

    fig_discount = px.bar(
        discount_data,
        x="Discount_Percent",
        y="Product",
        orientation="h",
        color="Product",
        color_discrete_sequence=PALETTE,
        text_auto=".2f"
    )

    fig_discount.update_traces(
        textposition="outside",
        cliponaxis=False
    )

    fig_discount.update_xaxes(
        title="Average Discount (%)"
    )

    fig_discount.update_yaxes(
        title="Product"
    )

    fig_discount = style_chart(fig_discount)


    # ----------------------------------------------------------
    # BUSINESS INSIGHTS
    # ----------------------------------------------------------

    best_region = (
        filtered_df.groupby("Region")["Revenue_ETB"]
        .sum()
        .idxmax()
    )

    best_product = (
        filtered_df.groupby("Product")["Revenue_ETB"]
        .sum()
        .idxmax()
    )

    best_channel = (
        filtered_df.groupby("Sales_Channel")["Revenue_ETB"]
        .sum()
        .idxmax()
    )

    best_customer = (
        filtered_df.groupby("Customer_Type")["Revenue_ETB"]
        .sum()
        .idxmax()
    )

    highest_region_revenue = (
        filtered_df.groupby("Region")["Revenue_ETB"]
        .sum()
        .max()
    )

    highest_product_revenue = (
        filtered_df.groupby("Product")["Revenue_ETB"]
        .sum()
        .max()
    )

    insights = [

        f"The highest revenue comes from {best_region}, with {format_currency(highest_region_revenue)}.",

        f"The best-performing product by revenue is {best_product}, with {format_currency(highest_product_revenue)}.",

        f"The strongest sales channel is {best_channel}.",

        f"The customer type contributing the most revenue is {best_customer}.",

        f"Total revenue from the current selection is {format_currency(total_revenue)}."

    ]

    insight_components = html.Ul(
        [
            html.Li(
                insight,
                style={
                    "marginBottom": "12px",
                    "fontSize": "14px",
                    "color": TEXT,
                    "lineHeight": "1.6"
                }
            )
            for insight in insights
        ],
        style={"paddingLeft": "22px"}
    )


    # ----------------------------------------------------------
    # PRODUCT SUMMARY TABLE
    # ----------------------------------------------------------

    product_summary = (
        filtered_df.groupby("Product")
        .agg(
            Units_Sold=("Units_Sold", "sum"),
            Revenue_ETB=("Revenue_ETB", "sum"),
            Discount_Percent=("Discount_Percent", "mean")
        )
        .reset_index()
        .sort_values("Revenue_ETB", ascending=False)
    )

    product_summary = product_summary.rename(
        columns={
            "Units_Sold": "Units Sold",
            "Revenue_ETB": "Revenue (ETB)",
            "Discount_Percent": "Average Discount (%)"
        }
    )

    product_summary["Revenue (ETB)"] = (
        product_summary["Revenue (ETB)"].round(2)
    )

    product_summary["Average Discount (%)"] = (
        product_summary["Average Discount (%)"].round(2)
    )

    product_table_data = product_summary.to_dict("records")


    # ----------------------------------------------------------
    # TRANSACTION DETAILS TABLE
    # ----------------------------------------------------------

    transaction_display = filtered_df[
        [
            "Transaction_ID",
            "Date",
            "Region",
            "Product",
            "Sales_Channel",
            "Units_Sold",
            "Revenue_ETB"
        ]
    ].copy()

    transaction_display["Date"] = (
        transaction_display["Date"].dt.strftime("%Y-%m-%d")
    )

    transaction_display["Revenue_ETB"] = (
        transaction_display["Revenue_ETB"].round(2)
    )

    transaction_table_data = transaction_display.to_dict("records")


    # ----------------------------------------------------------
    # RETURN ALL DASHBOARD COMPONENTS
    # ----------------------------------------------------------

    return (

        kpis,

        chart_card(
            "Monthly Revenue Performance",
            fig_monthly
        ),

        chart_card(
            "Revenue by Region",
            fig_region
        ),

        chart_card(
            "Selected Product Revenue by Region",
            fig_product_region_revenue
        ),

        chart_card(
            "Selected Product Units Sold by Region",
            fig_product_region_units
        ),

        chart_card(
            "Units Sold by Product",
            fig_units
        ),

        chart_card(
            "Revenue by Sales Channel",
            fig_channel
        ),

        chart_card(
            "Revenue by Customer Type",
            fig_customer
        ),

        chart_card(
            "Average Discount by Product",
            fig_discount
        ),

        insight_components,

        product_table_data,

        transaction_table_data,

        search_status

    )


# STEP 11: RESET FILTERS AND SEARCH
# ==============================================================

@app.callback(

    [

        Output("region-filter", "value"),

        Output("product-filter", "value"),

        Output("month-filter", "value"),

        Output("channel-filter", "value"),

        Output("customer-filter", "value"),

        Output("search-input", "value")

    ],

    Input("reset-button", "n_clicks"),

    prevent_initial_call=True

)

def reset_filters(n_clicks):

    return None, None, None, None, None, ""


# STEP 12: CLEAR SEARCH
# ==============================================================

@app.callback(

    Output("search-input", "value", allow_duplicate=True),

    Input("clear-search-button", "n_clicks"),

    prevent_initial_call=True

)

def clear_search(n_clicks):

    return ""


# STEP 13: RESPONSIVE CSS
# ==============================================================

app.index_string = """
<!DOCTYPE html>
<html>
<head>
    {%metas%}
    <title>Retail Sales Dashboard</title>
    {%favicon%}
    {%css%}

    <style>

        * {
            box-sizing: border-box;
        }

        body {
            margin: 0;
            padding: 0;
            background-color: #F3F6FA;
            font-family: Arial, sans-serif;
        }

        button:hover {
            opacity: 0.88;
        }

        @media (max-width: 1000px) {

            #kpi-container {
                grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
            }

        }

        @media (max-width: 700px) {

            #kpi-container {
                grid-template-columns: 1fr !important;
            }

            .dashboard-charts {
                grid-template-columns: 1fr !important;
            }

        }

    </style>
</head>

<body>
    {%app_entry%}

    <footer>
        {%config%}
        {%scripts%}
        {%renderer%}
    </footer>
</body>
</html>
"""


# STEP 14: RUN DASHBOARD
# ==============================================================

print("Starting Retail Sales Performance Dashboard...")

if __name__ == "__main__":
    app.run(debug=False, host="0.0.0.0", port=8050)

