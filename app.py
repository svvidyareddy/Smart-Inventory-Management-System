
import streamlit as st
import pandas as pd
import plotly.express as px
from io import BytesIO

from database import (
    get_connection,
    create_tables,
    add_sample_products
)

from forecast import forecast_demand


# ==========================================
# PAGE CONFIGURATION
# ==========================================

st.set_page_config(
    page_title="Smart Inventory Management",
    page_icon="📦",
    layout="wide"
)


# ==========================================
# CUSTOM DESIGN AND COLOURS
# ==========================================

st.markdown("""
<style>

    .stApp {
        background-color: #F4F8FC;
        color: #1B2A3D;
    }

    [data-testid="stSidebar"] {
        background-color: #163A5F;
    }

    [data-testid="stSidebar"] * {
        color: white;
    }

    h2, h3 {
        color: #163A5F;
    }

    .dashboard-header {
        background: linear-gradient(
            120deg,
            #163A5F,
            #2878B5
        );
        padding: 28px;
        border-radius: 14px;
        margin-bottom: 25px;
        color: white;
        box-shadow: 0 4px 12px rgba(22, 58, 95, 0.15);
    }

    .dashboard-header h1 {
        color: white;
        font-size: 32px;
        margin: 0;
        padding: 0;
    }

    .dashboard-header p {
        color: #EAF3FA;
        margin-top: 8px;
        margin-bottom: 0;
        font-size: 15px;
    }

    .metric-card {
        background-color: white;
        padding: 20px;
        border-radius: 12px;
        border: 1px solid #DCE8F3;
        border-left: 5px solid #2878B5;
        box-shadow: 0 3px 10px rgba(22, 58, 95, 0.06);
        min-height: 125px;
    }

    .metric-icon {
        font-size: 25px;
        margin-bottom: 8px;
    }

    .metric-label {
        color: #64748B;
        font-size: 14px;
    }

    .metric-value {
        color: #163A5F;
        font-size: 30px;
        font-weight: 700;
        margin-top: 5px;
    }

    .stButton button,
    .stFormSubmitButton button {
        background-color: #2878B5;
        color: white;
        border-radius: 8px;
        border: none;
    }

    .stButton button:hover,
    .stFormSubmitButton button:hover {
        background-color: #163A5F;
        color: white;
    }

</style>
""", unsafe_allow_html=True)


# ==========================================
# DATABASE INITIALIZATION
# ==========================================

create_tables()
add_sample_products()


# ==========================================
# FETCH INVENTORY
# ==========================================

def get_products():

    conn = get_connection()

    df = pd.read_sql_query(
        "SELECT * FROM products",
        conn
    )

    conn.close()

    return df


# ==========================================
# EXCEL TEMPLATE
# ==========================================

def create_excel_template():

    columns = [
        "name",
        "category",
        "stock",
        "price",
        "min_stock"
    ]

    template = pd.DataFrame(columns=columns)

    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl"
    ) as writer:

        template.to_excel(
            writer,
            index=False,
            sheet_name="Products"
        )

    return output.getvalue()


# ==========================================
# EXCEL VALIDATION AND IMPORT
# ==========================================

def import_excel(file):

    df = pd.read_excel(file)

    # Clean column names
    df.columns = [
        str(column).strip().lower()
        for column in df.columns
    ]

    required_columns = [
        "name",
        "category",
        "stock",
        "price",
        "min_stock"
    ]

    missing_columns = [
        column
        for column in required_columns
        if column not in df.columns
    ]

    if missing_columns:

        return False, (
            "Missing columns: "
            + ", ".join(missing_columns)
        )

    df = df[required_columns].copy()

    if df.empty:

        return False, "The Excel file contains no products."

    # Check empty product names and categories

    df["name"] = df["name"].fillna("").astype(str).str.strip()

    df["category"] = (
        df["category"].fillna("").astype(str).str.strip()
    )

    errors = []

    for index, row in df.iterrows():

        excel_row = index + 2

        if not row["name"]:
            errors.append(
                f"Row {excel_row}: Product name is missing."
            )

        if not row["category"]:
            errors.append(
                f"Row {excel_row}: Category is missing."
            )

    # Check numeric columns

    numeric_columns = [
        "stock",
        "price",
        "min_stock"
    ]

    for column in numeric_columns:

        df[column] = pd.to_numeric(
            df[column],
            errors="coerce"
        )

        invalid_rows = df[df[column].isna()]

        for index in invalid_rows.index:

            errors.append(
                f"Row {index + 2}: Invalid value in {column}."
            )

    # Check non-negative values

    for column in numeric_columns:

        for index, value in df[column].items():

            if pd.notna(value) and value < 0:

                errors.append(
                    f"Row {index + 2}: {column} cannot be negative."
                )

    # Stock and minimum stock must be whole numbers

    for column in ["stock", "min_stock"]:

        for index, value in df[column].items():

            if pd.notna(value) and value % 1 != 0:

                errors.append(
                    f"Row {index + 2}: {column} must be a whole number."
                )

    # Check duplicate products inside Excel

    duplicate_mask = df["name"].str.casefold().duplicated(
        keep=False
    )

    for index in df[duplicate_mask].index:

        errors.append(
            f"Row {index + 2}: Duplicate product name in Excel file."
        )

    # Check products already present in database

    conn = get_connection()

    existing_names = conn.execute(
        "SELECT name FROM products"
    ).fetchall()

    conn.close()

    existing_names = {
        str(row[0]).strip().casefold()
        for row in existing_names
    }

    for index, name in df["name"].items():

        if name.casefold() in existing_names:

            errors.append(
                f"Row {index + 2}: '{name}' already exists in inventory."
            )

    # Reject the entire file if errors are found

    if errors:

        return False, errors

    # Prepare product records

    products_to_add = []

    for _, row in df.iterrows():

        products_to_add.append(
            (
                row["name"],
                row["category"],
                int(row["stock"]),
                float(row["price"]),
                int(row["min_stock"])
            )
        )

    # Save all products into database

    conn = get_connection()

    try:

        conn.executemany(
            """
            INSERT INTO products
            (name, category, stock, price, min_stock)
            VALUES (?, ?, ?, ?, ?)
            """,
            products_to_add
        )

        conn.commit()

    except Exception as error:

        conn.rollback()
        conn.close()

        return False, f"Database error: {error}"

    conn.close()

    return True, len(products_to_add)


# ==========================================
# PROJECT HEADER
# ==========================================

st.markdown("""
<div class="dashboard-header">
    <h1>📦 Smart Inventory Management System</h1>
    <p>New Prakash Home Appliances | Smart Business Dashboard</p>
</div>
""", unsafe_allow_html=True)


products = get_products()


# ==========================================
# NAVIGATION
# ==========================================

menu = st.sidebar.radio(
    "Navigation",
    [
        "Dashboard",
        "Inventory",
        "Record Sales",
        "Demand Forecast",
        "Sales Analytics",
        "Reports"
    ]
)


# ==========================================
# DASHBOARD
# ==========================================

if menu == "Dashboard":

    st.header("Business Overview")

    total_products = len(products)

    total_stock = int(products["stock"].sum())

    low_stock = len(
        products[
            products["stock"] <= products["min_stock"]
        ]
    )

    conn = get_connection()

    sales_count = conn.execute(
        "SELECT COUNT(*) FROM sales"
    ).fetchone()[0]

    conn.close()

    col1, col2, col3, col4 = st.columns(4)

    with col1:
        st.markdown(f"""
        <div class="metric-card">
            <div class="metric-icon">📦</div>
            <div class="metric-label">Total Products</div>
            <div class="metric-value">{total_products}</div>
        </div>
        """, unsafe_allow_html=True)

    with col2:
        st.markdown(f"""
        <div class="metric-card">
            <div class="metric-icon">🏬</div>
            <div class="metric-label">Total Stock</div>
            <div class="metric-value">{total_stock}</div>
        </div>
        """, unsafe_allow_html=True)

    with col3:
        st.markdown(f"""
        <div class="metric-card">
            <div class="metric-icon">⚠️</div>
            <div class="metric-label">Low Stock Items</div>
            <div class="metric-value">{low_stock}</div>
        </div>
        """, unsafe_allow_html=True)

    with col4:
        st.markdown(f"""
        <div class="metric-card">
            <div class="metric-icon">🛒</div>
            <div class="metric-label">Sales Records</div>
            <div class="metric-value">{sales_count}</div>
        </div>
        """, unsafe_allow_html=True)

    st.write("")

    st.subheader("📋 Current Inventory")

    st.dataframe(
        products,
        width="stretch",
        hide_index=True
    )

    st.subheader("📊 Stock Distribution")

    if not products.empty:

        fig = px.bar(
            products,
            x="name",
            y="stock",
            color="category",
            title="Available Stock by Product",
            color_discrete_sequence=[
                "#2878B5",
                "#163A5F",
                "#16A36A",
                "#E5A000",
                "#75B9E7"
            ]
        )

        fig.update_layout(
            plot_bgcolor="white",
            paper_bgcolor="white",
            font_color="#1B2A3D",
            title_font_color="#163A5F",
            xaxis_title="Product Name",
            yaxis_title="Available Units",
            margin=dict(
                l=20,
                r=20,
                t=60,
                b=20
            )
        )

        st.plotly_chart(
            fig,
            width="stretch"
        )

    st.subheader("⚠️ Low Stock Alerts")

    alerts = products[
        products["stock"] <= products["min_stock"]
    ]

    if alerts.empty:

        st.success(
            "All products have sufficient stock."
        )

    else:

        for _, item in alerts.iterrows():

            st.warning(
                f"{item['name']} - "
                f"Only {item['stock']} units available!"
            )


# ==========================================
# INVENTORY MANAGEMENT
# ==========================================

elif menu == "Inventory":

    st.header("📦 Inventory Management")

    # MANUAL PRODUCT ENTRY

    st.subheader("Add New Product")

    with st.form("add_product_form"):

        name = st.text_input("Product Name")

        category = st.text_input("Category")

        stock = st.number_input(
            "Initial Stock",
            min_value=0
        )

        price = st.number_input(
            "Price (₹)",
            min_value=0.0
        )

        min_stock = st.number_input(
            "Minimum Stock Level",
            min_value=0
        )

        submitted = st.form_submit_button(
            "Add Product"
        )

        if submitted:

            if name.strip() and category.strip():

                conn = get_connection()

                existing = conn.execute(
                    "SELECT COUNT(*) FROM products WHERE LOWER(name) = LOWER(?)",
                    (name.strip(),)
                ).fetchone()[0]

                if existing:

                    st.error(
                        "This product already exists in inventory."
                    )

                else:

                    conn.execute(
                        """
                        INSERT INTO products
                        (name, category, stock, price, min_stock)
                        VALUES (?, ?, ?, ?, ?)
                        """,
                        (
                            name.strip(),
                            category.strip(),
                            stock,
                            price,
                            min_stock
                        )
                    )

                    conn.commit()

                    st.success(
                        "Product added successfully!"
                    )

                    st.rerun()

                conn.close()

            else:

                st.error(
                    "Please enter product name and category."
                )

    # EXCEL BULK UPLOAD

    st.divider()

    st.subheader("📊 Bulk Upload Products Using Excel")

    st.write(
        "Upload an Excel file to add multiple products "
        "to the inventory at once."
    )

    st.info(
        "Required columns: name, category, stock, price, min_stock. "
        "Product names must be unique."
    )

    st.download_button(
        label="⬇️ Download Excel Template",
        data=create_excel_template(),
        file_name="inventory_template.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

    uploaded_file = st.file_uploader(
        "Choose an Excel file",
        type=["xlsx"]
    )

    if uploaded_file is not None:

        if st.button("Upload and Add Products"):

            try:

                success, result = import_excel(uploaded_file)

                if success:

                    st.success(
                        f"Successfully added {result} products to inventory!"
                    )

                    st.rerun()

                else:

                    st.error(
                        "Excel upload failed. Please correct these issues:"
                    )

                    if isinstance(result, list):

                        for error in result:
                            st.write(f"• {error}")

                    else:

                        st.write(result)

            except Exception as error:

                st.error(
                    f"Unable to read Excel file: {error}"
                )

    # EDIT EXISTING PRODUCT

    st.divider()
    st.subheader("✏️ Edit Existing Product")

    products = get_products()

    if products.empty:
        st.info("No products available to edit.")
    else:
        edit_product_name = st.selectbox(
            "Choose a product to edit",
            products["name"].tolist(),
            key="edit_product_select"
        )

        edit_product = products[
            products["name"] == edit_product_name
        ].iloc[0]

        with st.form("edit_product_form"):
            updated_name = st.text_input(
                "Product Name",
                value=str(edit_product["name"])
            )
            updated_category = st.text_input(
                "Category",
                value=str(edit_product["category"] or "")
            )
            updated_stock = st.number_input(
                "Stock",
                min_value=0,
                value=int(edit_product["stock"]),
                step=1
            )
            updated_price = st.number_input(
                "Price (₹)",
                min_value=0.0,
                value=float(edit_product["price"]),
                step=100.0
            )
            updated_min_stock = st.number_input(
                "Minimum Stock Level",
                min_value=0,
                value=int(edit_product["min_stock"]),
                step=1
            )

            update_submitted = st.form_submit_button("Save Changes")

            if update_submitted:
                if not updated_name.strip() or not updated_category.strip():
                    st.error("Product name and category cannot be empty.")
                else:
                    conn = get_connection()
                    duplicate = conn.execute(
                        """
                        SELECT COUNT(*) FROM products
                        WHERE LOWER(name) = LOWER(?) AND id != ?
                        """,
                        (updated_name.strip(), int(edit_product["id"]))
                    ).fetchone()[0]

                    if duplicate:
                        st.error("Another product already has this name.")
                    else:
                        conn.execute(
                            """
                            UPDATE products
                            SET name = ?, category = ?, stock = ?,
                                price = ?, min_stock = ?
                            WHERE id = ?
                            """,
                            (
                                updated_name.strip(),
                                updated_category.strip(),
                                int(updated_stock),
                                float(updated_price),
                                int(updated_min_stock),
                                int(edit_product["id"])
                            )
                        )
                        conn.commit()
                        st.success("Product updated successfully!")
                        st.rerun()

                    conn.close()

    # DELETE PRODUCT

    st.divider()
    st.subheader("🗑️ Delete Product")

    products = get_products()

    if products.empty:
        st.info("No products available to delete.")
    else:
        delete_product_name = st.selectbox(
            "Choose a product to delete",
            products["name"].tolist(),
            key="delete_product_select"
        )
        delete_product = products[
            products["name"] == delete_product_name
        ].iloc[0]

        confirm_delete = st.checkbox(
            f"I confirm that I want to delete {delete_product_name}.",
            key=f"confirm_delete_{int(delete_product['id'])}"
        )

        if st.button("Delete Selected Product", type="primary"):
            if not confirm_delete:
                st.warning("Please confirm before deleting the product.")
            else:
                conn = get_connection()
                linked_sales = conn.execute(
                    "SELECT COUNT(*) FROM sales WHERE product_id = ?",
                    (int(delete_product["id"]),)
                ).fetchone()[0]

                if linked_sales > 0:
                    st.error(
                        "This product has sales history and cannot be deleted. "
                        "This protects your existing sales records."
                    )
                    conn.close()
                else:
                    conn.execute(
                        "DELETE FROM products WHERE id = ?",
                        (int(delete_product["id"]),)
                    )
                    conn.commit()
                    conn.close()
                    st.success("Product deleted successfully!")
                    st.rerun()

    # AVAILABLE PRODUCTS WITH SEARCH AND CATEGORY FILTER

    st.divider()
    st.subheader("Available Products")

    products = get_products()

    search_text = st.text_input(
        "🔎 Search product by name",
        key="inventory_search"
    )

    categories = ["All Categories"] + sorted(
        products["category"].dropna().astype(str).unique().tolist()
    ) if not products.empty else ["All Categories"]

    selected_category = st.selectbox(
        "Filter by category",
        categories,
        key="inventory_category_filter"
    )

    filtered_products = products.copy()

    if search_text.strip():
        filtered_products = filtered_products[
            filtered_products["name"].str.contains(
                search_text.strip(),
                case=False,
                na=False
            )
        ]

    if selected_category != "All Categories":
        filtered_products = filtered_products[
            filtered_products["category"] == selected_category
        ]

    st.dataframe(
        filtered_products,
        width="stretch",
        hide_index=True
    )

    st.caption(
        f"Showing {len(filtered_products)} of {len(products)} products."
    )


# ==========================================
# RECORD SALES
# ==========================================

elif menu == "Record Sales":

    st.header("🛒 Sales Management")

    if products.empty:

        st.info(
            "Add products before recording sales."
        )

    else:

        product_names = products["name"].tolist()

        with st.form("sales_form"):

            selected_product = st.selectbox(
                "Select Product",
                product_names
            )

            quantity = st.number_input(
                "Quantity Sold",
                min_value=1,
                step=1
            )

            sale_date = st.date_input(
                "Sale Date"
            )

            submitted = st.form_submit_button(
                "Record Sale"
            )

            if submitted:

                product = products[
                    products["name"] == selected_product
                ].iloc[0]

                if quantity <= product["stock"]:

                    conn = get_connection()

                    conn.execute(
                        """
                        INSERT INTO sales
                        (product_id, quantity, sale_date)
                        VALUES (?, ?, ?)
                        """,
                        (
                            int(product["id"]),
                            int(quantity),
                            sale_date.isoformat()
                        )
                    )

                    conn.execute(
                        """
                        UPDATE products
                        SET stock = stock - ?
                        WHERE id = ?
                        """,
                        (
                            int(quantity),
                            int(product["id"])
                        )
                    )

                    conn.commit()
                    conn.close()

                    st.success(
                        "Sale recorded and stock updated!"
                    )

                    st.rerun()

                else:

                    st.error(
                        "Insufficient stock available."
                    )

    st.subheader("Sales History")

    conn = get_connection()

    sales = pd.read_sql_query(
        """
        SELECT sales.id,
               products.name,
               sales.quantity,
               sales.sale_date
        FROM sales
        JOIN products
        ON sales.product_id = products.id
        ORDER BY sales.sale_date DESC
        """,
        conn
    )

    conn.close()

    st.dataframe(
        sales,
        width="stretch",
        hide_index=True
    )


# ==========================================
# DEMAND FORECAST
# ==========================================

elif menu == "Demand Forecast":

    st.header("📈 30-Day Demand Forecast")
    st.write(
        "Estimate future demand using the recorded sales trend. "
        "This is a basic linear-regression estimate for demonstration."
    )

    if products.empty:
        st.info("No products available.")
    else:
        selected_product = st.selectbox(
            "Select Product",
            products["name"].tolist(),
            key="forecast_product_select"
        )

        product_id = int(
            products.loc[
                products["name"] == selected_product,
                "id"
            ].iloc[0]
        )

        conn = get_connection()
        sales_data = conn.execute(
            """
            SELECT sale_date, SUM(quantity)
            FROM sales
            WHERE product_id = ?
            GROUP BY sale_date
            ORDER BY sale_date
            """,
            (product_id,)
        ).fetchall()
        conn.close()

        current_stock = int(
            products.loc[
                products["id"] == product_id,
                "stock"
            ].iloc[0]
        )

        if len(sales_data) < 2:
            st.info(
                "Record sales on at least two different dates "
                "to generate a forecast."
            )
        else:
            predicted_demand = forecast_demand(sales_data, days=30)
            daily_average = predicted_demand / 30
            stock_gap = max(0, predicted_demand - current_stock)

            col1, col2, col3 = st.columns(3)
            col1.metric("Predicted 30-Day Demand", f"{predicted_demand} units")
            col2.metric("Current Stock", f"{current_stock} units")
            col3.metric("Suggested Additional Stock", f"{stock_gap} units")

            if predicted_demand > current_stock:
                st.warning(
                    f"Current stock may be short by approximately {stock_gap} units. "
                    "Consider restocking."
                )
            else:
                st.success(
                    "Current stock is sufficient for the estimated 30-day demand."
                )

            history = pd.DataFrame(
                sales_data,
                columns=["Sale Date", "Quantity Sold"]
            )
            history["Sale Date"] = pd.to_datetime(history["Sale Date"])

            st.subheader("Historical Sales Trend")
            history_chart = px.line(
                history,
                x="Sale Date",
                y="Quantity Sold",
                markers=True,
                title=f"Daily Sales - {selected_product}"
            )
            history_chart.update_layout(
                plot_bgcolor="white",
                paper_bgcolor="white",
                font_color="#1B2A3D",
                title_font_color="#163A5F"
            )
            st.plotly_chart(history_chart, width="stretch")

            comparison = pd.DataFrame({
                "Measure": ["Predicted 30-Day Demand", "Current Stock"],
                "Units": [predicted_demand, current_stock]
            })
            comparison_chart = px.bar(
                comparison,
                x="Measure",
                y="Units",
                color="Measure",
                title="Forecast Demand Compared with Current Stock",
                color_discrete_sequence=["#2878B5", "#16A36A"]
            )
            comparison_chart.update_layout(
                plot_bgcolor="white",
                paper_bgcolor="white",
                font_color="#1B2A3D",
                showlegend=False
            )
            st.plotly_chart(comparison_chart, width="stretch")

            st.caption(
                f"Estimated average demand: {daily_average:.1f} units per day. "
                "Forecasts are estimates based on available historical sales, "
                "not guaranteed future sales."
            )


# ==========================================
# SALES ANALYTICS
# ==========================================

elif menu == "Sales Analytics":

    st.header("📊 Sales Analytics")
    st.write("Explore recorded sales quantities and product performance.")

    conn = get_connection()
    sales = pd.read_sql_query(
        """
        SELECT products.name AS product_name,
               products.category AS category,
               sales.quantity AS quantity,
               sales.sale_date AS sale_date
        FROM sales
        JOIN products ON sales.product_id = products.id
        ORDER BY sales.sale_date
        """,
        conn
    )
    conn.close()

    if sales.empty:
        st.info("No sales records yet. Record a few sales to see analytics.")
    else:
        sales["sale_date"] = pd.to_datetime(sales["sale_date"])

        total_units = int(sales["quantity"].sum())
        total_transactions = len(sales)
        unique_products = int(sales["product_name"].nunique())

        col1, col2, col3 = st.columns(3)
        col1.metric("Total Units Sold", total_units)
        col2.metric("Sales Transactions", total_transactions)
        col3.metric("Products Sold", unique_products)

        st.divider()

        daily_sales = (
            sales.groupby("sale_date", as_index=False)["quantity"]
            .sum()
            .sort_values("sale_date")
        )

        st.subheader("📅 Sales Over Time")
        daily_chart = px.line(
            daily_sales,
            x="sale_date",
            y="quantity",
            markers=True,
            title="Daily Units Sold"
        )
        daily_chart.update_layout(
            plot_bgcolor="white",
            paper_bgcolor="white",
            font_color="#1B2A3D",
            title_font_color="#163A5F",
            xaxis_title="Sale Date",
            yaxis_title="Units Sold"
        )
        st.plotly_chart(daily_chart, width="stretch")

        st.subheader("🏆 Top-Selling Products")
        product_sales = (
            sales.groupby("product_name", as_index=False)["quantity"]
            .sum()
            .sort_values("quantity", ascending=False)
        )
        top_chart = px.bar(
            product_sales,
            x="product_name",
            y="quantity",
            color="quantity",
            title="Total Units Sold by Product",
            color_continuous_scale=["#75B9E7", "#163A5F"]
        )
        top_chart.update_layout(
            plot_bgcolor="white",
            paper_bgcolor="white",
            font_color="#1B2A3D",
            title_font_color="#163A5F",
            xaxis_title="Product",
            yaxis_title="Units Sold"
        )
        st.plotly_chart(top_chart, width="stretch")

        st.subheader("🧩 Sales by Category")
        category_sales = (
            sales.groupby("category", as_index=False)["quantity"]
            .sum()
        )
        category_chart = px.pie(
            category_sales,
            names="category",
            values="quantity",
            title="Share of Units Sold by Category",
            hole=0.35
        )
        st.plotly_chart(category_chart, width="stretch")

        st.subheader("Detailed Sales Data")
        st.dataframe(sales, width="stretch", hide_index=True)

        st.caption(
            "These charts show units sold, not revenue, because the current "
            "sales database stores quantities and dates but not sale prices."
        )


# ==========================================
# REPORTS
# ==========================================

elif menu == "Reports":

    st.header("📑 Inventory Reports")

    st.subheader("Inventory Summary")

    st.dataframe(
        products,
        width="stretch",
        hide_index=True
    )

    inventory_csv = products.to_csv(
        index=False
    ).encode("utf-8")

    st.download_button(
        "Download Inventory Report",
        data=inventory_csv,
        file_name="inventory_report.csv",
        mime="text/csv"
    )

    st.subheader("Sales Report")

    conn = get_connection()

    sales = pd.read_sql_query(
        """
        SELECT products.name,
               sales.quantity,
               sales.sale_date
        FROM sales
        JOIN products
        ON sales.product_id = products.id
        """,
        conn
    )

    conn.close()

    st.dataframe(
        sales,
        width="stretch",
        hide_index=True
    )

    sales_csv = sales.to_csv(
        index=False
    ).encode("utf-8")

    st.download_button(
        "Download Sales Report",
        data=sales_csv,
        file_name="sales_report.csv",
        mime="text/csv"
    )
