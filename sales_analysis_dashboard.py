"""
Sales Data Analysis and Dashboard Project
========================================

This script performs comprehensive sales data analysis including:
1. Data import and cleaning
2. Exploratory Data Analysis (EDA)
3. Data visualizations
4. Excel export with dashboard creation

Author: Sales Analytics Team
Date: 2024
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
from datetime import datetime, timedelta
import warnings
warnings.filterwarnings('ignore')

# For Excel operations
try:
    import openpyxl
    from openpyxl.chart import LineChart, BarChart, PieChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.styles import Font, PatternFill, Alignment
    EXCEL_AVAILABLE = True
except ImportError:
    print("openpyxl not available. Installing...")
    import subprocess
    subprocess.check_call(['pip', 'install', 'openpyxl'])
    import openpyxl
    from openpyxl.chart import LineChart, BarChart, PieChart, Reference
    from openpyxl.chart.label import DataLabelList
    from openpyxl.styles import Font, PatternFill, Alignment
    EXCEL_AVAILABLE = True

def generate_sample_sales_data():
    """
    Generate a realistic retail sales dataset for demonstration purposes.
    In a real scenario, you would load this from a CSV file or database.
    """
    print("📊 Generating sample retail sales dataset...")
    
    # Set random seed for reproducibility
    np.random.seed(42)
    
    # Define product categories and products
    categories = ['Electronics', 'Clothing', 'Home & Garden', 'Sports', 'Books']
    products = {
        'Electronics': ['Smartphone', 'Laptop', 'Headphones', 'Tablet', 'Smart Watch'],
        'Clothing': ['T-Shirt', 'Jeans', 'Dress', 'Jacket', 'Shoes'],
        'Home & Garden': ['Coffee Maker', 'Vacuum Cleaner', 'Plant Pot', 'Lamp', 'Cushion'],
        'Sports': ['Running Shoes', 'Yoga Mat', 'Dumbbell', 'Tennis Racket', 'Basketball'],
        'Books': ['Fiction Novel', 'Cookbook', 'Self-Help', 'Biography', 'Technical Manual']
    }
    
    # Generate date range (12 months of data)
    start_date = datetime(2023, 1, 1)
    end_date = datetime(2023, 12, 31)
    date_range = pd.date_range(start=start_date, end=end_date, freq='D')
    
    # Generate sales data
    sales_data = []
    order_id = 1000
    
    for date in date_range:
        # Simulate seasonal trends (more sales in Nov-Dec, less in Jan-Feb)
        if date.month in [11, 12]:  # Holiday season
            daily_orders = np.random.poisson(15)
        elif date.month in [1, 2]:  # Post-holiday slump
            daily_orders = np.random.poisson(5)
        else:
            daily_orders = np.random.poisson(10)
        
        for _ in range(daily_orders):
            category = np.random.choice(categories)
            product = np.random.choice(products[category])
            
            # Price ranges by category
            price_ranges = {
                'Electronics': (50, 1200),
                'Clothing': (15, 150),
                'Home & Garden': (20, 300),
                'Sports': (25, 200),
                'Books': (10, 50)
            }
            
            min_price, max_price = price_ranges[category]
            unit_price = round(np.random.uniform(min_price, max_price), 2)
            quantity = np.random.randint(1, 5)
            total_amount = round(unit_price * quantity, 2)
            
            # Add some missing values and duplicates for cleaning demonstration
            customer_id = np.random.randint(1, 500)
            if np.random.random() < 0.02:  # 2% missing customer IDs
                customer_id = None
            
            sales_data.append({
                'Order_ID': order_id,
                'Date': date,
                'Customer_ID': customer_id,
                'Product': product,
                'Category': category,
                'Quantity': quantity,
                'Unit_Price': unit_price,
                'Total_Amount': total_amount
            })
            
            order_id += 1
    
    # Create DataFrame
    df = pd.DataFrame(sales_data)
    
    # Add some duplicate rows for cleaning demonstration
    duplicate_rows = df.sample(n=20, random_state=42)
    df = pd.concat([df, duplicate_rows], ignore_index=True)
    
    print(f"✅ Generated {len(df)} sales records")
    return df

def clean_data(df):
    """
    Perform comprehensive data cleaning operations.
    """
    print("\n🧹 Starting data cleaning process...")
    
    # Display initial data info
    print(f"Initial dataset shape: {df.shape}")
    print(f"Missing values per column:")
    print(df.isnull().sum())
    
    # 1. Handle missing values
    print("\n1. Handling missing values...")
    initial_missing = df.isnull().sum().sum()
    
    # Fill missing Customer_IDs with 'Unknown'
    df['Customer_ID'] = df['Customer_ID'].fillna('Unknown')
    
    # Remove rows with missing critical information
    df = df.dropna(subset=['Product', 'Category', 'Total_Amount'])
    
    print(f"   - Filled {initial_missing} missing Customer_IDs")
    print(f"   - Removed rows with missing critical data")
    
    # 2. Remove duplicates
    print("\n2. Removing duplicate records...")
    initial_count = len(df)
    df = df.drop_duplicates()
    duplicates_removed = initial_count - len(df)
    print(f"   - Removed {duplicates_removed} duplicate records")
    
    # 3. Data type conversions and formatting
    print("\n3. Reformatting columns...")
    
    # Ensure Date column is datetime
    df['Date'] = pd.to_datetime(df['Date'])
    
    # Add derived columns for analysis
    df['Year'] = df['Date'].dt.year
    df['Month'] = df['Date'].dt.month
    df['Month_Name'] = df['Date'].dt.strftime('%B')
    df['Quarter'] = df['Date'].dt.quarter
    df['Day_of_Week'] = df['Date'].dt.day_name()
    
    # Ensure numeric columns are properly formatted
    df['Unit_Price'] = pd.to_numeric(df['Unit_Price'], errors='coerce')
    df['Quantity'] = pd.to_numeric(df['Quantity'], errors='coerce')
    df['Total_Amount'] = pd.to_numeric(df['Total_Amount'], errors='coerce')
    
    # 4. Data validation
    print("\n4. Validating data integrity...")
    
    # Remove records with negative or zero values
    initial_count = len(df)
    df = df[(df['Unit_Price'] > 0) & (df['Quantity'] > 0) & (df['Total_Amount'] > 0)]
    invalid_removed = initial_count - len(df)
    if invalid_removed > 0:
        print(f"   - Removed {invalid_removed} records with invalid values")
    
    # Verify Total_Amount calculation
    df['Calculated_Total'] = df['Unit_Price'] * df['Quantity']
    df['Amount_Difference'] = abs(df['Total_Amount'] - df['Calculated_Total'])
    
    # Fix calculation errors (tolerance of $0.01 for rounding)
    calculation_errors = df['Amount_Difference'] > 0.01
    if calculation_errors.sum() > 0:
        print(f"   - Fixed {calculation_errors.sum()} calculation errors")
        df.loc[calculation_errors, 'Total_Amount'] = df.loc[calculation_errors, 'Calculated_Total']
    
    # Clean up temporary columns
    df = df.drop(['Calculated_Total', 'Amount_Difference'], axis=1)
    
    print(f"\n✅ Data cleaning completed!")
    print(f"Final dataset shape: {df.shape}")
    print(f"Date range: {df['Date'].min().strftime('%Y-%m-%d')} to {df['Date'].max().strftime('%Y-%m-%d')}")
    
    return df

def perform_eda(df):
    """
    Conduct comprehensive Exploratory Data Analysis (EDA).
    """
    print("\n📈 Performing Exploratory Data Analysis (EDA)...")
    
    # 1. Basic dataset information
    print("\n" + "="*50)
    print("DATASET OVERVIEW")
    print("="*50)
    print(f"Total Records: {len(df):,}")
    print(f"Date Range: {df['Date'].min().strftime('%B %d, %Y')} to {df['Date'].max().strftime('%B %d, %Y')}")
    print(f"Unique Products: {df['Product'].nunique()}")
    print(f"Product Categories: {df['Category'].nunique()}")
    print(f"Unique Customers: {df['Customer_ID'].nunique()}")
    
    # 2. Summary statistics
    print("\n" + "="*50)
    print("SUMMARY STATISTICS")
    print("="*50)
    
    summary_stats = df[['Quantity', 'Unit_Price', 'Total_Amount']].describe()
    print(summary_stats.round(2))
    
    # 3. Monthly sales trends
    print("\n" + "="*50)
    print("MONTHLY SALES TRENDS")
    print("="*50)
    
    monthly_sales = df.groupby(['Year', 'Month', 'Month_Name']).agg({
        'Total_Amount': 'sum',
        'Order_ID': 'count',
        'Quantity': 'sum'
    }).round(2)
    monthly_sales.columns = ['Total_Revenue', 'Number_of_Orders', 'Total_Quantity']
    monthly_sales = monthly_sales.reset_index()
    
    print("Monthly Sales Summary:")
    print(monthly_sales[['Month_Name', 'Total_Revenue', 'Number_of_Orders', 'Total_Quantity']])
    
    # 4. Top products by sales
    print("\n" + "="*50)
    print("TOP PRODUCTS BY SALES")
    print("="*50)
    
    top_products = df.groupby('Product').agg({
        'Total_Amount': 'sum',
        'Quantity': 'sum',
        'Order_ID': 'count'
    }).round(2)
    top_products.columns = ['Total_Revenue', 'Total_Quantity', 'Number_of_Orders']
    top_products = top_products.sort_values('Total_Revenue', ascending=False)
    
    print("Top 10 Products by Revenue:")
    print(top_products.head(10))
    
    # 5. Category analysis
    print("\n" + "="*50)
    print("SALES BY CATEGORY")
    print("="*50)
    
    category_sales = df.groupby('Category').agg({
        'Total_Amount': 'sum',
        'Quantity': 'sum',
        'Order_ID': 'count'
    }).round(2)
    category_sales.columns = ['Total_Revenue', 'Total_Quantity', 'Number_of_Orders']
    category_sales = category_sales.sort_values('Total_Revenue', ascending=False)
    
    print("Sales by Category:")
    print(category_sales)
    
    # 6. Customer analysis
    print("\n" + "="*50)
    print("CUSTOMER ANALYSIS")
    print("="*50)
    
    customer_stats = df.groupby('Customer_ID').agg({
        'Total_Amount': 'sum',
        'Order_ID': 'count'
    }).round(2)
    customer_stats.columns = ['Total_Spent', 'Number_of_Orders']
    
    print(f"Average customer spend: ${customer_stats['Total_Spent'].mean():.2f}")
    print(f"Average orders per customer: {customer_stats['Number_of_Orders'].mean():.2f}")
    print(f"Top customer spent: ${customer_stats['Total_Spent'].max():.2f}")
    
    return {
        'monthly_sales': monthly_sales,
        'top_products': top_products,
        'category_sales': category_sales,
        'customer_stats': customer_stats
    }

def create_visualizations(df, eda_results):
    """
    Create comprehensive visualizations using Matplotlib and Seaborn.
    """
    print("\n📊 Creating data visualizations...")
    
    # Set up the plotting style
    plt.style.use('seaborn-v0_8')
    sns.set_palette("husl")
    
    # Create a figure with multiple subplots
    fig = plt.figure(figsize=(20, 15))
    
    # 1. Monthly Sales Trend (Line Chart)
    plt.subplot(2, 3, 1)
    monthly_data = eda_results['monthly_sales']
    plt.plot(monthly_data['Month'], monthly_data['Total_Revenue'], 
             marker='o', linewidth=3, markersize=8)
    plt.title('Monthly Sales Trend', fontsize=14, fontweight='bold')
    plt.xlabel('Month', fontsize=12)
    plt.ylabel('Total Revenue ($)', fontsize=12)
    plt.xticks(monthly_data['Month'], monthly_data['Month_Name'], rotation=45)
    plt.grid(True, alpha=0.3)
    
    # Add value labels on points
    for i, v in enumerate(monthly_data['Total_Revenue']):
        plt.annotate(f'${v:,.0f}', (monthly_data['Month'].iloc[i], v), 
                    textcoords="offset points", xytext=(0,10), ha='center')
    
    # 2. Top Products Bar Chart
    plt.subplot(2, 3, 2)
    top_10_products = eda_results['top_products'].head(10)
    bars = plt.bar(range(len(top_10_products)), top_10_products['Total_Revenue'])
    plt.title('Top 10 Products by Revenue', fontsize=14, fontweight='bold')
    plt.xlabel('Products', fontsize=12)
    plt.ylabel('Total Revenue ($)', fontsize=12)
    plt.xticks(range(len(top_10_products)), top_10_products.index, rotation=45, ha='right')
    
    # Add value labels on bars
    for i, bar in enumerate(bars):
        height = bar.get_height()
        plt.annotate(f'${height:,.0f}', xy=(bar.get_x() + bar.get_width()/2, height),
                    xytext=(0, 3), textcoords="offset points", ha='center', va='bottom')
    
    # 3. Sales by Category (Pie Chart)
    plt.subplot(2, 3, 3)
    category_data = eda_results['category_sales']
    colors = plt.cm.Set3(np.linspace(0, 1, len(category_data)))
    wedges, texts, autotexts = plt.pie(category_data['Total_Revenue'], 
                                      labels=category_data.index,
                                      autopct='%1.1f%%',
                                      colors=colors,
                                      startangle=90)
    plt.title('Sales Distribution by Category', fontsize=14, fontweight='bold')
    
    # Enhance pie chart appearance
    for autotext in autotexts:
        autotext.set_color('white')
        autotext.set_fontweight('bold')
    
    # 4. Quantity vs Revenue Scatter Plot
    plt.subplot(2, 3, 4)
    product_summary = df.groupby('Product').agg({
        'Total_Amount': 'sum',
        'Quantity': 'sum'
    })
    
    scatter = plt.scatter(product_summary['Quantity'], product_summary['Total_Amount'], 
                         alpha=0.6, s=100, c=range(len(product_summary)), cmap='viridis')
    plt.title('Product Quantity vs Revenue', fontsize=14, fontweight='bold')
    plt.xlabel('Total Quantity Sold', fontsize=12)
    plt.ylabel('Total Revenue ($)', fontsize=12)
    plt.grid(True, alpha=0.3)
    
    # 5. Daily Sales Pattern
    plt.subplot(2, 3, 5)
    daily_sales = df.groupby('Day_of_Week')['Total_Amount'].sum()
    day_order = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']
    daily_sales = daily_sales.reindex(day_order)
    
    bars = plt.bar(daily_sales.index, daily_sales.values, color='skyblue')
    plt.title('Sales by Day of Week', fontsize=14, fontweight='bold')
    plt.xlabel('Day of Week', fontsize=12)
    plt.ylabel('Total Revenue ($)', fontsize=12)
    plt.xticks(rotation=45)
    
    # Add value labels
    for bar in bars:
        height = bar.get_height()
        plt.annotate(f'${height:,.0f}', xy=(bar.get_x() + bar.get_width()/2, height),
                    xytext=(0, 3), textcoords="offset points", ha='center', va='bottom')
    
    # 6. Price Distribution by Category
    plt.subplot(2, 3, 6)
    df.boxplot(column='Unit_Price', by='Category', ax=plt.gca())
    plt.title('Price Distribution by Category', fontsize=14, fontweight='bold')
    plt.xlabel('Category', fontsize=12)
    plt.ylabel('Unit Price ($)', fontsize=12)
    plt.xticks(rotation=45)
    plt.suptitle('')  # Remove automatic title
    
    # Adjust layout and save
    plt.tight_layout()
    plt.savefig('sales_analysis_dashboard.png', dpi=300, bbox_inches='tight')
    print("✅ Visualizations saved as 'sales_analysis_dashboard.png'")
    
    # Show the plot
    plt.show()
    
    return fig

def export_to_excel(df, eda_results):
    """
    Export cleaned data and analysis results to Excel with formatting.
    """
    print("\n📁 Exporting data to Excel...")
    
    filename = 'sales_analysis_report.xlsx'
    
    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
        # 1. Export cleaned raw data
        df.to_excel(writer, sheet_name='Raw_Data', index=False)
        
        # 2. Export monthly sales summary
        eda_results['monthly_sales'].to_excel(writer, sheet_name='Monthly_Sales', index=False)
        
        # 3. Export top products
        eda_results['top_products'].to_excel(writer, sheet_name='Top_Products')
        
        # 4. Export category analysis
        eda_results['category_sales'].to_excel(writer, sheet_name='Category_Analysis')
        
        # 5. Create summary dashboard sheet
        summary_data = {
            'Metric': [
                'Total Revenue',
                'Total Orders',
                'Total Quantity Sold',
                'Average Order Value',
                'Unique Products',
                'Unique Customers',
                'Best Month',
                'Best Product',
                'Best Category'
            ],
            'Value': [
                f"${df['Total_Amount'].sum():,.2f}",
                f"{len(df):,}",
                f"{df['Quantity'].sum():,}",
                f"${df['Total_Amount'].mean():.2f}",
                f"{df['Product'].nunique()}",
                f"{df['Customer_ID'].nunique()}",
                eda_results['monthly_sales'].loc[eda_results['monthly_sales']['Total_Revenue'].idxmax(), 'Month_Name'],
                eda_results['top_products'].index[0],
                eda_results['category_sales'].index[0]
            ]
        }
        
        summary_df = pd.DataFrame(summary_data)
        summary_df.to_excel(writer, sheet_name='Executive_Summary', index=False)
    
    print(f"✅ Data exported to '{filename}'")
    return filename

def create_excel_dashboard(filename):
    """
    Create an interactive Excel dashboard with pivot tables and charts.
    """
    print("\n📊 Creating Excel dashboard with pivot tables and charts...")
    
    # Load the workbook
    wb = openpyxl.load_workbook(filename)
    
    # Create a new dashboard sheet
    if 'Dashboard' in wb.sheetnames:
        wb.remove(wb['Dashboard'])
    
    dashboard_ws = wb.create_sheet('Dashboard', 0)  # Insert at the beginning
    
    # Set up dashboard title
    dashboard_ws['A1'] = 'SALES ANALYSIS DASHBOARD'
    dashboard_ws['A1'].font = Font(size=20, bold=True, color='FFFFFF')
    dashboard_ws['A1'].fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
    dashboard_ws['A1'].alignment = Alignment(horizontal='center')
    dashboard_ws.merge_cells('A1:H1')
    
    # Add key metrics
    metrics_row = 3
    dashboard_ws[f'A{metrics_row}'] = 'KEY METRICS'
    dashboard_ws[f'A{metrics_row}'].font = Font(size=14, bold=True)
    
    # Get summary data from Executive_Summary sheet
    exec_summary = wb['Executive_Summary']
    
    # Add metrics with formatting
    for i, row in enumerate(exec_summary.iter_rows(min_row=2, values_only=True), start=4):
        metric, value = row
        dashboard_ws[f'A{i}'] = metric
        dashboard_ws[f'B{i}'] = value
        dashboard_ws[f'A{i}'].font = Font(bold=True)
        dashboard_ws[f'B{i}'].fill = PatternFill(start_color='E6F3FF', end_color='E6F3FF', fill_type='solid')
    
    # Create charts using data from other sheets
    
    # 1. Monthly Sales Line Chart
    monthly_ws = wb['Monthly_Sales']
    
    # Line chart for monthly sales
    line_chart = LineChart()
    line_chart.title = "Monthly Sales Trend"
    line_chart.style = 10
    line_chart.y_axis.title = 'Revenue ($)'
    line_chart.x_axis.title = 'Month'
    
    # Get data range for the chart
    data = Reference(monthly_ws, min_col=4, min_row=1, max_row=13, max_col=4)  # Total_Revenue column
    cats = Reference(monthly_ws, min_col=3, min_row=2, max_row=13)  # Month_Name column
    
    line_chart.add_data(data, titles_from_data=True)
    line_chart.set_categories(cats)
    
    # Add the chart to dashboard
    dashboard_ws.add_chart(line_chart, "D3")
    
    # 2. Category Sales Pie Chart
    category_ws = wb['Category_Analysis']
    
    pie_chart = PieChart()
    pie_chart.title = "Sales by Category"
    
    # Get data for pie chart
    pie_data = Reference(category_ws, min_col=2, min_row=1, max_row=6, max_col=2)  # Total_Revenue
    pie_labels = Reference(category_ws, min_col=1, min_row=2, max_row=6)  # Categories
    
    pie_chart.add_data(pie_data, titles_from_data=True)
    pie_chart.set_categories(pie_labels)
    
    # Add data labels
    pie_chart.dataLabels = DataLabelList()
    pie_chart.dataLabels.showPercent = True
    
    dashboard_ws.add_chart(pie_chart, "D18")
    
    # 3. Top Products Bar Chart
    products_ws = wb['Top_Products']
    
    bar_chart = BarChart()
    bar_chart.title = "Top 10 Products by Revenue"
    bar_chart.style = 10
    bar_chart.y_axis.title = 'Revenue ($)'
    bar_chart.x_axis.title = 'Products'
    
    # Get top 10 products data
    bar_data = Reference(products_ws, min_col=2, min_row=1, max_row=11, max_col=2)  # Total_Revenue
    bar_labels = Reference(products_ws, min_col=1, min_row=2, max_row=11)  # Product names
    
    bar_chart.add_data(bar_data, titles_from_data=True)
    bar_chart.set_categories(bar_labels)
    
    dashboard_ws.add_chart(bar_chart, "L3")
    
    # Format column widths
    dashboard_ws.column_dimensions['A'].width = 20
    dashboard_ws.column_dimensions['B'].width = 15
    
    # Save the workbook
    wb.save(filename)
    print(f"✅ Excel dashboard created successfully in '{filename}'")
    
    return filename

def generate_findings_summary(df, eda_results):
    """
    Generate a comprehensive summary of key findings from the analysis.
    """
    print("\n" + "="*60)
    print("📋 SALES ANALYSIS FINDINGS SUMMARY")
    print("="*60)
    
    # Key metrics
    total_revenue = df['Total_Amount'].sum()
    total_orders = len(df)
    avg_order_value = df['Total_Amount'].mean()
    
    # Best performing month
    best_month_data = eda_results['monthly_sales'].loc[
        eda_results['monthly_sales']['Total_Revenue'].idxmax()
    ]
    best_month = best_month_data['Month_Name']
    best_month_revenue = best_month_data['Total_Revenue']
    
    # Worst performing month
    worst_month_data = eda_results['monthly_sales'].loc[
        eda_results['monthly_sales']['Total_Revenue'].idxmin()
    ]
    worst_month = worst_month_data['Month_Name']
    worst_month_revenue = worst_month_data['Total_Revenue']
    
    # Top product and category
    top_product = eda_results['top_products'].index[0]
    top_product_revenue = eda_results['top_products'].iloc[0]['Total_Revenue']
    
    top_category = eda_results['category_sales'].index[0]
    top_category_revenue = eda_results['category_sales'].iloc[0]['Total_Revenue']
    top_category_percentage = (top_category_revenue / total_revenue) * 100
    
    # Print findings
    print(f"\n🎯 BUSINESS PERFORMANCE OVERVIEW:")
    print(f"   �� Total Revenue Generated: ${total_revenue:,.2f}")
    print(f"   • Total Number of Orders: {total_orders:,}")
    print(f"   • Average Order Value: ${avg_order_value:.2f}")
    print(f"   • Analysis Period: {df['Date'].min().strftime('%B %Y')} - {df['Date'].max().strftime('%B %Y')}")
    
    print(f"\n📈 SEASONAL TRENDS:")
    print(f"   • Best Performing Month: {best_month} (${best_month_revenue:,.2f})")
    print(f"   • Lowest Performing Month: {worst_month} (${worst_month_revenue:,.2f})")
    print(f"   • Revenue Difference: ${best_month_revenue - worst_month_revenue:,.2f}")
    print(f"   • Peak vs Low Ratio: {best_month_revenue/worst_month_revenue:.1f}x")
    
    print(f"\n🏆 TOP PERFORMERS:")
    print(f"   • Best Selling Product: {top_product} (${top_product_revenue:,.2f})")
    print(f"   • Leading Category: {top_category} (${top_category_revenue:,.2f})")
    print(f"   • Category Market Share: {top_category_percentage:.1f}% of total sales")
    
    print(f"\n💡 KEY INSIGHTS:")
    
    # Seasonal analysis
    holiday_months = eda_results['monthly_sales'][
        eda_results['monthly_sales']['Month'].isin([11, 12])
    ]['Total_Revenue'].sum()
    total_revenue_check = eda_results['monthly_sales']['Total_Revenue'].sum()
    holiday_percentage = (holiday_months / total_revenue_check) * 100
    
    print(f"   • Holiday Season Impact: Nov-Dec accounts for {holiday_percentage:.1f}% of annual sales")
    
    # Product diversity
    total_products = df['Product'].nunique()
    top_5_products_revenue = eda_results['top_products'].head(5)['Total_Revenue'].sum()
    top_5_percentage = (top_5_products_revenue / total_revenue) * 100
    
    print(f"   • Product Concentration: Top 5 products generate {top_5_percentage:.1f}% of revenue")
    print(f"   • Product Portfolio: {total_products} unique products across {df['Category'].nunique()} categories")
    
    # Customer insights
    unique_customers = df['Customer_ID'].nunique()
    avg_customer_value = total_revenue / unique_customers
    
    print(f"   • Customer Base: {unique_customers:,} unique customers")
    print(f"   • Average Customer Value: ${avg_customer_value:.2f}")
    
    print(f"\n📊 RECOMMENDATIONS:")
    print(f"   • Focus marketing efforts on {best_month} trends to replicate success")
    print(f"   • Investigate {worst_month} performance for improvement opportunities")
    print(f"   • Expand {top_category} category given its strong performance")
    print(f"   • Promote {top_product} as a flagship product")
    print(f"   • Develop strategies to boost non-holiday season sales")
    
    print("\n" + "="*60)
    
    return {
        'total_revenue': total_revenue,
        'best_month': best_month,
        'top_product': top_product,
        'top_category': top_category,
        'key_insights': [
            f"Holiday season drives {holiday_percentage:.1f}% of annual sales",
            f"Top 5 products contribute {top_5_percentage:.1f}% of total revenue",
            f"{top_category} category leads with {top_category_percentage:.1f}% market share"
        ]
    }

def main():
    """
    Main function to execute the complete sales analysis pipeline.
    """
    print("🚀 Starting Sales Data Analysis and Dashboard Project")
    print("="*60)
    
    try:
        # Step 1: Generate/Import sample data
        df = generate_sample_sales_data()
        
        # Step 2: Clean the data
        df_clean = clean_data(df)
        
        # Step 3: Perform EDA
        eda_results = perform_eda(df_clean)
        
        # Step 4: Create visualizations
        create_visualizations(df_clean, eda_results)
        
        # Step 5: Export to Excel
        excel_filename = export_to_excel(df_clean, eda_results)
        
        # Step 6: Create Excel dashboard
        create_excel_dashboard(excel_filename)
        
        # Step 7: Generate findings summary
        findings = generate_findings_summary(df_clean, eda_results)
        
        print(f"\n🎉 ANALYSIS COMPLETE!")
        print(f"📁 Files generated:")
        print(f"   • {excel_filename} - Complete Excel report with dashboard")
        print(f"   • sales_analysis_dashboard.png - Visualization charts")
        
        print(f"\n💡 Next Steps:")
        print(f"   • Open {excel_filename} to explore the interactive dashboard")
        print(f"   • Review the 'Dashboard' sheet for key metrics and charts")
        print(f"   • Use pivot tables in Excel for further analysis")
        print(f"   • Share findings with stakeholders")
        
    except Exception as e:
        print(f"❌ Error occurred: {str(e)}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()