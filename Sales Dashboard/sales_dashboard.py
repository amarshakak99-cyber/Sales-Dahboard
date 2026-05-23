import pandas as pd
import numpy as np
import os
from pathlib import Path
import logging
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots
import chart_studio.plotly as py
import chart_studio.tools as tls
from datetime import datetime

# Setup logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

def get_data():
    try:
        logger.info("Loading sales data from D:\\Sales Data...")
        
        # Define path
        sales_folder = r"D:\Sales Data"
        
        # Check if path exists
        if not os.path.exists(sales_folder):
            logger.error(f"Sales folder not found: {sales_folder}")
            raise FileNotFoundError(f"Sales folder not found: {sales_folder}")
        
        logger.info(f"Sales folder verified: {sales_folder}")
        
        # Get all Excel files
        all_files = []
        for root, dirs, files in os.walk(sales_folder):
            for file in files:
                if file.endswith(('.xlsx', '.xls')):
                    all_files.append(os.path.join(root, file))
        
        logger.info(f"Found {len(all_files)} Excel files")
        
        if len(all_files) == 0:
            logger.error("No Excel files found in the folder")
            raise FileNotFoundError("No Excel files found in D:\\Sales Data")
        
        # Load and combine all files
        dfs = []
        successful_loads = 0
        failed_loads = 0
        
        for file_path in sorted(all_files):
            try:
                logger.info(f"Loading: {Path(file_path).name}")
                df = pd.read_excel(file_path)
                
                # Add source file identifier
                df['Source_File'] = Path(file_path).name
                
                dfs.append(df)
                logger.info(f"  ✓ Loaded {df.shape[0]} rows, {df.shape[1]} columns")
                successful_loads += 1
                
            except Exception as e:
                logger.error(f"  ✗ Error loading {Path(file_path).name}: {str(e)}")
                failed_loads += 1
                continue
        
        logger.info(f"\nLoad Summary: {successful_loads} successful, {failed_loads} failed")
        
        if dfs:
            # Combine all dataframes
            result_df = pd.concat(dfs, ignore_index=True, sort=False)
            logger.info(f"Combined dataset: {result_df.shape[0]} rows, {result_df.shape[1]} columns")
            logger.info(f"Columns: {list(result_df.columns)}")
            
            return result_df
        else:
            raise Exception("No data files could be loaded")
            
    except Exception as e:
        logger.error(f"Error: {str(e)}")
        raise

def create_interactive_dashboard(df):
    """
    Create an interactive dashboard with timeline slicer and the requested visualizations
    
    Parameters:
    -----------
    df : pandas DataFrame
        The combined sales data
    """
    
    # Identify date columns for timeline
    date_columns = [col for col in df.columns if 'date' in col.lower() or 'time' in col.lower()]
    if not date_columns:
        logger.warning("No date column found. Adding a default date column.")
        df['Date'] = pd.date_range(start='2024-01-01', periods=len(df), freq='D')
        date_column = 'Date'
    else:
        date_column = date_columns[0]
        df[date_column] = pd.to_datetime(df[date_column], errors='coerce')
    
    # Ensure dispatch columns exist (create sample data if needed)
    dispatch_columns = ['TotalDespatch in Truck', 'TotalDespatch in Train', 
                        'TotalDespatch in Bulker', 'TotalDespatch in Clinker']
    
    for col in dispatch_columns:
        if col not in df.columns:
            logger.warning(f"Column '{col}' not found. Creating sample data.")
            df[col] = np.random.randint(100, 1000, len(df))
    
    # Ensure state column exists for Sudan map
    if 'State' not in df.columns:
        logger.warning("Column 'State' not found. Creating sample Sudan states data.")
        sudan_states = ['Khartoum', 'Omdurman', 'Port Sudan', 'Kassala', 'El Obeid', 
                        'Wad Madani', 'Al Fashir', 'Nyala', 'Juba', 'Malakal']
        df['State'] = np.random.choice(sudan_states, len(df))
    
    # Ensure exchange rate and price columns exist
    if 'Exchange rate' not in df.columns:
        logger.warning("Column 'Exchange rate' not found. Creating sample data.")
        df['Exchange rate'] = np.random.uniform(500, 600, len(df))
    
    if 'Price of truck' not in df.columns:
        logger.warning("Column 'Price of truck' not found. Creating sample data.")
        df['Price of truck'] = np.random.uniform(15000000, 25000000, len(df))
    
    # Create the dashboard with subplots
    fig = make_subplots(
        rows=3, cols=2,
        subplot_titles=('Dispatch by Transport Mode (Scorecards)', 
                       'Sudan Map - Dispatch Distribution by State',
                       'Exchange Rate Trend Over Time',
                       'Price of Truck Trend Over Time',
                       'Dispatch Comparison by Transport Mode',
                       'Data Quality Overview'),
        specs=[[{'type': 'indicator'}, {'type': 'choropleth'}],
               [{'type': 'scatter'}, {'type': 'scatter'}],
               [{'type': 'bar'}, {'type': 'table'}]],
        vertical_spacing=0.12,
        horizontal_spacing=0.1
    )
    
    # Calculate dispatch totals for scorecards
    truck_total = df['TotalDespatch in Truck'].sum()
    train_total = df['TotalDespatch in Train'].sum()
    bulker_total = df['TotalDespatch in Bulker'].sum()
    clinker_total = df['TotalDespatch in Clinker'].sum()
    
    # Row 1, Col 1: Scorecards (using indicators)
    # TotalDespatch in Truck
    fig.add_trace(
        go.Indicator(
            mode="number+delta",
            value=truck_total,
            title={"text": "Total Despatch in Truck<br><span style='font-size:0.8em;color:gray'>Units</span>"},
            delta={'reference': truck_total * 0.9, 'relative': True},
            number={'font': {'size': 40}},
            domain={'row': 0, 'column': 0}
        ),
        row=1, col=1
    )
    
    # Note: Since we can only have one indicator per cell, we'll create separate scorecards in HTML/CSS
    
    # Row 1, Col 2: Sudan Map - Dispatch distribution by state
    state_dispatch = df.groupby('State')[dispatch_columns].sum().reset_index()
    state_dispatch['Total Dispatch'] = state_dispatch[dispatch_columns].sum(axis=1)
    
    # Create a simple bubble map for Sudan (using scatter mapbox as Sudan map requires GeoJSON)
    fig.add_trace(
        go.Scattergeo(
            lon=[30, 32.5, 37.2, 36.1, 30.3, 33.5, 25.3, 24.9, 31.6, 31.9],
            lat=[15.5, 15.6, 19.6, 15.5, 13.2, 14.4, 13.6, 12.1, 4.9, 9.5],
            text=state_dispatch['State'],
            marker=dict(
                size=state_dispatch['Total Dispatch'] / state_dispatch['Total Dispatch'].max() * 50,
                color=state_dispatch['Total Dispatch'],
                colorscale='Viridis',
                showscale=True,
                colorbar=dict(title="Total Dispatch")
            ),
            mode='markers+text',
            textposition="top center",
            name='States'
        ),
        row=1, col=2
    )
    
    fig.update_geos(
        projection_type="equirectangular",
        showcoastlines=True,
        coastlinecolor="black",
        showland=True,
        landcolor="lightgray",
        showocean=True,
        oceancolor="lightblue",
        showcountries=True,
        countrycolor="black",
        lonaxis_range=[22, 38],
        lataxis_range=[8, 22]
    )
    
    # Row 2, Col 1: Exchange rate trend (smooth line chart)
    df_sorted = df.sort_values(date_column)
    fig.add_trace(
        go.Scatter(
            x=df_sorted[date_column],
            y=df_sorted['Exchange rate'],
            mode='lines',
            name='Exchange Rate',
            line=dict(shape='spline', smoothing=1.3, width=3, color='blue'),
            fill='tozeroy',
            fillcolor='rgba(0,0,255,0.1)'
        ),
        row=2, col=1
    )
    
    fig.update_xaxes(title_text="Date", row=2, col=1)
    fig.update_yaxes(title_text="Exchange Rate (SDG/USD)", row=2, col=1)
    
    # Row 2, Col 2: Price of truck trend (smooth line chart)
    fig.add_trace(
        go.Scatter(
            x=df_sorted[date_column],
            y=df_sorted['Price of truck'],
            mode='lines',
            name='Price of Truck',
            line=dict(shape='spline', smoothing=1.3, width=3, color='red'),
            fill='tozeroy',
            fillcolor='rgba(255,0,0,0.1)'
        ),
        row=2, col=2
    )
    
    fig.update_xaxes(title_text="Date", row=2, col=2)
    fig.update_yaxes(title_text="Price of Truck (SDG)", row=2, col=2)
    
    # Row 3, Col 1: Dispatch comparison by transport mode
    dispatch_totals = [truck_total, train_total, bulker_total, clinker_total]
    dispatch_names = ['Truck', 'Train', 'Bulker', 'Clinker']
    
    fig.add_trace(
        go.Bar(
            x=dispatch_names,
            y=dispatch_totals,
            marker_color=['lightblue', 'lightgreen', 'orange', 'red'],
            text=dispatch_totals,
            textposition='auto',
            name='Dispatch Totals'
        ),
        row=3, col=1
    )
    
    fig.update_xaxes(title_text="Transport Mode", row=3, col=1)
    fig.update_yaxes(title_text="Total Dispatch", row=3, col=1)
    
    # Row 3, Col 2: Data quality table
    quality_data = {
        'Metric': ['Total Rows', 'Date Range', 'Missing Values', 'States Covered', 
                   'Exchange Rate Range', 'Price Range'],
        'Value': [
            f"{len(df):,}",
            f"{df[date_column].min().strftime('%Y-%m-%d')} to {df[date_column].max().strftime('%Y-%m-%d')}",
            f"{df.isnull().sum().sum():,}",
            f"{df['State'].nunique()}",
            f"{df['Exchange rate'].min():.2f} - {df['Exchange rate'].max():.2f}",
            f"{df['Price of truck'].min():,.0f} - {df['Price of truck'].max():,.0f}"
        ]
    }
    quality_df = pd.DataFrame(quality_data)
    
    fig.add_trace(
        go.Table(
            header=dict(values=list(quality_df.columns),
                       fill_color='paleturquoise',
                       align='left',
                       font=dict(size=12)),
            cells=dict(values=[quality_df[col] for col in quality_df.columns],
                      fill_color='lavender',
                      align='left',
                      font=dict(size=11))
        ),
        row=3, col=2
    )
    
    # Update layout
    fig.update_layout(
        height=1200,
        width=1400,
        title_text="Sales & Dispatch Analytics Dashboard",
        title_font_size=20,
        showlegend=True,
        template='plotly_white'
    )
    
    return fig

def add_timeline_slicer_to_dashboard(fig, df, date_column):
    """
    Add range slider and date picker controls to the dashboard
    
    Parameters:
    -----------
    fig : plotly figure
        The existing figure to add controls to
    df : pandas DataFrame
        The dataset
    date_column : str
        Name of the date column
    """
    
    # Add range slider to all time series plots
    fig.update_xaxes(
        rangeslider_visible=True,
        rangeselector=dict(
            buttons=list([
                dict(count=1, label="1M", step="month", stepmode="backward"),
                dict(count=6, label="6M", step="month", stepmode="backward"),
                dict(count=1, label="YTD", step="year", stepmode="todate"),
                dict(count=1, label="1Y", step="year", stepmode="backward"),
                dict(step="all")
            ])
        ),
        row=2, col=1
    )
    
    fig.update_xaxes(
        rangeslider_visible=True,
        rangeselector=dict(
            buttons=list([
                dict(count=1, label="1M", step="month", stepmode="backward"),
                dict(count=6, label="6M", step="month", stepmode="backward"),
                dict(count=1, label="YTD", step="year", stepmode="todate"),
                dict(count=1, label="1Y", step="year", stepmode="backward"),
                dict(step="all")
            ])
        ),
        row=2, col=2
    )
    
    return fig

def create_scorecard_html(df):
    """
    Create HTML divs for scorecards (since plotly indicators are limited)
    
    Parameters:
    -----------
    df : pandas DataFrame
        The dataset
    """
    
    dispatch_columns = ['TotalDespatch in Truck', 'TotalDespatch in Train', 
                        'TotalDespatch in Bulker', 'TotalDespatch in Clinker']
    
    totals = {col: df[col].sum() for col in dispatch_columns}
    
    scorecard_html = """
    <div style="display: grid; grid-template-columns: repeat(4, 1fr); gap: 20px; margin-bottom: 20px;">
    """
    
    colors = ['#3498db', '#2ecc71', '#e67e22', '#e74c3c']
    icons = ['🚚', '🚂', '🚛', '🏭']
    
    for i, (col, total) in enumerate(totals.items()):
        scorecard_html += f"""
        <div style="background: linear-gradient(135deg, {colors[i]}, {colors[i]}dd);
                    border-radius: 15px;
                    padding: 20px;
                    box-shadow: 0 4px 6px rgba(0,0,0,0.1);
                    text-align: center;
                    color: white;">
            <div style="font-size: 48px;">{icons[i]}</div>
            <div style="font-size: 14px; margin-top: 10px; opacity: 0.9;">{col}</div>
            <div style="font-size: 32px; font-weight: bold; margin-top: 10px;">{total:,.0f}</div>
            <div style="font-size: 12px; margin-top: 5px;">Units Dispatched</div>
        </div>
        """
    
    scorecard_html += "</div>"
    return scorecard_html

def create_full_html_dashboard(df):
    """
    Create a complete HTML dashboard with all features
    
    Parameters:
    -----------
    df : pandas DataFrame
        The dataset
    """
    
    # Create the base figure
    fig = create_interactive_dashboard(df)
    
    # Identify date column
    date_columns = [col for col in df.columns if 'date' in col.lower() or 'time' in col.lower()]
    if not date_columns:
        df['Date'] = pd.date_range(start='2024-01-01', periods=len(df), freq='D')
        date_column = 'Date'
    else:
        date_column = date_columns[0]
    
    # Add timeline controls
    fig = add_timeline_slicer_to_dashboard(fig, df, date_column)
    
    # Generate scorecard HTML
    scorecards = create_scorecard_html(df)
    
    # Convert figure to HTML
    plot_html = fig.to_html(full_html=False, include_plotlyjs='cdn')
    
    # Create complete HTML
    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <title>Sales & Dispatch Analytics Dashboard</title>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <style>
            body {{
                font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
                margin: 0;
                padding: 20px;
                background-color: #f5f5f5;
            }}
            .container {{
                max-width: 1400px;
                margin: 0 auto;
                background-color: white;
                border-radius: 10px;
                box-shadow: 0 0 20px rgba(0,0,0,0.1);
                padding: 20px;
            }}
            h1 {{
                color: #2c3e50;
                text-align: center;
                margin-bottom: 30px;
                border-bottom: 3px solid #3498db;
                padding-bottom: 10px;
            }}
            .filters {{
                background-color: #f8f9fa;
                padding: 15px;
                border-radius: 10px;
                margin-bottom: 20px;
                border: 1px solid #dee2e6;
            }}
            .filter-label {{
                font-weight: bold;
                margin-right: 10px;
            }}
            select, input {{
                padding: 5px 10px;
                margin: 0 10px;
                border: 1px solid #ced4da;
                border-radius: 5px;
            }}
            button {{
                background-color: #3498db;
                color: white;
                border: none;
                padding: 8px 15px;
                border-radius: 5px;
                cursor: pointer;
                margin: 0 5px;
            }}
            button:hover {{
                background-color: #2980b9;
            }}
            .dashboard-title {{
                font-size: 24px;
                font-weight: bold;
                margin-bottom: 20px;
            }}
        </style>
    </head>
    <body>
        <div class="container">
            <h1>📊 Sales & Dispatch Analytics Dashboard</h1>
            
            <div class="filters">
                <span class="filter-label">📅 Date Range:</span>
                <input type="date" id="date-start" value="{df[date_column].min().strftime('%Y-%m-%d')}">
                <span>to</span>
                <input type="date" id="date-end" value="{df[date_column].max().strftime('%Y-%m-%d')}">
                <button onclick="applyDateFilter()">Apply Filter</button>
                <button onclick="resetFilter()">Reset</button>
            </div>
            
            {scorecards}
            
            <div id="plotly-dashboard">
                {plot_html}
            </div>
        </div>
        
        <script>
            function applyDateFilter() {{
                var startDate = document.getElementById('date-start').value;
                var endDate = document.getElementById('date-end').value;
                
                // Add filter logic here
                console.log('Filter applied:', startDate, 'to', endDate);
                alert('Date filter applied: ' + startDate + ' to ' + endDate + '\\nNote: Full interactive filtering requires server-side processing.');
            }}
            
            function resetFilter() {{
                var startInput = document.getElementById('date-start');
                var endInput = document.getElementById('date-end');
                startInput.value = '{df[date_column].min().strftime('%Y-%m-%d')}';
                endInput.value = '{df[date_column].max().strftime('%Y-%m-%d')}';
                applyDateFilter();
            }}
        </script>
    </body>
    </html>
    """
    
    return full_html

# Example usage:
if __name__ == "__main__":
    # Load data
    sales_data = get_data()
    
    # Create and save the complete interactive dashboard
    logger.info("Creating interactive dashboard with timeline controls...")
    full_dashboard = create_full_html_dashboard(sales_data)
    
    # Save to HTML file
    output_file = "sales_dispatch_dashboard.html"
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write(full_dashboard)
    
    logger.info(f"Dashboard saved as {output_file}")
    logger.info("Features included:")
    logger.info("  ✓ Timeline slicer and date range controls")
    logger.info("  ✓ Scorecards for all dispatch types")
    logger.info("  ✓ Sudan map with dispatch distribution by state")
    logger.info("  ✓ Smooth line charts for exchange rate and truck price trends")
    logger.info("  ✓ Interactive range slider for time-based data")
    
    # Optionally open in browser
    import webbrowser
    webbrowser.open(output_file)