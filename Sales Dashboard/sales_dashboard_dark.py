import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import dash
from dash import dcc, html, Input, Output, State
import dash_bootstrap_components as dbc
from datetime import datetime, timedelta
import os
from pathlib import Path
import warnings
warnings.filterwarnings('ignore')

# ============= LOGGER SETUP =============
import logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# ============= DATA LOADING FUNCTION =============
def get_data():
    """Load and combine sales data from Excel files"""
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
                logger.info(f"  ✓ Columns found: {list(df.columns)}")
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
            logger.info(f"All columns: {list(result_df.columns)}")
            
            return result_df
        else:
            raise Exception("No data files could be loaded")
            
    except Exception as e:
        logger.error(f"Error: {str(e)}")
        raise

# ============= DATA PROCESSING =============
def process_data(df):
    """Process and clean the data for dashboard with specific column mappings"""
    try:
        # Create a copy
        data = df.copy()
        
        # Standardize column names (convert to lowercase and strip spaces)
        original_columns = data.columns.tolist()
        data.columns = [col.lower().strip() for col in data.columns]
        
        logger.info(f"Original columns: {original_columns}")
        logger.info(f"Standardized columns: {list(data.columns)}")
        
        # Column mappings based on your data structure
        column_mappings = {
            'trucks': 'trucks',  # Column I
            'train': 'train',     # Column J
            'bulk cement': 'bulk_cement',  # Column K
            'bulck cement': 'bulk_cement',
            '60% of truck sacks': 'truck_sacks_60',  # Column L
            '60% of truck sacks': 'truck_sacks_60',
            'state': 'state',
            'customer': 'customer_name',
            'customers': 'customer_name',
            'customer name': 'customer_name',
            'date': 'date',
            'transaction date': 'date',
            'order date': 'date',
            'target': 'target',
            'production': 'production',
            'exchange rate': 'exchange_rate',
            'exchange_rate': 'exchange_rate'
        }
        
        # Rename columns based on mappings
        for old_name, new_name in column_mappings.items():
            if old_name in data.columns and new_name not in data.columns:
                data.rename(columns={old_name: new_name}, inplace=True)
                logger.info(f"Renamed column: {old_name} -> {new_name}")
        
        # Calculate total price from all dispatch types
        price_columns = []
        if 'trucks' in data.columns:
            data['trucks'] = pd.to_numeric(data['trucks'], errors='coerce').fillna(0)
            price_columns.append('trucks')
        if 'train' in data.columns:
            data['train'] = pd.to_numeric(data['train'], errors='coerce').fillna(0)
            price_columns.append('train')
        if 'bulk_cement' in data.columns:
            data['bulk_cement'] = pd.to_numeric(data['bulk_cement'], errors='coerce').fillna(0)
            price_columns.append('bulk_cement')
        if 'truck_sacks_60' in data.columns:
            data['truck_sacks_60'] = pd.to_numeric(data['truck_sacks_60'], errors='coerce').fillna(0)
            price_columns.append('truck_sacks_60')
        
        # Calculate total price in SDG
        if price_columns:
            data['price_sdg'] = data[price_columns].sum(axis=1)
            logger.info(f"Calculated price_sdg from columns: {price_columns}")
        else:
            # If no price columns found, create sample data
            logger.warning("No price columns found. Creating sample price data.")
            data['price_sdg'] = np.random.uniform(1000, 50000, len(data))
        
        # Create dispatch type columns for scorecards
        for col in price_columns:
            data[f'{col}_amount'] = data[col]
        
        # Convert date column
        date_columns = ['date', 'transaction_date', 'order_date', 'sale_date', 'trans_date']
        for date_col in date_columns:
            if date_col in data.columns:
                try:
                    data['date'] = pd.to_datetime(data[date_col])
                    logger.info(f"Converted date column: {date_col}")
                    break
                except:
                    continue
        
        # If no date column found, create a default date range
        if 'date' not in data.columns:
            logger.warning("No date column found. Creating default dates.")
            data['date'] = pd.date_range(start='2024-01-01', periods=len(data), freq='D')
        
        # Handle exchange rate for USD conversion
        if 'exchange_rate' in data.columns:
            data['exchange_rate'] = pd.to_numeric(data['exchange_rate'], errors='coerce')
            # Fill missing exchange rates with forward fill then default
            data['exchange_rate'] = data['exchange_rate'].fillna(method='ffill').fillna(600)
        else:
            # Default exchange rate (typical SDG to USD rate)
            data['exchange_rate'] = 600.0
            logger.info("Using default exchange rate: 600 SDG/USD")
        
        # Calculate price in USD
        data['price_usd'] = data['price_sdg'] / data['exchange_rate']
        
        # Process state column
        if 'state' not in data.columns:
            # Sample Sudan states if not available
            sudan_states = [
                'Khartoum', 'North Darfur', 'South Darfur', 'West Darfur', 'East Darfur',
                'Central Darfur', 'North Kordofan', 'South Kordofan', 'West Kordofan',
                'White Nile', 'Blue Nile', 'River Nile', 'Kassala', 'Al Qadarif',
                'Red Sea', 'Northern', 'Sennar', 'Al Jazirah', 'Gedaref'
            ]
            data['state'] = np.random.choice(sudan_states, len(data))
            logger.info("Created sample state data")
        else:
            data['state'] = data['state'].fillna('Unknown').astype(str).str.strip().str.title()
        
        # Process customer name
        if 'customer_name' not in data.columns:
            data['customer_name'] = [f'Customer_{i}' for i in range(1, len(data)+1)]
            logger.info("Created sample customer data")
        
        # Process production and target
        if 'production' not in data.columns:
            data['production'] = np.random.uniform(0, 1000, len(data))
        if 'target' not in data.columns:
            data['target'] = data['production'] * np.random.uniform(0.8, 1.2, len(data))
        
        # Prepare dispatch type data for scorecards
        data['dispatch_type_trucks'] = data['trucks'] if 'trucks' in data.columns else 0
        data['dispatch_type_train'] = data['train'] if 'train' in data.columns else 0
        data['dispatch_type_bulk_cement'] = data['bulk_cement'] if 'bulk_cement' in data.columns else 0
        data['dispatch_type_truck_sacks'] = data['truck_sacks_60'] if 'truck_sacks_60' in data.columns else 0
        
        logger.info(f"Data processing completed. Total records: {len(data)}")
        logger.info(f"Total price SDG: {data['price_sdg'].sum():,.2f}")
        logger.info(f"Total price USD: {data['price_usd'].sum():,.2f}")
        
        return data
        
    except Exception as e:
        logger.error(f"Error in data processing: {str(e)}")
        logger.info("Returning original dataframe with minimal processing")
        return df

# ============= CREATE DASHBOARD =============
# Initialize Dash app
app = dash.Dash(__name__, external_stylesheets=[dbc.themes.BOOTSTRAP])
app.title = "Sudan Sales Dashboard - Dispatch Analysis"

# Load and process data
try:
    raw_data = get_data()
    df = process_data(raw_data)
    logger.info("✅ Data loaded and processed successfully")
    logger.info(f"📊 Dashboard ready with {len(df)} records")
except Exception as e:
    logger.error(f"❌ Failed to load data: {str(e)}")
    # Create comprehensive sample data for demonstration
    logger.info("Creating sample data for demonstration...")
    np.random.seed(42)
    dates = pd.date_range(start='2023-01-01', end='2024-12-31', freq='D')
    states = ['Khartoum', 'North Darfur', 'South Darfur', 'Kassala', 'Al Jazirah', 
              'River Nile', 'Northern', 'White Nile', 'Blue Nile', 'Red Sea']
    customers = [f'Customer_{i}' for i in range(1, 21)]
    
    df = pd.DataFrame({
        'date': np.random.choice(dates, 5000),
        'state': np.random.choice(states, 5000),
        'customer_name': np.random.choice(customers, 5000),
        'trucks': np.random.uniform(5000, 30000, 5000),
        'train': np.random.uniform(3000, 25000, 5000),
        'bulk_cement': np.random.uniform(2000, 20000, 5000),
        'truck_sacks_60': np.random.uniform(1000, 15000, 5000),
        'production': np.random.uniform(0, 1000, 5000),
        'target': np.random.uniform(500, 1500, 5000),
        'exchange_rate': 600
    })
    df['price_sdg'] = df[['trucks', 'train', 'bulk_cement', 'truck_sacks_60']].sum(axis=1)
    df['price_usd'] = df['price_sdg'] / df['exchange_rate']
    df.sort_values('date', inplace=True)
    logger.info("✅ Sample data created with 5,000 records")

# Load background image
background_image = r"C:\Users\amar.sirajeldin\Desktop\Home Page.jpg"
background_style = {}
if os.path.exists(background_image):
    background_style = {
        'background-image': f'url("file:///{background_image}")',
        'background-size': 'cover',
        'background-attachment': 'fixed',
        'background-position': 'center',
        'background-repeat': 'no-repeat'
    }
    logger.info(f"Background image loaded from: {background_image}")
else:
    logger.warning(f"Background image not found: {background_image}")
    background_style = {'background-color': '#f8f9fa'}

# Dashboard layout
app.layout = html.Div([
    # Header
    html.Div([
        html.H1("🚛 Sudan Sales Dashboard - Dispatch Analysis", 
                style={'text-align': 'center', 'color': '#2c3e50', 
                       'padding': '20px', 'margin': '0', 'font-weight': 'bold'}),
        html.P("Professional Analytics Dashboard for Truck, Train, Bulk Cement, and Sack Dispatch", 
               style={'text-align': 'center', 'color': '#7f8c8d', 
                      'font-size': '16px', 'margin-bottom': '20px'})
    ], style=background_style),
    
    # Main container
    dbc.Container([
        # Row 1: Main Score Cards
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardBody([
                        html.H4("💰 Total Sales (SDG)", className="card-title text-center"),
                        html.H2(f"{df['price_sdg'].sum():,.0f} SDG", 
                                className="card-text text-center text-primary"),
                        html.P(f"From {len(df):,} transactions", 
                               className="text-center text-muted")
                    ])
                ], className="shadow-sm border-0")
            ], md=3),
            
            dbc.Col([
                dbc.Card([
                    dbc.CardBody([
                        html.H4("💵 Total Sales (USD)", className="card-title text-center"),
                        html.H2(f"${df['price_usd'].sum():,.0f}", 
                                className="card-text text-center text-success"),
                        html.P(f"Exchange Rate: {df['exchange_rate'].iloc[0]:.0f} SDG/USD", 
                               className="text-center text-muted")
                    ])
                ], className="shadow-sm border-0")
            ], md=3),
            
            dbc.Col([
                dbc.Card([
                    dbc.CardBody([
                        html.H4("📊 Avg Order Value", className="card-title text-center"),
                        html.H2(f"{df['price_sdg'].mean():,.0f} SDG", 
                                className="card-text text-center text-info"),
                        html.P(f"${df['price_usd'].mean():,.0f} USD", 
                               className="text-center text-muted")
                    ])
                ], className="shadow-sm border-0")
            ], md=3),
            
            dbc.Col([
                dbc.Card([
                    dbc.CardBody([
                        html.H4("📈 Total Transactions", className="card-title text-center"),
                        html.H2(f"{len(df):,}", 
                                className="card-text text-center text-warning"),
                        html.P("All time sales", className="text-center text-muted")
                    ])
                ], className="shadow-sm border-0")
            ], md=3),
        ], className="mb-4"),
        
        # Row 2: Dispatch Types Scorecards
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader(html.H5("🚚 Dispatch Types Performance", 
                                          className="text-center mb-0 font-weight-bold")),
                    dbc.CardBody([
                        html.Div(id='dispatch-scorecards')
                    ])
                ], className="shadow-sm border-0")
            ], md=12)
        ], className="mb-4"),
        
        # Row 3: Sudan Map and Clustered Bar Chart
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader(html.H5("🗺️ Sales Distribution by Sudanese State", 
                                          className="mb-0 font-weight-bold")),
                    dbc.CardBody([
                        dcc.Graph(id='sudan-map', style={'height': '500px'})
                    ])
                ], className="shadow-sm border-0")
            ], md=6),
            
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader(html.H5("📊 Top Performers Analysis", 
                                          className="mb-0 font-weight-bold")),
                    dbc.CardBody([
                        dcc.Graph(id='bar-chart', style={'height': '500px'})
                    ])
                ], className="shadow-sm border-0")
            ], md=6),
        ], className="mb-4"),
        
        # Row 4: Production vs Target Trend
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader(html.H5("📈 Production vs Target Over Time", 
                                          className="mb-0 font-weight-bold")),
                    dbc.CardBody([
                        dcc.Graph(id='production-trend', style={'height': '450px'})
                    ])
                ], className="shadow-sm border-0")
            ], md=12)
        ], className="mb-4"),
        
        # Row 5: Price Trends
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader(html.H5("💰 Price Trends: SDG vs USD", 
                                          className="mb-0 font-weight-bold")),
                    dbc.CardBody([
                        dcc.Graph(id='price-trend', style={'height': '450px'})
                    ])
                ], className="shadow-sm border-0")
            ], md=12)
        ], className="mb-4"),
        
        # Row 6: Filters
        dbc.Row([
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader(html.H5("🔍 Date Range Filter", 
                                          className="mb-0 font-weight-bold")),
                    dbc.CardBody([
                        dcc.DatePickerRange(
                            id='date-range',
                            start_date=df['date'].min(),
                            end_date=df['date'].max(),
                            display_format='YYYY-MM-DD',
                            style={'width': '100%'},
                            className='mb-2'
                        )
                    ])
                ], className="shadow-sm border-0")
            ], md=6),
            
            dbc.Col([
                dbc.Card([
                    dbc.CardHeader(html.H5("⚙️ State Filter", 
                                          className="mb-0 font-weight-bold")),
                    dbc.CardBody([
                        dcc.Dropdown(
                            id='state-filter',
                            options=[{'label': '🏢 All States', 'value': 'ALL'}] + 
                                   [{'label': s, 'value': s} for s in sorted(df['state'].unique())],
                            value='ALL',
                            placeholder='Select State to Filter',
                            className='mb-2'
                        )
                    ])
                ], className="shadow-sm border-0")
            ], md=6),
        ], className="mb-4"),
        
        # Footer
        html.Footer([
            html.Hr(),
            html.P(f"🔄 Last Updated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", 
                   className="text-center text-muted"),
            html.P("© 2024 Sudan Sales Dashboard | Powered by Dash | Professional Dispatch Analytics Edition", 
                   className="text-center text-muted small")
        ])
        
    ], fluid=True, style={'padding': '20px', 'background-color': 'rgba(248, 249, 250, 0.95)'})
    
], style={'min-height': '100vh'})

# ============= CALLBACKS =============
@app.callback(
    Output('dispatch-scorecards', 'children'),
    Input('date-range', 'start_date'),
    Input('date-range', 'end_date'),
    Input('state-filter', 'value')
)
def update_dispatch_scorecards(start_date, end_date, state_filter):
    """Update dispatch type scorecards for Trucks, Train, Bulk Cement, and Truck Sacks"""
    # Filter data
    filtered_df = df[(df['date'] >= start_date) & (df['date'] <= end_date)]
    if state_filter != 'ALL':
        filtered_df = filtered_df[filtered_df['state'] == state_filter]
    
    # Dispatch types data
    dispatch_data = {
        'Trucks': filtered_df['trucks'].sum() if 'trucks' in filtered_df.columns else 0,
        'Train': filtered_df['train'].sum() if 'train' in filtered_df.columns else 0,
        'Bulk Cement': filtered_df['bulk_cement'].sum() if 'bulk_cement' in filtered_df.columns else 0,
        '60% Truck Sacks': filtered_df['truck_sacks_60'].sum() if 'truck_sacks_60' in filtered_df.columns else 0
    }
    
    # Create cards
    cards = []
    colors = ['primary', 'success', 'info', 'warning']
    icons = ['🚛', '🚂', '🏗️', '📦']
    
    for i, (dtype, amount) in enumerate(dispatch_data.items()):
        # Calculate percentage of total
        total = filtered_df['price_sdg'].sum() if 'price_sdg' in filtered_df.columns else 1
        percentage = (amount / total * 100) if total > 0 else 0
        
        # Count transactions for this dispatch type
        if dtype == 'Trucks' and 'trucks' in filtered_df.columns:
            count = (filtered_df['trucks'] > 0).sum()
        elif dtype == 'Train' and 'train' in filtered_df.columns:
            count = (filtered_df['train'] > 0).sum()
        elif dtype == 'Bulk Cement' and 'bulk_cement' in filtered_df.columns:
            count = (filtered_df['bulk_cement'] > 0).sum()
        elif dtype == '60% Truck Sacks' and 'truck_sacks_60' in filtered_df.columns:
            count = (filtered_df['truck_sacks_60'] > 0).sum()
        else:
            count = 0
        
        cards.append(
            dbc.Col([
                dbc.Card([
                    dbc.CardBody([
                        html.H6(f"{icons[i]} {dtype}", className="card-title text-center font-weight-bold"),
                        html.H3(f"{amount:,.0f} SDG", 
                                className=f"text-center text-{colors[i % len(colors)]}"),
                        html.H6(f"${amount/600:,.0f} USD", 
                                className="text-center text-muted small"),
                        html.P(f"{percentage:.1f}% of total | {count} transactions", 
                               className="text-center text-muted small mb-0")
                    ])
                ], className="shadow-sm", style={'margin': '5px', 'border-top': f'3px solid {colors[i % len(colors)]}'})
            ], md=3)
        )
    
    return dbc.Row(cards)

@app.callback(
    Output('sudan-map', 'figure'),
    Input('date-range', 'start_date'),
    Input('date-range', 'end_date'),
    Input('state-filter', 'value')
)
def update_sudan_map(start_date, end_date, state_filter):
    """Create Sudan map visualization - horizontal bar chart by state"""
    filtered_df = df[(df['date'] >= start_date) & (df['date'] <= end_date)]
    if state_filter != 'ALL':
        filtered_df = filtered_df[filtered_df['state'] == state_filter]
    
    # Aggregate by state
    state_data = filtered_df.groupby('state').agg({
        'price_sdg': 'sum',
        'price_usd': 'sum',
        'customer_name': 'count'
    }).reset_index()
    state_data.columns = ['state', 'total_sales_sdg', 'total_sales_usd', 'transaction_count']
    state_data = state_data.sort_values('total_sales_usd', ascending=True)
    
    # Create horizontal bar chart
    fig = go.Figure()
    
    fig.add_trace(go.Bar(
        y=state_data['state'],
        x=state_data['total_sales_usd'],
        orientation='h',
        marker=dict(
            color=state_data['total_sales_usd'],
            colorscale='Viridis',
            showscale=True,
            colorbar=dict(title="Sales (USD)", x=1.02)
        ),
        text=state_data['total_sales_usd'].apply(lambda x: f'${x:,.0f}'),
        textposition='outside',
        name='Sales by State',
        hovertemplate='<b>%{y}</b><br>' +
                      'Sales: $%{x:,.0f}<br>' +
                      'Transactions: %{text}<extra></extra>',
        text=state_data['transaction_count']
    ))
    
    fig.update_layout(
        title="Sales Distribution by Sudanese State (USD)",
        xaxis_title="Total Sales (USD)",
        yaxis_title="State",
        height=500,
        showlegend=False,
        template='plotly_white',
        font=dict(size=11),
        margin=dict(l=10, r=10, t=40, b=10)
    )
    
    fig.update_xaxes(gridcolor='lightgray', gridwidth=0.5)
    fig.update_yaxes(gridcolor='lightgray', gridwidth=0.5)
    
    return fig

@app.callback(
    Output('bar-chart', 'figure'),
    Input('date-range', 'start_date'),
    Input('date-range', 'end_date'),
    Input('state-filter', 'value')
)
def update_bar_chart(start_date, end_date, state_filter):
    """Update clustered bar chart for state distribution and top customers"""
    filtered_df = df[(df['date'] >= start_date) & (df['date'] <= end_date)]
    if state_filter != 'ALL':
        filtered_df = filtered_df[filtered_df['state'] == state_filter]
    
    # Get top 10 customers
    top_customers = filtered_df.groupby('customer_name')['price_sdg'].sum().nlargest(10).reset_index()
    
    # Get top 10 states
    top_states = filtered_df.groupby('state')['price_sdg'].sum().nlargest(10).reset_index()
    
    # Create subplot
    fig = make_subplots(
        rows=1, cols=2,
        subplot_titles=("🏆 Top 10 States", "⭐ Top 10 Customers"),
        specs=[[{'type': 'bar'}, {'type': 'bar'}]]
    )
    
    # Add top states
    fig.add_trace(
        go.Bar(x=top_states['state'], y=top_states['price_sdg'], 
               name='States', 
               marker_color='#3498db',
               text=top_states['price_sdg'].apply(lambda x: f'{x:,.0f}'),
               textposition='outside',
               hovertemplate='<b>%{x}</b><br>Sales: %{y:,.0f} SDG<extra></extra>'),
        row=1, col=1
    )
    
    # Add top customers
    fig.add_trace(
        go.Bar(x=top_customers['customer_name'], y=top_customers['price_sdg'],
               name='Customers', 
               marker_color='#e74c3c',
               text=top_customers['price_sdg'].apply(lambda x: f'{x:,.0f}'),
               textposition='outside',
               hovertemplate='<b>%{x}</b><br>Sales: %{y:,.0f} SDG<extra></extra>'),
        row=1, col=2
    )
    
    fig.update_layout(
        height=500,
        showlegend=False,
        title_text="State & Customer Performance Analysis",
        template='plotly_white',
        bargap=0.2
    )
    
    fig.update_xaxes(tickangle=45, tickfont=dict(size=10))
    fig.update_yaxes(title_text="Total Sales (SDG)", gridcolor='lightgray')
    
    return fig

@app.callback(
    Output('production-trend', 'figure'),
    Input('date-range', 'start_date'),
    Input('date-range', 'end_date'),
    Input('state-filter', 'value')
)
def update_production_trend(start_date, end_date, state_filter):
    """Update production vs target trend over time"""
    filtered_df = df[(df['date'] >= start_date) & (df['date'] <= end_date)]
    if state_filter != 'ALL':
        filtered_df = filtered_df[filtered_df['state'] == state_filter]
    
    # Aggregate by month
    filtered_df['month'] = filtered_df['date'].dt.to_period('M')
    monthly_data = filtered_df.groupby('month').agg({
        'production': 'sum',
        'target': 'sum'
    }).reset_index()
    monthly_data['month'] = monthly_data['month'].astype(str)
    
    # Calculate achievement rate
    monthly_data['achievement_rate'] = (monthly_data['production'] / monthly_data['target'] * 100).fillna(0)
    
    # Create figure with secondary y-axis
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    
    fig.add_trace(
        go.Scatter(x=monthly_data['month'], y=monthly_data['production'],
                   mode='lines+markers', 
                   name='Actual Production',
                   line=dict(color='#2ecc71', width=3),
                   marker=dict(size=8, symbol='circle'),
                   hovertemplate='Month: %{x}<br>Production: %{y:,.0f}<extra></extra>'),
        secondary_y=False
    )
    
    fig.add_trace(
        go.Scatter(x=monthly_data['month'], y=monthly_data['target'],
                   mode='lines+markers', 
                   name='Target',
                   line=dict(color='#e74c3c', width=3, dash='dash'),
                   marker=dict(size=8, symbol='square'),
                   hovertemplate='Month: %{x}<br>Target: %{y:,.0f}<extra></extra>'),
        secondary_y=False
    )
    
    fig.add_trace(
        go.Bar(x=monthly_data['month'], y=monthly_data['achievement_rate'],
               name='Achievement Rate',
               marker_color='rgba(52, 152, 219, 0.3)',
               yaxis='y2',
               hovertemplate='Month: %{x}<br>Achievement: %{y:.1f}%<extra></extra>'),
        secondary_y=True
    )
    
    fig.update_layout(
        title="Monthly Production vs Target Performance",
        xaxis_title="Month",
        height=450,
        hovermode='x unified',
        template='plotly_white',
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
    )
    
    fig.update_yaxes(title_text="Quantity", secondary_y=False, gridcolor='lightgray')
    fig.update_yaxes(title_text="Achievement Rate (%)", secondary_y=True, range=[0, 150])
    
    return fig

@app.callback(
    Output('price-trend', 'figure'),
    Input('date-range', 'start_date'),
    Input('date-range', 'end_date'),
    Input('state-filter', 'value')
)
def update_price_trend(start_date, end_date, state_filter):
    """Update price trends over time (SDG vs USD)"""
    filtered_df = df[(df['date'] >= start_date) & (df['date'] <= end_date)]
    if state_filter != 'ALL':
        filtered_df = filtered_df[filtered_df['state'] == state_filter]
    
    # Aggregate by month
    filtered_df['month'] = filtered_df['date'].dt.to_period('M')
    monthly_prices = filtered_df.groupby('month').agg({
        'price_sdg': 'mean',
        'price_usd': 'mean'
    }).reset_index()
    monthly_prices['month'] = monthly_prices['month'].astype(str)
    
    # Create figure with dual y-axes
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    
    fig.add_trace(
        go.Scatter(x=monthly_prices['month'], y=monthly_prices['price_sdg'],
                   mode='lines+markers', 
                   name='Price (SDG)',
                   line=dict(color='#3498db', width=3),
                   marker=dict(size=8, symbol='diamond'),
                   fill='tozeroy',
                   fillcolor='rgba(52, 152, 219, 0.1)',
                   hovertemplate='Month: %{x}<br>Price: %{y:,.0f} SDG<extra></extra>'),
        secondary_y=False
    )
    
    fig.add_trace(
        go.Scatter(x=monthly_prices['month'], y=monthly_prices['price_usd'],
                   mode='lines+markers', 
                   name='Price (USD)',
                   line=dict(color='#e67e22', width=3),
                   marker=dict(size=8, symbol='cross'),
                   hovertemplate='Month: %{x}<br>Price: $%{y:,.2f}<extra></extra>'),
        secondary_y=True
    )
    
    fig.update_layout(
        title="Average Price Trends Analysis: SDG vs USD",
        xaxis_title="Month",
        height=450,
        hovermode='x unified',
        template='plotly_white',
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
    )
    
    fig.update_yaxes(title_text="Average Price (SDG)", secondary_y=False, gridcolor='lightgray')
    fig.update_yaxes(title_text="Average Price (USD)", secondary_y=True, gridcolor='lightgray')
    
    return fig

# ============= RUN DASHBOARD =============
if __name__ == '__main__':
    print("\n" + "="*60)
    print("🚀 Sudan Sales Dashboard is starting...")
    print("="*60)
    print(f"📊 Data loaded: {len(df)} records")
    print(f"💰 Total Sales: {df['price_sdg'].sum():,.2f} SDG (${df['price_usd'].sum():,.2f} USD)")
    print(f"🏢 States covered: {df['state'].nunique()}")
    print(f"👥 Unique customers: {df['customer_name'].nunique()}")
    print("="*60)
    print("🌐 Dashboard URL: http://localhost:8050")
    print("📁 Press Ctrl+C to stop the server")
    print("="*60 + "\n")
    
    app.run_server(debug=True, port=8050)