import pandas as pd
from pathlib import Path
import logging

# =========================================================
# LOGGING CONFIGURATION
# =========================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

logger = logging.getLogger(__name__)

# =========================================================
# SAFE SCHEDULE DECORATOR
# =========================================================

def schedule():
    def decorator(func):
        return func
    return decorator

# =========================================================
# BASE DIRECTORY
# =========================================================

BASE_DIR = Path(__file__).resolve().parent

# =========================================================
# DATA LOADING FUNCTION
# =========================================================

@schedule()
def get_data():

    try:

        logger.info("Starting data load process...")

        # =================================================
        # POSSIBLE FILE LOCATIONS
        # =================================================

        possible_files = [

            # Recommended location
            BASE_DIR / "data" / "Sales Data.xlsx",

            # Same folder as app.py
            BASE_DIR / "Sales Data.xlsx",

            # Plotly cloud common path
            Path("/mount/src/project/data/Sales Data.xlsx"),
        ]

        file_to_load = None

        # =================================================
        # SEARCH FOR FILE
        # =================================================

        for file_path in possible_files:

            logger.info(f"Checking file: {file_path}")

            if file_path.exists():

                file_to_load = file_path

                logger.info(f"Found Excel file: {file_to_load}")

                break

        # =================================================
        # FILE NOT FOUND
        # =================================================

        if not file_to_load:

            logger.error("Sales Data.xlsx not found")

            # Return empty dataframe safely
            return pd.DataFrame()

        # =================================================
        # LOAD EXCEL FILE
        # =================================================

        logger.info("Loading Excel file...")

        df = pd.read_excel(
            file_to_load,
            sheet_name=0,
            engine="openpyxl"
        )

        logger.info(
            f"Raw data loaded successfully: "
            f"{df.shape[0]} rows, "
            f"{df.shape[1]} columns"
        )

        logger.info(f"Columns found: {list(df.columns)}")

        # =================================================
        # REMOVE EMPTY ROWS
        # =================================================

        df = df.dropna(how='all')

        # =================================================
        # DATE CONVERSION
        # =================================================

        if 'Despatch Date' in df.columns:

            df['Despatch Date'] = pd.to_datetime(
                df['Despatch Date'],
                errors='coerce'
            )

            logger.info("Despatch Date converted to datetime")

        # =================================================
        # NUMERIC COLUMNS
        # =================================================

        numeric_cols = [

            'TotalDespatch in Truck',
            'TotalDespatch in Train',
            'TotalDespatch in Bulker',
            'TotalDespatch in Clinker',
            ' Trucks',
            ' Train',
            ' Bulck Cement',
            '  (60% of truck sacks )',
            'Exchange rate'
        ]

        for col in numeric_cols:

            if col in df.columns:

                df[col] = pd.to_numeric(
                    df[col],
                    errors='coerce'
                )

                logger.info(f"Converted numeric column: {col}")

        # =================================================
        # TEXT CLEANUP
        # =================================================

        text_cols = [

            'Month',
            'Customer Code',
            'Customer Name',
            'State'
        ]

        for col in text_cols:

            if col in df.columns:

                df[col] = (
                    df[col]
                    .fillna('Unknown')
                    .astype(str)
                    .str.strip()
                )

                logger.info(f"Cleaned text column: {col}")

        # =================================================
        # SORT BY DATE
        # =================================================

        if 'Despatch Date' in df.columns:

            df = df.sort_values(
                by='Despatch Date',
                na_position='last'
            ).reset_index(drop=True)

            logger.info("Data sorted by Despatch Date")

        # =================================================
        # FINAL LOGGING
        # =================================================

        logger.info(
            f"Final dataset: "
            f"{df.shape[0]} rows, "
            f"{df.shape[1]} columns"
        )

        logger.info(f"Data types:\n{df.dtypes}")

        # =================================================
        # RETURN DATAFRAME
        # =================================================

        return df

    # =====================================================
    # ERROR HANDLING
    # =====================================================

    except Exception as e:

        logger.exception(
            f"Critical error in get_data: {str(e)}"
        )

        # Never crash production app
        return pd.DataFrame()