from shiny import App, reactive, render, ui
from shinyswatch import theme
import pandas as pd
import requests
import os
from io import BytesIO
from datetime import datetime

from dotenv import load_dotenv

_ = load_dotenv()


SHAREPOINT_COMMON_CONFIG = {
    "tenant_id": os.getenv("AZURE_TENANT_ID", "YOUR_TENANT_ID"),
    "client_id": os.getenv("AZURE_CLIENT_ID", "YOUR_CLIENT_ID"),
    "client_secret": os.getenv("AZURE_CLIENT_SECRET", "YOUR_CLIENT_SECRET"),
    "site_url": os.getenv(
        "SHAREPOINT_SITE_URL",
        "https://yourtenant.sharepoint.com/sites/yoursite",
    ),
}

SHOWERS_CONFIG = {
    **SHAREPOINT_COMMON_CONFIG,
    "excel_file_path": os.getenv(
        "SHAREPOINT_SHOWERS_EXCEL_FILE_PATH",
        "/Shared Documents/waiver_submissions.xlsx",
    ),
    "worksheet_name": os.getenv("SHAREPOINT_SHOWERS_WORKSHEET_NAME", "Sheet1"),
}

BICYCLE_CONFIG = {
    **SHAREPOINT_COMMON_CONFIG,
    "excel_file_path": os.getenv(
        "SHAREPOINT_BICYCLE_EXCEL_FILE_PATH",
        "/Bicycle/Bicycle_Waivers.xlsx",
    ),
    "worksheet_name": os.getenv("SHAREPOINT_BICYCLE_WORKSHEET_NAME", "WaiverData"),
}


def get_access_token() -> str | None:
    token_url = (
        "https://login.microsoftonline.com/"
        f"{SHAREPOINT_COMMON_CONFIG['tenant_id']}/oauth2/v2.0/token"
    )
    headers = {"Content-Type": "application/x-www-form-urlencoded"}
    data = {
        "client_id": SHAREPOINT_COMMON_CONFIG["client_id"],
        "client_secret": SHAREPOINT_COMMON_CONFIG["client_secret"],
        "scope": "https://graph.microsoft.com/.default",
        "grant_type": "client_credentials",
    }
    try:
        r = requests.post(token_url, headers=headers, data=data)
        r.raise_for_status()
        return r.json().get("access_token")
    except Exception as e:
        print(f"Error obtaining access token: {e}")
        return None


def get_site_id() -> str | None:
    access_token = get_access_token()
    if not access_token:
        return None

    site_url_parts = (
        SHAREPOINT_COMMON_CONFIG["site_url"].replace("https://", "").split("/")
    )
    hostname = site_url_parts[0]
    site_path = "/".join(site_url_parts[1:]) if len(site_url_parts) > 1 else ""

    headers = {"Authorization": f"Bearer {access_token}"}
    try:
        if site_path:
            url = f"https://graph.microsoft.com/v1.0/sites/" f"{hostname}:/{site_path}"
        else:
            url = f"https://graph.microsoft.com/v1.0/sites/{hostname}"
        r = requests.get(url, headers=headers)
        r.raise_for_status()
        return r.json().get("id")
    except Exception as e:
        print(f"Error getting site id: {e}")
        return None


def get_excel_file_id(site_id: str, config: dict) -> str | None:
    access_token = get_access_token()
    if not access_token or not site_id:
        return None
    headers = {"Authorization": f"Bearer {access_token}"}
    file_path = config["excel_file_path"].lstrip("/")
    if not file_path:
        return None
    try:
        url = (
            f"https://graph.microsoft.com/v1.0/sites/{site_id}/drive/root:/"
            f"{file_path}"
        )
        r = requests.get(url, headers=headers)
        r.raise_for_status()
        return r.json().get("id")
    except Exception as e:
        print(f"Error getting Excel file id: {e}")
        return None


def download_excel_as_dataframe(config: dict) -> pd.DataFrame:
    if config == BICYCLE_CONFIG:
        expected_cols = [
            "Name",
            "Date",
            "Language",
            "Timestamp", 
            "Screenshot_File",
        ]
    else:
        expected_cols = [
            "Submission Date",
            "Full Name",
            "Initials",
            "Minor Names",
            "Signature Date",
            "Language",
            "Screenshot File",
        ]
    access_token = get_access_token()
    site_id = get_site_id()
    if not access_token or not site_id:
        return pd.DataFrame(columns=expected_cols)
    file_id = get_excel_file_id(site_id, config)
    if not file_id:
        return pd.DataFrame(columns=expected_cols)

    headers = {"Authorization": f"Bearer {access_token}"}
    try:
        url = (
            f"https://graph.microsoft.com/v1.0/sites/{site_id}/drive/items/"
            f"{file_id}/content"
        )
        r = requests.get(url, headers=headers)
        r.raise_for_status()
        with BytesIO(r.content) as bio:
            df = pd.read_excel(
                bio,
                sheet_name=config["worksheet_name"],
            )
        for col in expected_cols:
            if col not in df.columns:
                df[col] = pd.NA
        if "Signature Date" in df.columns:
            df["Signature Date"] = pd.to_datetime(df["Signature Date"], errors="coerce")
        if "Submission Date" in df.columns:
            df["Submission Date"] = pd.to_datetime(
                df["Submission Date"], errors="coerce"
            )
        return df[expected_cols]
    except Exception as e:
        print(f"Error downloading/reading Excel: {e}")
        return pd.DataFrame(columns=expected_cols)


app_ui = ui.page_fluid(
    ui.tags.head(
        ui.tags.style(
            """
            .logo {
                max-width: 220px;
                height: auto;
                display: block;
                margin: 0 auto 10px;
            }
            .filters { margin-bottom: 16px; }
            .stats { margin-top: 8px; color: #555; }
            """
        )
    ),
    ui.img(
        src=(
            "https://images.squarespace-cdn.com/content/"
            "5622cd82e4b0501d40689558/2aedb400-89b8-4f93-856f-cd2c7d5385e4/"
            "Hopes_Corner_Logo_Green.png?format=1500w&content-type=image%2Fpng"
        ),
        class_="logo",
    ),
    ui.h3("Signed Waivers — Search & Filter"),
    ui.navset_tab(
        ui.nav_panel(
            "Showers Program",
            ui.div(
                {"class": "filters"},
                ui.layout_columns(
                    ui.input_select(
                        "showers_year", "Year", choices=["All"], selected="All"
                    ),
                    ui.input_text(
                        "showers_q",
                        "Search name or initials",
                        placeholder="Type to filter…",
                    ),
                    ui.input_action_button("showers_refresh", "Refresh"),
                ),
                ui.div({"class": "stats"}, ui.output_text("showers_summary")),
            ),
            ui.output_table("showers_results"),
        ),
        ui.nav_panel(
            "Bicycle Program",
            ui.div(
                {"class": "filters"},
                ui.layout_columns(
                    ui.input_select(
                        "bicycle_year", "Year", choices=["All"], selected="All"
                    ),
                    ui.input_text(
                        "bicycle_q",
                        "Search name or initials",
                        placeholder="Type to filter…",
                    ),
                    ui.input_action_button("bicycle_refresh", "Refresh"),
                ),
                ui.div({"class": "stats"}, ui.output_text("bicycle_summary")),
            ),
            ui.output_table("bicycle_results"),
        ),
    ),
    theme=theme.minty,
)


def server(input, output, session):
    showers_data_cache = reactive.Value(None)
    bicycle_data_cache = reactive.Value(None)

    showers_last_loaded = reactive.Value(None)
    bicycle_last_loaded = reactive.Value(None)

    showers_load_attempted = reactive.Value(False)
    bicycle_load_attempted = reactive.Value(False)

    def load_showers_data():
        print("Attempting to load Showers data from SharePoint...")
        try:
            df = download_excel_as_dataframe(SHOWERS_CONFIG)
            if not df.empty:
                date_col = (
                    "Signature Date"
                    if df["Signature Date"].notna().any()
                    else "Submission Date"
                )
                if date_col in df.columns:
                    df["Year"] = df[date_col].dt.year
                else:
                    df["Year"] = pd.NA
            showers_data_cache.set(df)
            years = (
                sorted([int(y) for y in df["Year"].dropna().unique().tolist()])
                if not df.empty and "Year" in df.columns
                else []
            )
            year_choices = ["All"] + [str(y) for y in years]
            ui.update_select("showers_year", choices=year_choices, selected="All")
            showers_last_loaded.set(datetime.now())
            showers_load_attempted.set(True)
            print(f"Showers data loaded successfully: {len(df)} records")
        except Exception as e:
            print(f"Error loading Showers data: {e}")
            empty_df = pd.DataFrame(
                columns=[
                    "Submission Date",
                    "Full Name",
                    "Initials",
                    "Minor Names",
                    "Signature Date",
                    "Language",
                    "Screenshot File",
                ]
            )
            showers_data_cache.set(empty_df)
            showers_load_attempted.set(True)
            showers_last_loaded.set(datetime.now())

    def load_bicycle_data():
        print("Attempting to load Bicycle data from SharePoint...")
        try:
            df = download_excel_as_dataframe(BICYCLE_CONFIG)
            if not df.empty:
                if "Date" in df.columns:
                    df["Date"] = pd.to_datetime(df["Date"], errors="coerce")
                    df["Year"] = df["Date"].dt.year
                else:
                    df["Year"] = pd.NA
            bicycle_data_cache.set(df)
            years = (
                sorted([int(y) for y in df["Year"].dropna().unique().tolist()])
                if not df.empty and "Year" in df.columns
                else []
            )
            year_choices = ["All"] + [str(y) for y in years]
            ui.update_select("bicycle_year", choices=year_choices, selected="All")
            bicycle_last_loaded.set(datetime.now())
            bicycle_load_attempted.set(True)
            print(f"Bicycle data loaded successfully: {len(df)} records")
        except Exception as e:
            print(f"Error loading Bicycle data: {e}")
            empty_df = pd.DataFrame(
                columns=[
                    "Name",
                    "Date",
                    "Language",
                    "Timestamp",
                    "Screenshot_File",
                ]
            )
            bicycle_data_cache.set(empty_df)
            bicycle_load_attempted.set(True)
            bicycle_last_loaded.set(datetime.now())

    @reactive.Effect
    def _initial_showers_load():
        if not showers_load_attempted.get():
            load_showers_data()

    @reactive.Effect
    @reactive.event(input.showers_refresh)
    def _reload_showers():
        load_showers_data()

    @reactive.Effect
    def _initial_bicycle_load():
        if not bicycle_load_attempted.get():
            load_bicycle_data()

    @reactive.Effect
    @reactive.event(input.bicycle_refresh)
    def _reload_bicycle():
        load_bicycle_data()

    @reactive.Calc
    def showers_filtered():
        df = showers_data_cache.get()
        if df is None or df.empty:
            return pd.DataFrame(
                columns=[
                    "Submission Date",
                    "Full Name",
                    "Initials",
                    "Minor Names",
                    "Signature Date",
                    "Language",
                    "Screenshot File",
                ]
            )
        year = input.showers_year()
        if year and year != "All" and "Year" in df.columns:
            df = df[df["Year"].astype("Int64") == int(year)]
        q = (input.showers_q() or "").strip().lower()
        if q:
            mask = (
                df["Full Name"].fillna("").str.lower().str.contains(q)
                | df["Initials"].fillna("").str.lower().str.contains(q)
                | df["Minor Names"].fillna("").str.lower().str.contains(q)
            )
            df = df[mask]
        if "Signature Date" in df.columns:
            df = df.sort_values(
                by=["Signature Date", "Submission Date"],
                ascending=[False, False],
            )
        return df[
            [
                "Full Name",
                "Signature Date",
            ]
        ]

    @reactive.Calc
    def bicycle_filtered():
        df = bicycle_data_cache.get()
        if df is None or df.empty:
            return pd.DataFrame(
                columns=[
                    "Name",
                    "Date",
                ]
            )
        year = input.bicycle_year()
        if year and year != "All" and "Year" in df.columns:
            df = df[df["Year"].astype("Int64") == int(year)]
        q = (input.bicycle_q() or "").strip().lower()
        if q:
            mask = df["Name"].fillna("").str.lower().str.contains(q)
            df = df[mask]
        if "Date" in df.columns:
            df = df.sort_values(
                by=["Date"],
                ascending=[False],
            )
        return df[
            [
                "Name",
                "Date",
            ]
        ]

    @output
    @render.text
    def showers_summary():
        df = showers_data_cache.get()
        total = 0 if df is None else len(df)
        fdf = showers_filtered()
        count = 0 if fdf is None else len(fdf)
        ts = showers_last_loaded.get()
        ts_s = ts.strftime("%Y-%m-%d %H:%M:%S") if ts else "n/a"
        return f"Showing {count} of {total} records • Last loaded: {ts_s}"

    @output
    @render.text
    def bicycle_summary():
        df = bicycle_data_cache.get()
        total = 0 if df is None else len(df)
        fdf = bicycle_filtered()
        count = 0 if fdf is None else len(fdf)
        ts = bicycle_last_loaded.get()
        ts_s = ts.strftime("%Y-%m-%d %H:%M:%S") if ts else "n/a"
        return f"Showing {count} of {total} records • Last loaded: {ts_s}"

    @output
    @render.table
    def showers_results():
        fdf = showers_filtered()
        if "Signature Date" in fdf.columns:
            fdf["Signature Date"] = pd.to_datetime(
                fdf["Signature Date"], errors="coerce"
            ).dt.strftime("%Y-%m-%d")
        return fdf

    @output
    @render.table
    def bicycle_results():
        fdf = bicycle_filtered()
        if "Date" in fdf.columns:
            fdf["Date"] = pd.to_datetime(
                fdf["Date"], errors="coerce"
            ).dt.strftime("%Y-%m-%d")
        return fdf


app = App(app_ui, server)
