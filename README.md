# Hope's Corner Waivers Lookup App

A Shiny for Python web application that provides an interface for searching and filtering signed waivers from Hope's Corner programs. The app connects to SharePoint via Microsoft Graph API to retrieve waiver data for both Showers and Bicycle programs.

## Features

- **Dual Program Support**: Browse waivers for both Showers and Bicycle programs
- **Year Filtering**: Filter records by year
- **Text Search**: Search by participant names or initials
- **Real-time Data**: Refresh button to load latest data from SharePoint
- **Clean Interface**: Tabbed layout with summary statistics

## Setup

1. Install dependencies:
```bash
pip install -r requirements.txt
```

2. Configure environment variables in `.env`:
```bash
AZURE_TENANT_ID=your_tenant_id
AZURE_CLIENT_ID=your_client_id
AZURE_CLIENT_SECRET=your_client_secret
SHAREPOINT_SITE_URL=https://yourtenant.sharepoint.com/sites/yoursite
SHAREPOINT_SHOWERS_EXCEL_FILE_PATH=/Shared Documents/waiver_submissions.xlsx
SHAREPOINT_BICYCLE_EXCEL_FILE_PATH=/Bicycle/Bicycle_Waivers.xlsx
```

3. Run the application:
```bash
python -m shiny run search_app.py
```
