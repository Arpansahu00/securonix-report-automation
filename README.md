# Securonix Daily Incident Reporter 🛡️

This automated Python tool interacts with the Securonix SIEM API to generate comprehensive security reports. It tracks active incidents from the previous day and identifies "aging" cases that have been open for over 30 days.

## 🚀 Features
- **Automated Token Management:** Handles authentication and auto-retries on token expiration.
- **Aging Analysis:** Dedicated logic to track long-pending cases (30-day lookback).
- **Professional Reporting:** Generates a multi-sheet Excel file with color-coded severity.
- **Stakeholder Notifications:** Sends a modern HTML email summary via SMTP.

---

## 🛠️ Installation

Follow these steps to set up the environment on your local machine or server.

### 1. Prerequisites
Ensure you have **Python 3.9 or higher** installed. Check your version with:
```bash
python --version
```

### 2. Clone the Repository
```bash
git clone <your-repository-url>
cd securonix-report-automation
```

### 3. Setup Virtual Environment (Recommended)
```bash
python -m venv venv
# Activate on Windows:
venv\Scripts\activate
# Activate on Mac/Linux:
source venv/bin/activate
```

### 4. Install Required Libraries
```bash
pip install -r requirements.txt
```

---

## ⚙️ Configuration

Before running the script, open `main.py` and update the hardcoded values in the **CONFIGURATION** section:

- **Securonix API:** `base_url`, `username`, `password`, and `tenant_name`.
- **Email Server:** Update the `error_email_config` dictionary with your SMTP host, port, and App Password.
- **Recipients:** Update the `to_addrs` and `cc_recipients` lists at the bottom of the script.

---

## 🏃 How to Run

Once configured, execute the script using Python:

```bash
python main.py
```

### What happens when you run it?
1. **Auth:** The script generates a fresh Securonix session token.
2. **Fetch:** It pulls all incidents updated yesterday and all incidents from the last 30 days.
3. **Process:** It filters out "Completed" cases and calculates "Days Open" for aging incidents.
4. **Excel:** A file named `securonix_incident_report_YYYYMMDD.xlsx` is generated in the project folder.
5. **Email:** A summary is sent to the SOC team with the Excel file attached.

---

## ⚠️ Security Notice
> [!CAUTION]
> This repository contains **hardcoded credentials** within `main.py`. 
> 1. Ensure this repository is set to **PRIVATE** on GitHub.
> 2. Never share your `main.py` file outside of your authorized SOC team.
```


