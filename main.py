import requests
from requests.auth import HTTPBasicAuth
from collections import defaultdict
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from jinja2 import Template
from datetime import datetime, timedelta
import xlsxwriter
import traceback

# ------------------- DYNAMIC EPOCH TIME CALCULATION -------------------
# Current time
now = datetime.now()

# Calculate start of yesterday and today
start_of_today = now.replace(hour=0, minute=0, second=0, microsecond=0)
start_of_yesterday = start_of_today - timedelta(days=1)
end_of_yesterday = start_of_today - timedelta(microseconds=1)  # 23:59:59.999999 of yesterday

# Convert to epoch milliseconds
from_timestamp = str(int(start_of_yesterday.timestamp() * 1000))
to_timestamp = str(int(start_of_today.timestamp() * 1000))

# ------------------- 🆕 30 DAYS TIME RANGE (AGING CASES) -------------------
start_30_days_ago = now - timedelta(days=30)

from_timestamp_30d = str(int(start_30_days_ago.timestamp() * 1000))
to_timestamp_30d = str(int(now.timestamp() * 1000))

print("=" * 60)
print("🕐 DYNAMIC TIME CALCULATION")
print("=" * 60)
print(f"Yesterday Start: {start_of_yesterday.strftime('%d/%m/%Y %H:%M:%S')}")
print(f"Today Start:     {start_of_today.strftime('%d/%m/%Y %H:%M:%S')}")
print(f"From Epoch:      {from_timestamp}")
print(f"To Epoch:        {to_timestamp}")
print(f"30 Days From:    {from_timestamp_30d}")
print(f"30 Days To:      {to_timestamp_30d}")
print("=" * 60)

# ------------------- CONFIGURATION -------------------
base_url = ""
username = ''
password = ''  # Replace with your Securonix password
tenant_name = ''
validity = "65"
max_results = 200
order = 'desc'

# ------------------- 🆕 AGING STATUS KEYWORDS (CASE-INSENSITIVE, PARTIAL MATCH) -------------------
AGING_STATUS_KEYWORDS = [
    "COMMUNICATED",
    "REMINDER"
]

# Email configuration for error notifications
error_email_config = {
    "from_addr": "",
    "to_addrs": [""],  # Your email for error notifications
    "smtp_host": "",
    "smtp_port": 587,
    "smtp_user": "",
    "smtp_pass": ""  # Replace with actual app password
}


# ------------------- ERROR NOTIFICATION FUNCTION -------------------
def send_error_notification(error_message, error_details=""):
    """Send error notification email"""
    try:
        current_time = datetime.now().strftime("%B %d, %Y at %I:%M %p")

        error_html = f"""
        <!DOCTYPE html>
        <html>
        <head>
            <style>
                body {{ font-family: Arial, sans-serif; margin: 20px; background-color: #f5f5f5; }}
                .container {{ max-width: 600px; margin: 0 auto; background: white; border-radius: 8px; overflow: hidden; }}
                .header {{ background: #e74c3c; color: white; padding: 20px; text-align: center; }}
                .content {{ padding: 20px; }}
                .error-box {{ background: #ffeaea; border-left: 4px solid #e74c3c; padding: 15px; margin: 10px 0; }}
                .details {{ background: #f8f9fa; padding: 15px; border-radius: 4px; font-family: monospace; font-size: 12px; }}
            </style>
        </head>
        <body>
            <div class="container">
                <div class="header">
                    <h1>🚨 Securonix Report Error Alert</h1>
                    <p>Automated report generation failed</p>
                </div>
                <div class="content">
                    <div class="error-box">
                        <h3>Error Message:</h3>
                        <p>{error_message}</p>
                    </div>
                    <p><strong>Time:</strong> {current_time}</p>
                    <p><strong>Tenant:</strong> {tenant_name}</p>
                    <p><strong>Report Date:</strong> {start_of_yesterday.strftime('%d/%m/%Y')}</p>
                    {"<div class='details'><h4>Error Details:</h4><pre>" + error_details + "</pre></div>" if error_details else ""}
                    <p><em>Please check the Securonix system and resolve the issue.</em></p>
                </div>
            </div>
        </body>
        </html>
        """

        msg = MIMEMultipart()
        msg['Subject'] = f"🚨 ALERT: Securonix Report Failed - {tenant_name}"
        msg['From'] = error_email_config["from_addr"]
        msg['To'] = ", ".join(error_email_config["to_addrs"])
        msg.attach(MIMEText(error_html, 'html'))

        with smtplib.SMTP(error_email_config["smtp_host"], error_email_config["smtp_port"]) as server:
            server.starttls()
            server.login(error_email_config["smtp_user"], error_email_config["smtp_pass"])
            server.sendmail(error_email_config["from_addr"], error_email_config["to_addrs"], msg.as_string())
            print("📧 Error notification sent successfully!")

    except Exception as e:
        print(f"❌ Failed to send error notification: {str(e)}")


# ------------------- TOKEN GENERATION FUNCTION -------------------
def get_access_token():
    """Generate new access token"""
    try:
        print("🔑 Generating new access token...")
        token_url = f"{base_url}/Snypr/ws/token/generate"

        headers = {
            "username": username,
            "password": password,
            "validity": validity
        }

        response = requests.get(token_url, headers=headers, verify=True, timeout=30)
        response.raise_for_status()

        token = response.text.strip()  # Plain text response, just clean it up

        if token:
            print(f"✅ New token generated successfully: {token[:20]}...")
            return token
        else:
            raise Exception("Token response was empty")

    except requests.exceptions.RequestException as e:
        error_msg = f"Failed to generate access token: {str(e)}"
        print(f"❌ {error_msg}")
        send_error_notification(error_msg, traceback.format_exc())
        raise Exception(error_msg)


# ------------------- FETCH INCIDENTS WITH TOKEN RETRY -------------------
def fetch_incidents_with_retry(token, max_retries=2):
    """Fetch incidents with automatic token refresh on failure"""

    securonix_url = f"{base_url}/Snypr/ws/incident/get"

    for attempt in range(max_retries):
        try:
            print(f"📡 Fetching incidents (Attempt {attempt + 1}/{max_retries})...")

            params = {
                "type": "list",
                "from": from_timestamp,
                "to": to_timestamp,
                "rangeType": "updated",
                "max": max_results,
                "tenantname": tenant_name,
                "order": order,
                "token": token
            }

            response = requests.get(
                securonix_url,
                params=params,
                auth=HTTPBasicAuth(username, password),
                timeout=60
            )

            if response.status_code == 200:
                result = response.json()
                incident_items = result.get("result", {}).get("data", {}).get("incidentItems", [])
                print(f"✅ Successfully fetched {len(incident_items)} incidents")
                return incident_items

            elif response.status_code == 401 or "token" in response.text.lower():
                print(f"🔄 Token expired or invalid (Status: {response.status_code}). Generating new token...")
                token = get_access_token()
                continue  # Retry with new token

            else:
                raise Exception(f"API Error: {response.status_code} - {response.text}")

        except requests.exceptions.Timeout:
            error_msg = f"Request timeout on attempt {attempt + 1}"
            print(f"⏰ {error_msg}")
            if attempt == max_retries - 1:
                raise Exception(error_msg)

        except requests.exceptions.RequestException as e:
            error_msg = f"Network error on attempt {attempt + 1}: {str(e)}"
            print(f"🌐 {error_msg}")
            if attempt == max_retries - 1:
                raise Exception(error_msg)

        except Exception as e:
            error_msg = f"Unexpected error on attempt {attempt + 1}: {str(e)}"
            print(f"❌ {error_msg}")
            if attempt == max_retries - 1:
                raise Exception(error_msg)

    raise Exception("Max retry attempts exceeded")


def fetch_30day_incidents(token):
    """Fetch 30-day incidents using optimized pagination for large datasets"""
    securonix_url = f"{base_url}/Snypr/ws/incident/get"
    all_items = []
    seen_ids = set()

    # For large datasets (3000+ incidents), use pagination directly
    print(f"📡 Fetching 30-day incidents using pagination...")

    offset = 0
    batch_size = 500  # Increased batch size for efficiency
    max_iterations = 100  # Increased to handle 3600+ cases
    consecutive_empty = 0
    consecutive_duplicates = 0
    no_progress_count = 0
    last_total = 0

    for iteration in range(max_iterations):
        try:
            params = {
                "type": "list",
                "from": from_timestamp_30d,
                "to": to_timestamp_30d,
                "rangeType": "updated",
                "max": batch_size,
                "offset": offset,
                "tenantname": tenant_name,
                "order": order,
                "token": token
            }

            print(f"   Batch {iteration + 1}: Requesting offset {offset}...", end=" ")

            response = requests.get(
                securonix_url,
                params=params,
                auth=HTTPBasicAuth(username, password),
                timeout=90  # Balanced timeout
            )

            response.raise_for_status()
            items = response.json().get("result", {}).get("data", {}).get("incidentItems", [])

            # Handle empty response
            if not items:
                consecutive_empty += 1
                print(f"Empty response (consecutive: {consecutive_empty})")
                if consecutive_empty >= 3:
                    print(f"   🛑 No data in last {consecutive_empty} batches. Stopping.")
                    break
                offset += batch_size
                continue

            # Reset empty counter if we got data
            consecutive_empty = 0

            # Count new unique incidents
            new_count = 0
            for item in items:
                incident_url = item.get("url", "")
                case_id = incident_url.split("id=")[-1] if "id=" in incident_url else None

                if case_id and case_id not in seen_ids:
                    seen_ids.add(case_id)
                    all_items.append(item)
                    new_count += 1

            print(f"{new_count} new, {len(items) - new_count} duplicates (Total: {len(all_items)})")

            # Check if we're making progress
            if len(all_items) == last_total:
                no_progress_count += 1
                if no_progress_count >= 5:
                    print(f"   🛑 No progress in last {no_progress_count} batches. Stopping.")
                    break
            else:
                no_progress_count = 0
                last_total = len(all_items)

            # Stop if only duplicates
            if new_count == 0:
                consecutive_duplicates += 1
                if consecutive_duplicates >= 3:
                    print(f"   🛑 Only duplicates in last {consecutive_duplicates} batches. Stopping.")
                    break
            else:
                consecutive_duplicates = 0

            # If fewer items than batch_size, we're near the end
            if len(items) < batch_size:
                print(f"   ℹ️ Partial batch ({len(items)} items). Likely at end of data.")
                # Continue for a few more batches to be sure
                if consecutive_duplicates >= 2:
                    break

            offset += batch_size

            # Add small delay to avoid rate limiting
            if iteration > 0 and iteration % 10 == 0:
                print(f"   ⏸️ Brief pause after {iteration} batches...")
                import time
                time.sleep(1)

        except requests.exceptions.Timeout:
            print(f"⏰ Timeout at offset {offset}. Retrying with smaller batch...")
            batch_size = max(200, batch_size // 2)  # Reduce batch size on timeout
            continue

        except requests.exceptions.RequestException as e:
            print(f"⚠️ Network error at offset {offset}: {str(e)}")
            # Try to continue with next batch
            offset += batch_size
            if iteration >= max_iterations - 1:
                print(f"   ⚠️ Max retries reached, stopping with {len(all_items)} incidents")
                break
            continue

        except Exception as e:
            print(f"❌ Unexpected error at offset {offset}: {str(e)}")
            offset += batch_size
            continue

    print(f"✅ Total unique 30-day incidents fetched: {len(all_items)}")
    print(f"   Batches processed: {iteration + 1}")
    print(f"   Duplicate incidents skipped: {offset - len(all_items) if offset > len(all_items) else 0}")
    return all_items


# ------------------- MAIN EXECUTION WITH ERROR HANDLING -------------------
try:
    # Step 1: Get initial token
    current_token = get_access_token()

    # Step 2: Fetch incidents with retry logic
    incident_items = fetch_incidents_with_retry(current_token)

    # ------------------- 🆕 FETCH 30-DAY INCIDENTS FOR AGING -------------------
    incidents_30d = fetch_30day_incidents(current_token)

    # Step 3: Process incidents
    print(f"📊 Processing {len(incident_items)} incidents...")

    all_incidents = []
    for incident in incident_items:
        incident_url = incident.get("url", "")
        case_id = incident_url.split("id=")[-1] if "id=" in incident_url else "N/A"
        incident_data = {
            "case_id": case_id,
            "policy": next((r.replace("Policy:", "").strip() for r in incident.get("reason", []) if isinstance(r, str) and r.startswith("Policy:")), "-"),
            "severity": incident.get("priority", "None"),
            "violator": incident.get("violatorText", "-"),
            "status": incident.get("incidentStatus", "-")
        }
        all_incidents.append(incident_data)

    # IMPORTANT: Filter out "Completed" and "COMPLETED" statuses for both email and Excel
    filtered_incidents = [
        inc for inc in all_incidents
        if inc["status"].upper() not in ["COMPLETED", "COMPLETE"]
    ]

    # Limit to 1000 for email processing
    email_incidents = filtered_incidents[:1000]

    # Calculate summary and policy counts (excluding Completed incidents)
    summary = defaultdict(int)
    policy_summary = defaultdict(int)
    total_incidents = 0

    for incident in email_incidents:
        summary[incident["severity"]] += 1
        policy_summary[incident["policy"]] += 1
        total_incidents += 1

    # 🚫 Skip email if no incidents
    if total_incidents == 0:
        print("ℹ️ No active incidents found. Skipping email and report generation.")
        exit(0)

    # Use the same filtered incidents for Excel (no Completed incidents)
    excel_incidents = filtered_incidents

    print(f"📊 Found {len(all_incidents)} total incidents")
    print(f"📊 Active incidents (excluding completed): {total_incidents}")

    # ------------------- 🆕 AGING INCIDENTS CALCULATION -------------------
    aging_incidents = []

    print(f"🔍 Processing {len(incidents_30d)} incidents for aging analysis...")
    print(f"🔍 Looking for statuses containing: {', '.join(AGING_STATUS_KEYWORDS)}")

    # Debug: Show all unique statuses in the data
    all_statuses = set()
    for inc in incidents_30d:
        status = inc.get("incidentStatus", "").strip()
        if status:
            all_statuses.add(status)

    print(f"📊 All unique statuses found in 30-day data ({len(all_statuses)} total):")
    for status in sorted(all_statuses):
        print(f"   - {status}")

    # Debug: Show sample incident structure (first matching incident)
    print(f"\n🔍 DEBUG: Sample incident structure:")
    for inc in incidents_30d[:3]:  # Check first 3 incidents
        status = inc.get("incidentStatus", "").strip().upper()
        if any(keyword in status for keyword in AGING_STATUS_KEYWORDS):
            print(f"   Case ID: {inc.get('incidentId', 'N/A')}")
            print(f"   Status: {inc.get('incidentStatus', 'N/A')}")
            print(f"   casecreatetime: {inc.get('casecreatetime', 'MISSING')}")
            print(f"   createdDate: {inc.get('createdDate', 'MISSING')}")
            print(f"   lastUpdateDate: {inc.get('lastUpdateDate', 'MISSING')}")
            print(f"   Available keys: {list(inc.keys())[:10]}")
            break
    print()

    matched_statuses = set()  # Track what statuses we actually match
    skipped_no_date = 0
    skipped_date_error = 0

    for inc in incidents_30d:
        status = inc.get("incidentStatus", "").strip()
        status_upper = status.upper()

        # Check if ANY keyword is contained in the status (case-insensitive)
        is_aging_status = any(keyword in status_upper for keyword in AGING_STATUS_KEYWORDS)

        if not is_aging_status:
            continue

        matched_statuses.add(status)  # Track for debugging

        # Try multiple possible field names for creation date (based on API doc)
        created_epoch = inc.get("casecreatetime") or inc.get("createdDate") or inc.get("caseCreateTime")

        if not created_epoch:
            skipped_no_date += 1
            continue

        try:
            # Convert epoch milliseconds to datetime
            created_date = datetime.fromtimestamp(int(created_epoch) / 1000)
            days_open = (now - created_date).days

            incident_url = inc.get("url", "")
            case_id = incident_url.split("id=")[-1] if "id=" in incident_url else "N/A"

            # Extract policy name from reason field
            policy_name = "-"
            reason_list = inc.get("reason", [])
            for r in reason_list:
                if isinstance(r, str) and r.startswith("Policy:"):
                    policy_name = r.replace("Policy:", "").strip()
                    break

            aging_incidents.append({
                "case_id": case_id,
                "policy": policy_name,
                "status": inc.get("incidentStatus", "-"),
                "created_date": created_date.strftime("%d/%m/%Y"),
                "days_open": days_open
            })
        except (ValueError, TypeError) as e:
            skipped_date_error += 1
            print(f"⚠️ Error processing date for incident {inc.get('incidentId', 'unknown')}: {str(e)}")
            continue

    aging_incidents.sort(key=lambda x: x["days_open"], reverse=True)

    print(f"✅ Found {len(aging_incidents)} aging incidents")
    print(f"📋 Matched statuses: {', '.join(sorted(matched_statuses)) if matched_statuses else 'None'}")
    if skipped_no_date > 0:
        print(f"⚠️ Skipped {skipped_no_date} incidents due to missing creation date")
    if skipped_date_error > 0:
        print(f"⚠️ Skipped {skipped_date_error} incidents due to date parsing errors")

    # ------------------- HTML EMAIL TEMPLATE (UPDATED - ONLY COUNT) -------------------
    html_template = """
    <!DOCTYPE html>
    <html>
    <head>
      <meta charset="UTF-8">
      <meta name="viewport" content="width=device-width, initial-scale=1.0">
      <style>
        body {
          font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
          font-size: 14px;
          margin: 0;
          padding: 20px;
          background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
          color: #333;
        }
        .container {
          max-width: 900px;
          margin: 0 auto;
          background: #ffffff;
          border-radius: 12px;
          box-shadow: 0 10px 30px rgba(0,0,0,0.2);
          overflow: hidden;
        }
        .header {
          background-color: #2c5aa0 !important;
          padding: 30px 20px;
          text-align: center;
        }
        .header h1 {
          margin: 0 0 10px 0;
          font-size: 28px;
          font-weight: 600;
          letter-spacing: 1px;
          color: #ffffff !important;
          text-shadow: none;
          display: block;
        }
        .header p {
          margin: 0;
          font-size: 16px;
          color: #ffffff !important;
          font-weight: 400;
          opacity: 1;
          display: block;
        }
        .date-range {
          margin-top: 10px;
          font-size: 14px;
          color: #ffffff !important;
          background: rgba(255,255,255,0.1);
          padding: 8px 16px;
          border-radius: 20px;
          display: inline-block;
        }
        .content {
          padding: 30px;
        }
        .stats-grid {
          display: grid;
          grid-template-columns: 1fr 1fr;
          gap: 30px;
          margin-bottom: 30px;
        }
        .stats-card {
          background: #f8f9fa;
          border-radius: 8px;
          padding: 20px;
          border-left: 4px solid #3498db;
        }
        .stats-card h3 {
          margin: 0 0 15px 0;
          font-size: 18px;
          color: #2c3e50;
        }
        table {
          border-collapse: collapse;
          width: 100%;
          background: white;
          border-radius: 8px;
          box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        th, td {
          padding: 12px 15px;
          text-align: left;
          border-bottom: 1px solid #e9ecef;
          font-size: 15px;
        }
        th {
          background: #2c3e50;
          color: #fff;
          font-weight: 600;
          letter-spacing: 1px;
        }
        td {
          background-color: white;
          color: #333;
          font-weight: bold;
        }
        .severity-high   { background: #e74c3c; color: white; font-weight: bold; }
        .severity-medium { background: #f39c12; color: white; font-weight: bold; }
        .severity-low    { background: #3498db; color: white; font-weight: bold; }
        .severity-none   { background: #95a5a6; color: white; font-weight: bold; }
        .total-row       { background: #34495e; color: white; font-weight: bold; }
        .aging-section {
          margin-top: 30px;
          padding: 20px;
          background: #fff3cd;
          border-left: 4px solid #ffc107;
          border-radius: 8px;
        }
        .aging-section h3 {
          margin: 0 0 10px 0;
          color: #856404;
        }
        .aging-count {
          font-size: 48px;
          font-weight: bold;
          color: #856404;
          text-align: center;
          margin: 20px 0;
        }
        .aging-note {
          text-align: center;
          color: #856404;
          font-size: 14px;
          font-style: italic;
        }
        .footer {
          background: #f8f9fa;
          text-align: center;
          font-size: 12px;
          color: #6c757d;
          padding: 20px;
          border-top: 1px solid #e9ecef;
        }
        .footer strong {
          color: #495057;
        }
        .footer a {
          color: #3498db;
          text-decoration: none;
        }
        @media (max-width: 600px) {
          .stats-grid {
            grid-template-columns: 1fr;
          }
          .header h1 {
            font-size: 24px;
          }
          .header p {
            font-size: 14px;
          }
        }
      </style>
    </head>
    <body>
      <div class="container">
        <div class="header">
          <h1>🛡️ Securonix Daily Incident Report</h1>
          <p>{{ tenant_name }} • Generated on {{ timestamp }}</p>
          <div class="date-range">📅 Report Period: {{ report_date }}</div>
        </div>

        <div class="content">
          <div class="stats-grid">
            <!-- Severity Summary -->
            <div class="stats-card">
              <h3>📊 Incident Summary by Severity</h3>
              <table>
                <thead>
                  <tr>
                    <th>Severity Level</th>
                    <th>Count</th>
                  </tr>
                </thead>
                <tbody>
                  <tr><td class="severity-high">High</td><td class="severity-high">{{ summary.get('High', 0) }}</td></tr>
                  <tr><td class="severity-medium">Medium</td><td class="severity-medium">{{ summary.get('Medium', 0) }}</td></tr>
                  <tr><td class="severity-low">Low</td><td class="severity-low">{{ summary.get('Low', 0) }}</td></tr>
                  <tr><td class="severity-none">None</td><td class="severity-none">{{ summary.get('None', 0) }}</td></tr>
                  <tr class="total-row"><td>📈 Total Incidents</td><td>{{ total_incidents }}</td></tr>
                </tbody>
              </table>
            </div>

            <!-- Policy Summary -->
            <div class="stats-card">
              <h3>📋 Top Triggered Policies</h3>
              <table>
                <thead>
                  <tr>
                    <th>Policy Name</th>
                    <th>Incidents</th>
                  </tr>
                </thead>
                <tbody>
                  {% for policy, count in policy_summary_sorted %}
                  <tr>
                    <td>{{ policy }}</td>
                    <td><strong>{{ count }}</strong></td>
                  </tr>
                  {% endfor %}
                </tbody>
              </table>
            </div>
          </div>

          {% if aging_count > 0 %}
          <div class="aging-section">
            <h3>⏳ Long Pending Incidents (Last 30 Days)</h3>
            <div class="aging-count">{{ aging_count }}</div>
            <p class="aging-note">📎 Full details available in the attached Excel file (Sheet: "Aging_Pending_Incidents")</p>
          </div>
          {% endif %}
        </div>

        <div class="footer">
          <strong>🤖 Automated Daily Securonix Incident Report</strong><br>
          Generated by Defence SOC Team<br>
          📧 For support: <a href="mailto:soc.alert@test.com">soc.alert@test.com</a><br>
          <em>⚠️ Note: Completed incidents are excluded from this report</em>
        </div>
      </div>
    </body>
    </html>
    """

    # Sort policy summary by count (descending) for better presentation
    policy_summary_sorted = sorted(policy_summary.items(), key=lambda x: x[1], reverse=True)

    # Generate timestamp and report date
    current_time = datetime.now()
    timestamp = current_time.strftime("%B %d, %Y at %I:%M %p")
    report_date = start_of_yesterday.strftime("%B %d, %Y") + " (Yesterday)"

    # Get the count of aging incidents
    aging_count = len(aging_incidents)

    template = Template(html_template)
    html_content = template.render(
        tenant_name=tenant_name,
        summary=summary,
        total_incidents=total_incidents,
        timestamp=timestamp,
        report_date=report_date,
        policy_summary_sorted=policy_summary_sorted,
        aging_count=aging_count  # 🆕 ONLY COUNT IN EMAIL
    )

    # ------------------- CREATE IMPROVED EXCEL FILE -------------------
    output_file = f"securonix_incident_report_{start_of_yesterday.strftime('%Y%m%d')}.xlsx"

    print(f"📄 Creating Excel report: {output_file}")

    workbook = xlsxwriter.Workbook(output_file)
    worksheet = workbook.add_worksheet("Active Incidents")

    # Define professional color scheme (Blue theme instead of green)
    header_format = workbook.add_format({
        'bg_color': '#2c3e50',
        'font_color': 'white',
        'bold': True,
        'border': 1,
        'align': 'center',
        'valign': 'vcenter',
        'font_size': 12
    })

    severity_formats = {
        'High': workbook.add_format({
            'bg_color': '#e74c3c',
            'font_color': 'white',
            'bold': True,
            'border': 1,
            'align': 'center'
        }),
        'Medium': workbook.add_format({
            'bg_color': '#f39c12',
            'font_color': 'white',
            'bold': True,
            'border': 1,
            'align': 'center'
        }),
        'Low': workbook.add_format({
            'bg_color': '#3498db',
            'font_color': 'white',
            'bold': True,
            'border': 1,
            'align': 'center'
        }),
        'None': workbook.add_format({
            'bg_color': '#95a5a6',
            'font_color': 'white',
            'bold': True,
            'border': 1,
            'align': 'center'
        })
    }

    # Regular cell format
    cell_format = workbook.add_format({
        'border': 1,
        'valign': 'vcenter',
        'font_size': 10
    })

    # Status format
    status_format = workbook.add_format({
        'border': 1,
        'valign': 'vcenter',
        'font_size': 10,
        'bold': True,
        'font_color': '#2c3e50'
    })

    # Write headers
    headers = ["Case ID", "Policy Name", "Severity", "Violator", "Status"]
    for col, header in enumerate(headers):
        worksheet.write(0, col, header, header_format)

    # Write data rows (excluding Completed incidents)
    for row, incident in enumerate(excel_incidents, 1):
        worksheet.write(row, 0, incident["case_id"], cell_format)
        worksheet.write(row, 1, incident["policy"], cell_format)
        worksheet.write(row, 2, incident["severity"],
                        severity_formats.get(incident["severity"], cell_format))
        worksheet.write(row, 3, incident["violator"], cell_format)
        worksheet.write(row, 4, incident["status"], status_format)

    # Adjust column widths
    worksheet.set_column('A:A', 15)  # Case ID
    worksheet.set_column('B:B', 40)  # Policy Name
    worksheet.set_column('C:C', 12)  # Severity
    worksheet.set_column('D:D', 25)  # Violator
    worksheet.set_column('E:E', 20)  # Status

    # Freeze header row
    worksheet.freeze_panes(1, 0)

    # Add auto-filter
    worksheet.autofilter(0, 0, len(excel_incidents), len(headers) - 1)

    # Add summary info at the bottom
    summary_start_row = len(excel_incidents) + 3
    worksheet.write(summary_start_row, 0, "Summary Statistics:",
                    workbook.add_format({'bold': True, 'font_size': 12, 'font_color': '#2c3e50'}))

    summary_row = summary_start_row + 1
    worksheet.write(summary_row, 0, f"Report Date: {start_of_yesterday.strftime('%d/%m/%Y')} (Yesterday)",
                    workbook.add_format({'bold': True, 'font_color': '#2c3e50'}))
    worksheet.write(summary_row + 1, 0, f"Total Active Incidents: {total_incidents}",
                    workbook.add_format({'bold': True, 'font_color': '#2c3e50'}))
    worksheet.write(summary_row + 2, 0, f"Report Generated: {timestamp}",
                    workbook.add_format({'italic': True, 'font_color': '#7f8c8d'}))
    worksheet.write(summary_row + 3, 0, "Note: Completed incidents excluded",
                    workbook.add_format({'italic': True, 'font_color': '#e74c3c'}))

    # ------------------- 🆕 EXCEL: AGING INCIDENTS SHEET (FULL DETAILS) -------------------
    aging_sheet = workbook.add_worksheet("Aging_Pending_Incidents")

    headers_aging = ["Case ID", "Policy Name", "Status", "Created Date", "Days Open"]
    for col, header in enumerate(headers_aging):
        aging_sheet.write(0, col, header, header_format)

    for row, inc in enumerate(aging_incidents, 1):
        aging_sheet.write(row, 0, inc["case_id"], cell_format)
        aging_sheet.write(row, 1, inc["policy"], cell_format)
        aging_sheet.write(row, 2, inc["status"], status_format)
        aging_sheet.write(row, 3, inc["created_date"], cell_format)
        aging_sheet.write(row, 4, inc["days_open"], cell_format)

    # Adjust column widths for aging sheet
    aging_sheet.set_column('A:A', 15)  # Case ID
    aging_sheet.set_column('B:B', 40)  # Policy Name
    aging_sheet.set_column('C:C', 25)  # Status
    aging_sheet.set_column('D:D', 15)  # Created Date
    aging_sheet.set_column('E:E', 12)  # Days Open

    aging_sheet.freeze_panes(1, 0)
    aging_sheet.autofilter(0, 0, len(aging_incidents), len(headers_aging) - 1)

    # Add summary info for aging sheet
    if len(aging_incidents) > 0:
        aging_summary_row = len(aging_incidents) + 3
        aging_sheet.write(aging_summary_row, 0, "Aging Incidents Summary:",
                         workbook.add_format({'bold': True, 'font_size': 12, 'font_color': '#856404'}))
        aging_sheet.write(aging_summary_row + 1, 0, f"Total Long Pending Cases: {len(aging_incidents)}",
                         workbook.add_format({'bold': True, 'font_color': '#856404'}))
        aging_sheet.write(aging_summary_row + 2, 0, f"Time Period: Last 30 Days",
                         workbook.add_format({'bold': True, 'font_color': '#856404'}))
        aging_sheet.write(aging_summary_row + 3, 0, f"Report Generated: {timestamp}",
                         workbook.add_format({'italic': True, 'font_color': '#7f8c8d'}))

    workbook.close()

    print(f"✅ Excel report created: {output_file}")


    # ------------------- SEND EMAIL WITH ATTACHMENT -------------------
    def send_success_email(subject, html_body, from_addr, to_addrs, cc_addrs, smtp_host, smtp_port, smtp_user, smtp_pass, attachment_path):
        try:
            print("📧 Sending success email...")
            msg = MIMEMultipart('mixed')
            msg['Subject'] = subject
            msg['From'] = from_addr
            msg['To'] = ", ".join(to_addrs)

            # Add CC recipients if provided
            if cc_addrs:
                msg['CC'] = ", ".join(cc_addrs)
                print(f"📧 CC recipients: {', '.join(cc_addrs)}")

            # Attach HTML body
            msg.attach(MIMEText(html_body, 'html'))

            # Attach Excel file
            with open(attachment_path, 'rb') as f:
                excel_part = MIMEApplication(f.read(), Name=f"securonix_incident_report_{start_of_yesterday.strftime('%Y%m%d')}.xlsx")
                excel_part['Content-Disposition'] = f'attachment; filename="securonix_incident_report_{start_of_yesterday.strftime("%Y%m%d")}.xlsx"'
                msg.attach(excel_part)

            # Combine TO and CC for actual sending
            all_recipients = to_addrs + (cc_addrs if cc_addrs else [])

            with smtplib.SMTP(smtp_host, smtp_port) as server:
                server.starttls()
                server.login(smtp_user, smtp_pass)
                server.sendmail(from_addr, all_recipients, msg.as_string())
                print("✅ Email sent successfully!")

        except Exception as e:
            error_msg = f"Failed to send success email: {str(e)}"
            print(f"❌ {error_msg}")
            # Send error notification about email failure
            send_error_notification(error_msg, traceback.format_exc())


    # Send the success email
    cc_recipients = [""]  # Add your CC recipients here

    send_success_email(
        subject=f"🛡️ Daily Securonix Incident Report - {tenant_name} ({start_of_yesterday.strftime('%d/%m/%Y')})",
        html_body=html_content,
        from_addr=error_email_config["from_addr"],
        to_addrs=[""],  # Replace with actual report recipients
        cc_addrs=cc_recipients,  # CC recipients
        smtp_host=error_email_config["smtp_host"],
        smtp_port=error_email_config["smtp_port"],
        smtp_user=error_email_config["smtp_user"],
        smtp_pass=error_email_config["smtp_pass"],
        attachment_path=output_file
    )

    print("=" * 60)
    print("🎯 EXECUTION SUMMARY")
    print("=" * 60)
    print(f"📅 Report Date: {start_of_yesterday.strftime('%d/%m/%Y')} (Yesterday)")
    print(f"🕐 Script Run Time: {current_time.strftime('%d/%m/%Y %H:%M:%S')}")
    print(f"📊 Total Incidents Found: {len(all_incidents)}")
    print(f"📈 Active Incidents: {total_incidents}")
    print(f"⏳ Aging Incidents (30 days): {len(aging_incidents)}")
    print(f"📁 Excel File: {output_file}")
    print(f"   - Sheet 1: Active Incidents ({len(excel_incidents)} cases)")
    print(f"   - Sheet 2: Aging Incidents ({len(aging_incidents)} cases)")
    print("✅ Script executed successfully!")
    print("=" * 60)

except Exception as e:
    error_message = f"Critical error in Securonix report generation: {str(e)}"
    error_details = traceback.format_exc()

    print("=" * 60)
    print("❌ CRITICAL ERROR")
    print("=" * 60)
    print(f"Error: {error_message}")
    print(f"Details: {error_details}")
    print("=" * 60)

    # Send error notification
    send_error_notification(error_message, error_details)

    # Re-raise the exception for proper exit code
    raise
