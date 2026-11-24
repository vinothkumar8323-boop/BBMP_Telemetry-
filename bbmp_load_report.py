"""
BBMP Connected Load vs Recorded Load Report Generator.
Fetches all BBMP CCMS panels from Schnell IoT (ThingsBoard) telemetry and produces
a consolidated Excel report comparing Connected Load (connectedWatts) with
Recorded Load (dsPeakActivePower) along with live communication status.
Optionally sends an executive summary email with the Excel attachment.
"""

import os
import sys
import time
import argparse
import logging
from datetime import datetime
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from config import Config
from tb_client import ThingsBoardClient
from mail_sender import EmailSender

logger = logging.getLogger("BBMP_Load_Report")
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(name)s: %(message)s")

THRESHOLD_SEC = 14400  # 4 hours (ThingsBoard dashboard communication threshold)


def fetch_and_process_panels(client: ThingsBoardClient) -> list[dict]:
    """Fetches all BBMP smslc assets and computes connected load, recorded load, and live status."""
    logger.info("Fetching BBMP smslc assets from ThingsBoard...")
    payload = {
        "entityFilter": {
            "type": "assetSearchQuery",
            "rootEntity": {"entityType": "CUSTOMER", "id": Config.TB_CUSTOMER_ID},
            "direction": "FROM",
            "maxLevel": 5,
            "fetchLastLevelOnly": False,
            "relationType": "Contains",
            "assetTypes": ["smslc"],
        },
        "pageLink": {
            "pageSize": 10000,
            "page": 0,
            "sortOrder": {"key": {"type": "ENTITY_FIELD", "key": "name"}, "direction": "ASC"},
        },
        "entityFields": [
            {"type": "ENTITY_FIELD", "key": "name"},
            {"type": "ENTITY_FIELD", "key": "label"},
        ],
        "latestValues": [
            {"type": "ATTRIBUTE", "key": "region"},
            {"type": "ATTRIBUTE", "key": "zoneName"},
            {"type": "ATTRIBUTE", "key": "wardName"},
            {"type": "ATTRIBUTE", "key": "active"},
            {"type": "TIME_SERIES", "key": "systime"},
            {"type": "TIME_SERIES", "key": "pkt"},
            {"type": "TIME_SERIES", "key": "connectedWatts"},
            {"type": "TIME_SERIES", "key": "dsPeakActivePower"},
            {"type": "TIME_SERIES", "key": "maxPower"},
        ],
    }

    res = client.session.post(f"{client.host}/api/entitiesQuery/find", json=payload, timeout=90)
    res.raise_for_status()
    items = res.json().get("data", [])
    logger.info(f"Retrieved {len(items)} BBMP panels from ThingsBoard.")

    now_ts_sec = time.time()
    panel_rows = []

    for item in items:
        ef = item.get("latest", {}).get("ENTITY_FIELD", {})
        at = item.get("latest", {}).get("ATTRIBUTE", {})
        ts = item.get("latest", {}).get("TIME_SERIES", {})

        uid = ef.get("name", {}).get("value", "")
        label = ef.get("label", {}).get("value", "") or "-"
        region = at.get("region", {}).get("value", "") or "-"
        zone = at.get("zoneName", {}).get("value", "") or "-"
        ward = at.get("wardName", {}).get("value", "") or "-"

        active_val = at.get("active", {}).get("value")
        active_attr = str(active_val).lower() in ("true", "1", "online")

        sys_val = ts.get("systime", {}).get("value")
        sys_ts = ts.get("systime", {}).get("ts", 0)
        pkt_ts = ts.get("pkt", {}).get("ts", 0)
        pkt_val = ts.get("pkt", {}).get("value")

        sys_sec = 0.0
        if sys_val:
            try:
                vf = float(sys_val)
                if vf > 1e11:
                    sys_sec = vf / 1000.0
                elif vf > 1e8:
                    sys_sec = vf
            except Exception:
                pass

        telemetry_ts_sec = max(
            sys_sec,
            (float(sys_ts) / 1000.0) if sys_ts else 0.0,
            (float(pkt_ts) / 1000.0) if pkt_ts else 0.0,
        )

        diff_sec = now_ts_sec - telemetry_ts_sec if telemetry_ts_sec > 0 else 999999

        # Exact ThingsBoard logic
        if str(pkt_val).strip() == "8":
            status = "Offline (PF)"
        elif (telemetry_ts_sec > 0 and diff_sec < THRESHOLD_SEC) or active_attr is True:
            status = "Online"
        else:
            status = "Offline"

        c_watts_val = ts.get("connectedWatts", {}).get("value")
        try:
            c_watts = float(c_watts_val) if (c_watts_val is not None and str(c_watts_val).strip() != "") else 0.0
        except Exception:
            c_watts = 0.0
        c_kw = round(c_watts / 1000.0, 3)

        rec_watts_val = ts.get("dsPeakActivePower", {}).get("value")
        try:
            rec_watts = float(rec_watts_val) if (rec_watts_val is not None and str(rec_watts_val).strip() != "") else 0.0
        except Exception:
            rec_watts = 0.0
        rec_kw = round(rec_watts / 1000.0, 3)

        diff_kw = round(rec_kw - c_kw, 3)
        util_pct = (rec_kw / c_kw) if c_kw > 0 else None

        panel_rows.append({
            "Panel UID": uid,
            "Controller ID": label,
            "Region": region,
            "Zone": zone,
            "Ward": ward,
            "Panel Status": status,
            "Connected Load (kW)": c_kw,
            "Recorded Load (kW)": rec_kw,
            "Difference (kW)": diff_kw,
            "Load Utilization (%)": util_pct,
            "Connected Load (W)": int(c_watts),
            "Recorded Load (W)": int(rec_watts),
        })

    panel_rows.sort(key=lambda x: (x["Region"], x["Zone"], x["Ward"], x["Panel UID"]))
    return panel_rows


def build_excel_workbook(panel_rows: list[dict], output_path: str) -> str:
    """Generates a professional 2-sheet Excel workbook for all panels and zone summaries."""
    logger.info(f"Generating Excel workbook: {output_path}...")
    wb = openpyxl.Workbook()

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    subtotal_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    subtotal_font = Font(name="Calibri", size=11, bold=True, color="1F4E78")

    online_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    online_font = Font(name="Calibri", size=11, bold=True, color="276A3C")

    offline_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    offline_font = Font(name="Calibri", size=11, bold=True, color="C65911")

    pf_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    pf_font = Font(name="Calibri", size=11, bold=True, color="833C0C")

    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9")
    )
    top_double_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="1F4E78"),
        bottom=Side(style="double", color="1F4E78")
    )

    # ==================== SHEET 1: All Panels Load Summary ====================
    ws1 = wb.active
    ws1.title = "All Panels Load Summary"
    ws1.views.sheetView[0].showGridLines = True

    headers_s1 = [
        "Sl. No.", "CCMS ID (Panel UID)", "Controller ID", "Region", "Zone", "Ward", "Panel Status",
        "Connected Load (kW)", "Recorded Load (kW)", "Difference (kW)", "Load Utilization (%)",
        "Connected Load (W)", "Recorded Load (W)"
    ]
    ws1.append(headers_s1)
    ws1.row_dimensions[1].height = 28
    for c_idx in range(1, len(headers_s1) + 1):
        c = ws1.cell(1, c_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = header_align

    on_cnt = sum(1 for r in panel_rows if r["Panel Status"] == "Online")
    pf_cnt = sum(1 for r in panel_rows if r["Panel Status"] == "Offline (PF)")
    off_cnt = sum(1 for r in panel_rows if r["Panel Status"] == "Offline")

    for idx, r in enumerate(panel_rows, start=1):
        r_idx = idx + 1
        status_str = r["Panel Status"]
        row_vals = [
            idx,
            r["Panel UID"],
            r["Controller ID"],
            r["Region"],
            r["Zone"],
            r["Ward"],
            status_str,
            r["Connected Load (kW)"],
            r["Recorded Load (kW)"],
            r["Difference (kW)"],
            r["Load Utilization (%)"],
            r["Connected Load (W)"],
            r["Recorded Load (W)"]
        ]
        ws1.append(row_vals)
        ws1.row_dimensions[r_idx].height = 19

        for c_idx in range(1, len(row_vals) + 1):
            cell = ws1.cell(r_idx, c_idx)
            cell.font = Font(name="Calibri", size=10)
            cell.border = thin_border

            if c_idx == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = "#,##0"
            elif c_idx in [2, 3, 4, 5, 6]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 7:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if status_str == "Online":
                    cell.fill = online_fill
                    cell.font = online_font
                elif "PF" in status_str:
                    cell.fill = pf_fill
                    cell.font = pf_font
                else:
                    cell.fill = offline_fill
                    cell.font = offline_font
            elif c_idx in [8, 9, 10]:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0.000"
            elif c_idx == 11:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0.0%"
            elif c_idx in [12, 13]:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0"

    tot_idx = len(panel_rows) + 2
    ws1.row_dimensions[tot_idx].height = 24
    status_summary = f"{on_cnt} Online | {pf_cnt} PF | {off_cnt} Offline"

    tot_vals = [
        "TOTAL CONSOLIDATED",
        f"{len(panel_rows)} Panels",
        "", "", "", "",
        status_summary,
        f"=SUM(H2:H{tot_idx-1})",
        f"=SUM(I2:I{tot_idx-1})",
        f"=SUM(J2:J{tot_idx-1})",
        f"=I{tot_idx}/H{tot_idx}",
        f"=SUM(L2:L{tot_idx-1})",
        f"=SUM(M2:M{tot_idx-1})"
    ]
    ws1.append(tot_vals)

    for c_idx in range(1, len(tot_vals) + 1):
        c = ws1.cell(tot_idx, c_idx)
        c.fill = subtotal_fill
        c.font = subtotal_font
        c.border = top_double_border
        if c_idx in [1, 2, 7]:
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif c_idx in [8, 9, 10]:
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "0.000"
        elif c_idx == 11:
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "0.0%"
        elif c_idx in [12, 13]:
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "#,##0"

    for col in ws1.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            v = str(cell.value or "")
            if v.startswith("="):
                v = "123,456.789"
            if len(v) > max_len:
                max_len = len(v)
        ws1.column_dimensions[col_letter].width = max(max_len + 4, 12)

    ws1.column_dimensions['A'].width = 10
    ws1.column_dimensions['B'].width = 22
    ws1.column_dimensions['C'].width = 16
    ws1.column_dimensions['D'].width = 18
    ws1.column_dimensions['E'].width = 20
    ws1.column_dimensions['F'].width = 16
    ws1.column_dimensions['G'].width = 32
    ws1.column_dimensions['H'].width = 22
    ws1.column_dimensions['I'].width = 22
    ws1.column_dimensions['J'].width = 18
    ws1.column_dimensions['K'].width = 22
    ws1.column_dimensions['L'].width = 22
    ws1.column_dimensions['M'].width = 22

    # ==================== SHEET 2: Region & Zone Summary ====================
    ws2 = wb.create_sheet(title="Region & Zone Summary")
    ws2.views.sheetView[0].showGridLines = True

    headers_s2 = [
        "Region", "Zone", "Total Panels", "Online Panels", "Offline (PF) Panels", "Offline Panels",
        "Active Rate (%)", "Connected Load (kW)", "Recorded Load (kW)", "Difference (kW)", "Utilization (%)"
    ]
    ws2.append(headers_s2)
    ws2.row_dimensions[1].height = 28
    for c_idx in range(1, len(headers_s2) + 1):
        c = ws2.cell(1, c_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = header_align

    # Grouping by (Region, Zone)
    groups = defaultdict(list)
    for r in panel_rows:
        groups[(r["Region"], r["Zone"])].append(r)

    s2_row_idx = 2
    for (reg, zn), g in sorted(groups.items()):
        tot_p = len(g)
        on_p = sum(1 for x in g if x["Panel Status"] == "Online")
        pf_p = sum(1 for x in g if x["Panel Status"] == "Offline (PF)")
        off_p = sum(1 for x in g if x["Panel Status"] == "Offline")
        active_rate = ((on_p + pf_p) / tot_p) if tot_p > 0 else 0
        c_kw = sum(x["Connected Load (kW)"] for x in g)
        r_kw = sum(x["Recorded Load (kW)"] for x in g)
        d_kw = r_kw - c_kw
        u_pct = (r_kw / c_kw) if c_kw > 0 else None

        ws2.append([
            reg, zn, tot_p, on_p, pf_p, off_p,
            active_rate, c_kw, r_kw, d_kw, u_pct
        ])
        ws2.row_dimensions[s2_row_idx].height = 20

        for c_idx in range(1, len(headers_s2) + 1):
            cell = ws2.cell(s2_row_idx, c_idx)
            cell.font = Font(name="Calibri", size=10)
            cell.border = thin_border
            if c_idx in [1, 2]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in [3, 4, 5, 6]:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0"
            elif c_idx == 7:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0.0%"
            elif c_idx in [8, 9, 10]:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0.000"
            elif c_idx == 11:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0.0%"

        s2_row_idx += 1

    ws2.row_dimensions[s2_row_idx].height = 24
    tot_s2 = [
        "GRAND TOTAL", f"{len(groups)} Zones",
        f"=SUM(C2:C{s2_row_idx-1})",
        f"=SUM(D2:D{s2_row_idx-1})",
        f"=SUM(E2:E{s2_row_idx-1})",
        f"=SUM(F2:F{s2_row_idx-1})",
        f"=(D{s2_row_idx}+E{s2_row_idx})/C{s2_row_idx}",
        f"=SUM(H2:H{s2_row_idx-1})",
        f"=SUM(I2:I{s2_row_idx-1})",
        f"=SUM(J2:J{s2_row_idx-1})",
        f"=I{s2_row_idx}/H{s2_row_idx}"
    ]
    ws2.append(tot_s2)

    for c_idx in range(1, len(tot_s2) + 1):
        c = ws2.cell(s2_row_idx, c_idx)
        c.fill = subtotal_fill
        c.font = subtotal_font
        c.border = top_double_border
        if c_idx in [1, 2]:
            c.alignment = Alignment(horizontal="center", vertical="center")
        elif c_idx in [3, 4, 5, 6]:
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "#,##0"
        elif c_idx in [7, 11]:
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "0.0%"
        elif c_idx in [8, 9, 10]:
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "0.000"

    for col in ws2.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            v = str(cell.value or "")
            if v.startswith("="):
                v = "123,456.789"
            if len(v) > max_len:
                max_len = len(v)
        ws2.column_dimensions[col_letter].width = max(max_len + 4, 14)

    try:
        wb.save(output_path)
        logger.info(f"Successfully saved Excel report: {output_path}")
        return output_path
    except PermissionError:
        alt_path = output_path.replace(".xlsx", f"_{int(time.time())}.xlsx")
        wb.save(alt_path)
        logger.warning(f"Target was locked. Saved Excel report to: {alt_path}")
        return alt_path


def send_summary_email(panel_rows: list[dict], excel_path: str, recipients: list[str], bcc_recipients: list[str] = None) -> bool:
    """Builds an executive summary HTML email and sends it with the Excel attachment."""
    tot_p = len(panel_rows)
    on_cnt = sum(1 for r in panel_rows if r["Panel Status"] == "Online")
    pf_cnt = sum(1 for r in panel_rows if r["Panel Status"] == "Offline (PF)")
    off_cnt = sum(1 for r in panel_rows if r["Panel Status"] == "Offline")
    tot_conn_kw = sum(r["Connected Load (kW)"] for r in panel_rows)
    tot_rec_kw = sum(r["Recorded Load (kW)"] for r in panel_rows)
    diff_kw = tot_rec_kw - tot_conn_kw
    util_pct = (tot_rec_kw / tot_conn_kw * 100) if tot_conn_kw > 0 else 0
    active_rate = ((on_cnt + pf_cnt) / tot_p * 100) if tot_p > 0 else 0

    today_str = datetime.now().strftime("%d-%b-%Y")
    subject = f"{Config.EMAIL_SUBJECT_PREFIX} Connected vs Recorded Load Report - {today_str}"

    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
      <style>
        body {{ font-family: 'Segoe UI', Calibri, Arial, sans-serif; color: #333; line-height: 1.5; }}
        h2 {{ color: #1F4E78; border-bottom: 2px solid #1F4E78; padding-bottom: 6px; }}
        .metric-table {{ border-collapse: collapse; width: 100%; max-width: 750px; margin: 15px 0; }}
        .metric-table th, .metric-table td {{ border: 1px solid #D9D9D9; padding: 9px 12px; }}
        .metric-table th {{ background-color: #1F4E78; color: #fff; text-align: left; }}
        .metric-table td.num {{ text-align: right; }}
        .total-row {{ background-color: #D9E1F2; font-weight: bold; color: #1F4E78; }}
        .badge-online {{ background-color: #E2EFDA; color: #276A3C; padding: 2px 8px; border-radius: 4px; font-weight: bold; }}
        .badge-pf {{ background-color: #FFF2CC; color: #833C0C; padding: 2px 8px; border-radius: 4px; font-weight: bold; }}
        .badge-off {{ background-color: #FCE4D6; color: #C65911; padding: 2px 8px; border-radius: 4px; font-weight: bold; }}
      </style>
    </head>
    <body>
      <h2>BBMP Streetlighting - Connected Load vs Recorded Load Report</h2>
      <p>Dear Team,</p>
      <p>Please find attached the consolidated <b>Connected Load vs Recorded Load Report</b> for all <b>{tot_p:,} BBMP CCMS panels</b> generated on <b>{today_str}</b>.</p>
      
      <h3>Executive Summary</h3>
      <table class="metric-table">
        <tr><th>Metric</th><th>Telemetry Value</th></tr>
        <tr><td>Total Panels</td><td><b>{tot_p:,} Panels</b></td></tr>
        <tr><td>Live Communication Status</td><td>
          <span class="badge-online">{on_cnt:,} Online</span> &nbsp;
          <span class="badge-pf">{pf_cnt:,} Offline (PF)</span> &nbsp;
          <span class="badge-off">{off_cnt:,} Offline</span>
        </td></tr>
        <tr><td>Active Communicating Rate (Online + PF)</td><td><b>{active_rate:.1f}%</b> ({on_cnt + pf_cnt:,} of {tot_p:,})</td></tr>
        <tr><td>Total Connected Load (kW)</td><td class="num"><b>{tot_conn_kw:,.3f} kW</b> ({tot_conn_kw/1000:.2f} MW)</td></tr>
        <tr><td>Total Recorded Load (kW)</td><td class="num"><b>{tot_rec_kw:,.3f} kW</b> ({tot_rec_kw/1000:.2f} MW)</td></tr>
        <tr><td>Net Difference (Recorded − Connected)</td><td class="num"><b>{diff_kw:+,.3f} kW</b></td></tr>
        <tr><td>Overall Load Utilization / Burning %</td><td class="num"><b>{util_pct:.1f}%</b></td></tr>
      </table>

      <p>Attached workbook (<b>{os.path.basename(excel_path)}</b>) contains:</p>
      <ul>
        <li><b>Tab 1: All Panels Load Summary</b> — Detail of all {tot_p:,} panels with Connected Load, Recorded Load, Difference, and Live Status.</li>
        <li><b>Tab 2: Region & Zone Summary</b> — High-level executive aggregation by Region and Zone.</li>
      </ul>
      <p>Best regards,<br><b>BBMP Smart Lighting Monitoring System</b></p>
    </body>
    </html>
    """

    sender = EmailSender()
    success = sender.send_email(
        recipients=recipients,
        subject=subject,
        html_content=html,
        attachment_paths=[excel_path],
        bcc_recipients=bcc_recipients
    )
    return success


def main():
    parser = argparse.ArgumentParser(description="BBMP Connected Load vs Recorded Load Report Generator")
    parser.add_argument("--output", default="bbmp_all_panels_connected_and_recorded_load.xlsx", help="Output Excel filename")
    parser.add_argument("--send-email", action="store_true", help="Send email with Excel attachment")
    parser.add_argument("--recipients", default="", help="Comma-separated recipient emails (overrides config)")
    args = parser.parse_args()

    client = ThingsBoardClient()
    if not client.login():
        logger.error("ThingsBoard authentication failed.")
        sys.exit(1)

    panel_rows = fetch_and_process_panels(client)
    excel_path = build_excel_workbook(panel_rows, args.output)

    if args.send_email:
        recipients = (
            [r.strip() for r in args.recipients.split(",") if r.strip()]
            or Config.RECIPIENT_EMAILS_LOAD_REPORT
            or Config.RECIPIENT_EMAILS
        )
        bcc_recipients = Config.BCC_EMAILS_LOAD_REPORT or Config.BCC_EMAILS
        if recipients:
            logger.info(f"Sending load report email to: {recipients} (BCC: {bcc_recipients})")
            send_summary_email(panel_rows, excel_path, recipients, bcc_recipients=bcc_recipients)
        else:
            logger.warning("No email recipients configured. Skipping email delivery.")

    logger.info("Done!")


if __name__ == "__main__":
    main()
