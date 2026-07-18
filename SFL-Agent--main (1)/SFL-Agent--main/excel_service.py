import os
from datetime import datetime
from typing import Optional, Dict

from openpyxl import Workbook, load_workbook


EXCEL_FILE = "customers.xlsx"


class ExcelService:

    @staticmethod
    def create_excel_if_not_exists():

        if os.path.exists(EXCEL_FILE):
            return

        wb = Workbook()

        # -------------------------
        # Customers Sheet
        # -------------------------

        ws = wb.active
        ws.title = "Customers"

        ws.append([
            "Customer ID",
            "Customer Name",
            "Phone Number",
            "Loan Number",
            "Loan Type",
            "EMI Amount",
            "Due Date",
            "Branch",
            "Preferred Language",
            "Campaign",
            "Status"
        ])

        # -------------------------
        # Call History Sheet
        # -------------------------

        history = wb.create_sheet("Call_History")
        history.append([
            "Call ID",
            "Date Time",
            "Customer ID",
            "Customer Name",
            "Phone Number",
            "Campaign",
            "Call Status",
            "Duration",
            "AI Summary",
            "Disposition",
            "Customer Response",
            "Callback Date",
            "Transferred",
            "Recording URL",
            "Transcript"
        ])

        wb.save(EXCEL_FILE)

    @staticmethod
    def find_customer(phone_number: str) -> Optional[Dict]:

        ExcelService.create_excel_if_not_exists()

        wb = load_workbook(EXCEL_FILE)

        ws = wb["Customers"]

        for row in ws.iter_rows(min_row=2, values_only=True):

            if row[2] == phone_number:

                return {
                    "customer_id": row[0],
                    "customer_name": row[1],
                    "phone_number": row[2],
                    "loan_number": row[3],
                    "loan_type": row[4],
                    "emi_amount": row[5],
                    "due_date": row[6],
                    "branch": row[7],
                    "preferred_language": row[8],
                    "campaign": row[9],
                    "status": row[10],
                }

        return None

    @staticmethod
    def save_call_history(
        call_id,
        customer,
        call_status,
        duration="",
        ai_summary="",
        disposition="",
        customer_response="",
        callback_date="",
        transferred="No",
        recording_url="",
        transcript=""
    ):

        ExcelService.create_excel_if_not_exists()

        wb = load_workbook(EXCEL_FILE)

        ws = wb["Call_History"]

        ws.append([
            call_id,
            datetime.now().strftime("%d-%m-%Y %H:%M:%S"),
            customer.get("customer_id"),
            customer.get("customer_name"),
            customer.get("phone_number"),
            customer.get("campaign"),
            call_status,
            duration,
            ai_summary,
            disposition,
            customer_response,
            callback_date,
            transferred,
            recording_url,
            transcript,
        ])

        wb.save(EXCEL_FILE)

    @staticmethod
    def save_callback(
        customer,
        callback_date,
        callback_time,
        reason
    ):

        ExcelService.create_excel_if_not_exists()

        wb = load_workbook(EXCEL_FILE)

        if "Callback_Queue" not in wb.sheetnames:

            ws = wb.create_sheet("Callback_Queue")

            ws.append([
                "Customer ID",
                "Customer Name",
                "Phone Number",
                "Callback Date",
                "Callback Time",
                "Reason",
                "Status"
            ])

        ws = wb["Callback_Queue"]

        ws.append([
            customer.get("customer_id"),
            customer.get("customer_name"),
            customer.get("phone_number"),
            callback_date,
            callback_time,
            reason,
            "Pending"
        ])

        wb.save(EXCEL_FILE)

    @staticmethod
    def create_support_ticket(customer, issue):

        ExcelService.create_excel_if_not_exists()

        wb = load_workbook(EXCEL_FILE)

        if "Support_Tickets" not in wb.sheetnames:

            ws = wb.create_sheet("Support_Tickets")

            ws.append([
                "Ticket ID",
                "Customer ID",
                "Customer Name",
                "Phone Number",
                "Issue",
                "Status",
                "Created At"
            ])

        ws = wb["Support_Tickets"]

        ticket_id = f"TKT-{datetime.now().strftime('%Y%m%d%H%M%S')}"

        ws.append([
            ticket_id,
            customer.get("customer_id"),
            customer.get("customer_name"),
            customer.get("phone_number"),
            issue,
            "OPEN",
            datetime.now().strftime("%d-%m-%Y %H:%M:%S")
        ])

        wb.save(EXCEL_FILE)

        return ticket_id