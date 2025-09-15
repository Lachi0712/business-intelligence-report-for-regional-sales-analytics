import pandas as pd
import numpy as np
import sqlite3
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import os
import datetime
from pathlib import Path
import xlwings as xw
import logging
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
import warnings
warnings.filterwarnings('ignore')

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('bi_automation.log'),
        logging.StreamHandler()
    ]
)

class BusinessIntelligenceAutomator:
    """
    Main class for automating business intelligence reporting processes
    """

    def _init_(self, config_path='config.json'):
        self.config_path = config_path
        self.project_path = Path.cwd()
        self.data_path = self.project_path / 'data'
        self.reports_path = self.project_path / 'reports'
        self.excel_path = self.project_path / 'excel_reports'

        # Create directories if they don't exist
        self.data_path.mkdir(exist_ok=True)
        self.reports_path.mkdir(exist_ok=True)
        self.excel_path.mkdir(exist_ok=True)

        logging.info("Business Intelligence Automator initialized")

    def load_data_from_csv(self):
        """
        Load data from CSV files
        """
        try:
            # Load all CSV data files
            self.sales_data = pd.read_csv(self.data_path / 'sales_data.csv')
            self.allowances_data = pd.read_csv(self.data_path / 'regional_allowances.csv')
            self.inventory_data = pd.read_csv(self.data_path / 'inventory_status.csv')
            self.competitor_data = pd.read_csv(self.data_path / 'discounts_competitors.csv')

            logging.info("Data loaded successfully from CSV files")
            return True

        except Exception as e:
            logging.error(f"Error loading data: {str(e)}")
            return False

    def process_sales_data(self):
        """
        Process and enrich sales data
        """
        try:
            # Convert Month to datetime
            self.sales_data['Month'] = pd.to_datetime(self.sales_data['Month'])

            # Calculate achievement percentage
            self.sales_data['Achievement_Percent'] = (
                self.sales_data['Actual_Sales'] / self.sales_data['Target_Sales'] * 100
            )

            # Add performance categories
            self.sales_data['Performance_Category'] = pd.cut(
                self.sales_data['Achievement_Percent'],
                bins=[0, 90, 100, 110, float('inf')],
                labels=['Below Target', 'Near Target', 'Target Met', 'Excellent']
            )

            # Calculate YTD metrics
            current_year = datetime.datetime.now().year
            ytd_data = self.sales_data[
                self.sales_data['Month'].dt.year == current_year
            ].groupby(['Region', 'Territory']).agg({
                'Actual_Sales': 'sum',
                'Target_Sales': 'sum',
                'Margin_Amount': 'sum'
            }).reset_index()

            ytd_data['YTD_Achievement'] = (
                ytd_data['Actual_Sales'] / ytd_data['Target_Sales'] * 100
            )

            self.ytd_summary = ytd_data

            logging.info("Sales data processed successfully")
            return True

        except Exception as e:
            logging.error(f"Error processing sales data: {str(e)}")
            return False

    def generate_regional_summary(self):
        """
        Generate regional performance summary
        """
        try:
            regional_summary = self.sales_data.groupby('Region').agg({
                'Actual_Sales': 'sum',
                'Target_Sales': 'sum',
                'Margin_Amount': 'sum',
                'Customer_Count': 'sum'
            }).reset_index()

            regional_summary['Achievement_Percent'] = (
                regional_summary['Actual_Sales'] / regional_summary['Target_Sales'] * 100
            )

            regional_summary['Margin_Percent'] = (
                regional_summary['Margin_Amount'] / regional_summary['Actual_Sales'] * 100
            )

            # Rank regions by sales
            regional_summary['Sales_Rank'] = regional_summary['Actual_Sales'].rank(
                ascending=False, method='dense'
            )

            self.regional_summary = regional_summary

            # Save to CSV
            regional_summary.to_csv(
                self.reports_path / f'regional_summary_{datetime.date.today()}.csv',
                index=False
            )

            logging.info("Regional summary generated successfully")
            return True

        except Exception as e:
            logging.error(f"Error generating regional summary: {str(e)}")
            return False

    def update_excel_dashboard(self):
        """
        Update Excel dashboard with latest data
        """
        try:
            # Create Excel workbook with multiple sheets
            excel_file = self.excel_path / 'BI_Dashboard.xlsx'

            with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
                # Write data to different sheets
                self.sales_data.to_excel(writer, sheet_name='Sales_Data', index=False)
                self.regional_summary.to_excel(writer, sheet_name='Regional_Summary', index=False)
                self.ytd_summary.to_excel(writer, sheet_name='YTD_Summary', index=False)
                self.allowances_data.to_excel(writer, sheet_name='Allowances', index=False)
                self.inventory_data.to_excel(writer, sheet_name='Inventory', index=False)
                self.competitor_data.to_excel(writer, sheet_name='Competitors', index=False)

            # Apply formatting using openpyxl
            self.format_excel_dashboard(excel_file)

            logging.info("Excel dashboard updated successfully")
            return True

        except Exception as e:
            logging.error(f"Error updating Excel dashboard: {str(e)}")
            return False

    def format_excel_dashboard(self, excel_file):
        """
        Apply formatting to Excel dashboard
        """
        try:
            wb = load_workbook(excel_file)

            # Format each sheet
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]

                # Format headers
                if ws.max_row > 0:
                    for cell in ws[1]:
                        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                        cell.font = Font(color="FFFFFF", bold=True)
                        cell.alignment = Alignment(horizontal="center")

                # Auto-adjust column widths
                for column in ws.columns:
                    max_length = 0
                    column_letter = column[0].column_letter
                    for cell in column:
                        try:
                            if len(str(cell.value)) > max_length:
                                max_length = len(str(cell.value))
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 50)
                    ws.column_dimensions[column_letter].width = adjusted_width

            wb.save(excel_file)
            logging.info("Excel formatting applied successfully")

        except Exception as e:
            logging.error(f"Error formatting Excel: {str(e)}")

    def generate_daily_report(self):
        """
        Generate daily flash report
        """
        try:
            today = datetime.date.today()
            yesterday = today - datetime.timedelta(days=1)

            # Filter data for yesterday
            yesterday_sales = self.sales_data[
                self.sales_data['Month'].dt.date == yesterday
            ]

            if len(yesterday_sales) == 0:
                # Use latest available data if no yesterday data
                latest_date = self.sales_data['Month'].max().date()
                yesterday_sales = self.sales_data[
                    self.sales_data['Month'].dt.date == latest_date
                ]

            # Generate summary metrics
            daily_summary = {
                'date': yesterday,
                'total_sales': yesterday_sales['Actual_Sales'].sum(),
                'total_target': yesterday_sales['Target_Sales'].sum(),
                'achievement_percent': (yesterday_sales['Actual_Sales'].sum() / 
                                      yesterday_sales['Target_Sales'].sum() * 100),
                'total_margin': yesterday_sales['Margin_Amount'].sum(),
                'regions_count': yesterday_sales['Region'].nunique(),
                'territories_count': yesterday_sales['Territory'].nunique()
            }

            # Create daily report
            report_content = self.create_daily_report_content(daily_summary, yesterday_sales)

            # Save report
            report_file = self.reports_path / f'daily_report_{today}.txt'
            with open(report_file, 'w') as f:
                f.write(report_content)

            logging.info("Daily report generated successfully")
            return report_file, daily_summary

        except Exception as e:
            logging.error(f"Error generating daily report: {str(e)}")
            return None, None

    def create_daily_report_content(self, summary, detailed_data):
        """
        Create formatted daily report content
        """
        content = f"""
        ============================================
        DAILY BUSINESS INTELLIGENCE FLASH REPORT
        ============================================

        Report Date: {summary['date']}
        Generated: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

        EXECUTIVE SUMMARY
        ================
        Total Sales: â‚¹{summary['total_sales']:,.0f}
        Total Target: â‚¹{summary['total_target']:,.0f}
        Achievement: {summary['achievement_percent']:.1f}%
        Total Margin: â‚¹{summary['total_margin']:,.0f}

        Coverage:
        - Regions: {summary['regions_count']}
        - Territories: {summary['territories_count']}

        REGIONAL BREAKDOWN
        ==================
        """

        # Add regional breakdown
        regional_breakdown = detailed_data.groupby('Region').agg({
            'Actual_Sales': 'sum',
            'Target_Sales': 'sum',
            'Achievement_Percent': 'mean'
        }).round(1)

        for region, data in regional_breakdown.iterrows():
            content += f"\n{region:15}: Sales â‚¹{data['Actual_Sales']:>10,.0f} | Target â‚¹{data['Target_Sales']:>10,.0f} | Achievement {data['Achievement_Percent']:>6.1f}%"

        content += "\n\n" + "="*50
        content += "\nReport generated by BI Automation System"

        return content

    def send_email_reports(self, daily_summary, report_file):
        """
        Send email reports to stakeholders
        """
        try:
            # Email configuration (would be loaded from config in production)
            smtp_server = "smtp.company.com"
            smtp_port = 587
            sender_email = "bi.reports@company.com"
            sender_password = "password"  # Use environment variables in production

            # Recipients
            recipients = [
                "management@company.com",
                "analytics.team@company.com"
            ]

            # Create message
            msg = MIMEMultipart()
            msg['From'] = sender_email
            msg['To'] = ", ".join(recipients)
            msg['Subject'] = f"Daily BI Report - {daily_summary['date']}"

            # Email body
            body = f"""
            Dear Team,

            Please find attached the daily business intelligence report for {daily_summary['date']}.

            Key Highlights:
            - Total Sales: â‚¹{daily_summary['total_sales']:,.0f}
            - Achievement: {daily_summary['achievement_percent']:.1f}%
            - Total Margin: â‚¹{daily_summary['total_margin']:,.0f}

            The detailed report is attached for your review.

            Best regards,
            BI Analytics Team
            """

            msg.attach(MIMEText(body, 'plain'))

            # Attach report file
            with open(report_file, "rb") as attachment:
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(attachment.read())
                encoders.encode_base64(part)
                part.add_header(
                    'Content-Disposition',
                    f'attachment; filename= {report_file.name}'
                )
                msg.attach(part)

            # Send email (commented out for demo)
            # server = smtplib.SMTP(smtp_server, smtp_port)
            # server.starttls()
            # server.login(sender_email, sender_password)
            # text = msg.as_string()
            # server.sendmail(sender_email, recipients, text)
            # server.quit()

            logging.info("Email reports prepared successfully")
            return True

        except Exception as e:
            logging.error(f"Error sending email reports: {str(e)}")
            return False

    def backup_data(self):
        """
        Create backup of processed data
        """
        try:
            backup_dir = self.project_path / 'backups' / str(datetime.date.today())
            backup_dir.mkdir(parents=True, exist_ok=True)

            # Backup processed data
            self.sales_data.to_pickle(backup_dir / 'sales_data_processed.pkl')
            self.regional_summary.to_pickle(backup_dir / 'regional_summary.pkl')
            self.ytd_summary.to_pickle(backup_dir / 'ytd_summary.pkl')

            logging.info(f"Data backup created in {backup_dir}")
            return True

        except Exception as e:
            logging.error(f"Error creating backup: {str(e)}")
            return False

    def run_full_automation(self):
        """
        Run complete automation workflow
        """
        logging.info("Starting full automation workflow")

        try:
            # Step 1: Load data
            if not self.load_data_from_csv():
                return False

            # Step 2: Process sales data
            if not self.process_sales_data():
                return False

            # Step 3: Generate regional summary
            if not self.generate_regional_summary():
                return False

            # Step 4: Update Excel dashboard
            if not self.update_excel_dashboard():
                return False

            # Step 5: Generate daily report
            report_file, daily_summary = self.generate_daily_report()
            if not report_file:
                return False

            # Step 6: Send email reports
            if not self.send_email_reports(daily_summary, report_file):
                return False

            # Step 7: Backup data
            if not self.backup_data():
                return False

            logging.info("Full automation workflow completed successfully")
            return True

        except Exception as e:
            logging.error(f"Error in full automation workflow: {str(e)}")
            return False

def create_kpi_calculator():
    """
    Create KPI calculation functions
    """

    class KPICalculator:
        @staticmethod
        def calculate_achievement_rate(actual, target):
            return (actual / target * 100) if target > 0 else 0

        @staticmethod
        def calculate_growth_rate(current, previous):
            return ((current - previous) / previous * 100) if previous > 0 else 0

        @staticmethod
        def calculate_market_share(regional_sales, total_sales):
            return (regional_sales / total_sales * 100) if total_sales > 0 else 0

        @staticmethod
        def get_performance_status(achievement_percent):
            if achievement_percent >= 110:
                return "Excellent"
            elif achievement_percent >= 100:
                return "Good"
            elif achievement_percent >= 90:
                return "Average"
            else:
                return "Below Target"

    return KPICalculator()

def schedule_automation():
    """
    Schedule automation to run at specific times
    """
    import schedule
    import time

    def daily_job():
        automator = BusinessIntelligenceAutomator()
        automator.run_full_automation()

    # Schedule daily report at 8:00 AM
    schedule.every().day.at("08:00").do(daily_job)

    # Schedule weekly comprehensive report on Mondays
    schedule.every().monday.at("09:00").do(daily_job)

    logging.info("Automation scheduled successfully")

    # Keep the script running
    while True:
        schedule.run_pending()
        time.sleep(60)  # Check every minute

if _name_ == "_main_":
    # Run automation
    automator = BusinessIntelligenceAutomator()

    # Run full automation workflow
    success = automator.run_full_automation()

    if success:
        print("Automation completed successfully!")
        logging.info("Script execution completed successfully")
    else:
        print("Automation failed. Check logs for details.")
        logging.error("Script execution failed")