"""
Fixed On-Call Standby Roster Email Reminder System
Handles Excel with dates in rows 0-2 instead of column headers
"""

import pandas as pd
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from datetime import datetime, timedelta
import json
import os
import sys
import glob
from pathlib import Path
import re


class RosterReminderSystem:
    def __init__(self, excel_file, config_file='config.json'):
        self.excel_file = excel_file
        self.config_file = config_file
        self.config = self.load_config()
        self.roster_df = None
        self.date_map = {}  # Maps column index to date
        
    def load_config(self):
        """Load configuration from environment variables (for GitHub Actions)"""
        # Check if running in GitHub Actions (environment variables are set)
        if os.getenv("SENDER_EMAIL"):
            return {
                "smtp_server": os.getenv("SMTP_SERVER", "smtp.gmail.com"),
                "smtp_port": int(os.getenv("SMTP_PORT", "587")),
                "sender_email": os.getenv("SENDER_EMAIL"),
                "sender_password": os.getenv("SENDER_PASSWORD"),
                "employee_emails": {
                    "Sangitha(L3)": os.getenv("RECIPIENT_EMAIL", os.getenv("SENDER_EMAIL"))
                },
                "reminder_times": ["10:00", "18:00"],
                "days_before": 1
            }
        # Fallback to config.json if not in GitHub Actions
        elif os.path.exists(self.config_file):
            with open(self.config_file, 'r') as f:
                return json.load(f)
        else:
            return self.create_default_config()
    
    def create_default_config(self):
        """Create default configuration"""
        default_config = {
            "smtp_server": "smtp.gmail.com",
            "smtp_port": 587,
            "sender_email": "ssangi512@gmail.com",
            "sender_password": "your_app_password_here",
            "employee_emails": {
                "Sangitha(L3)": "sangitha.srinivasan@csgi.com"
            },
            "reminder_times": ["10:00", "18:00"],
            "days_before": 1
        }
        
        with open(self.config_file, 'w') as f:
            json.dump(default_config, indent=4, fp=f)
        
        return default_config
    
    def parse_excel_roster(self):
        """Parse the Excel file with custom date handling"""
        try:
            # Read Excel file - don't skip any rows initially
            df = pd.read_excel(self.excel_file, sheet_name=0, header=None)
            
            print(f"Successfully loaded roster: {df.shape[0]} rows × {df.shape[1]} columns")
            
            # Parse date mapping from first 3 rows
            self.date_map = self.build_date_map(df)
            
            # Store the full dataframe (rows 3+ contain employee data)
            self.roster_df = df
            
            return self.roster_df
            
        except Exception as e:
            print(f"Error parsing Excel file: {e}")
            return None
    
    def build_date_map(self, df):
        """Build mapping of column index to date from rows 1 and 3"""
        date_map = {}
        current_month_year = None
        
        for col_idx in range(df.shape[1]):
            # Row 1 contains month-year headers
            # Row 2 contains day names (Monday, Tuesday, etc.)
            # Row 3 contains day numbers
            month_year_cell = str(df.iloc[1, col_idx]) if pd.notna(df.iloc[1, col_idx]) else None
            day_num_cell = str(df.iloc[3, col_idx]) if pd.notna(df.iloc[3, col_idx]) else None
            
            # Check if this column has a month/year header
            if month_year_cell and month_year_cell != 'nan':
                # Try to parse month-year (e.g., "MARCH-2026", "MAY-2023")
                match = re.search(r'([A-Z]+).*?(\d{4})', month_year_cell.upper())
                if match:
                    month_name, year = match.groups()
                    # Clean up month name
                    month_name = month_name.strip().rstrip('-')
                    current_month_year = (month_name, year)
            
            # Try to construct a date if we have month/year and day number
            if current_month_year and day_num_cell and day_num_cell != 'nan':
                try:
                    # Day number might be in row 3
                    day_num = int(float(day_num_cell))
                    
                    # Skip if day number is not valid (1-31)
                    if day_num < 1 or day_num > 31:
                        continue
                    
                    month_name, year = current_month_year
                    
                    # Convert month name to number
                    month_num = datetime.strptime(month_name[:3], '%b').month
                    
                    # Create date
                    date_obj = datetime(int(year), month_num, day_num).date()
                    date_map[col_idx] = date_obj
                    
                except (ValueError, TypeError) as e:
                    # Skip columns that don't have valid dates
                    pass
        
        print(f"Found {len(date_map)} date columns")
        if date_map:
            first_date = min(date_map.values())
            last_date = max(date_map.values())
            print(f"Date range: {first_date} to {last_date}")
        
        return date_map
    
    def find_upcoming_shifts(self, target_date=None):
        """Find employees with shifts on the target date"""
        if self.roster_df is None:
            self.parse_excel_roster()
        
        if target_date is None:
            days_before = self.config.get('days_before', 1)
            target_date = datetime.now().date() + timedelta(days=days_before)
        
        upcoming_shifts = []
        
        # Find columns that match the target date
        matching_columns = [col_idx for col_idx, date in self.date_map.items() if date == target_date]
        
        if not matching_columns:
            return upcoming_shifts
        
        # Employee names start from row 4 (0-indexed)
        # Row 0: misc, Row 1: month/year, Row 2: day names, Row 3: day numbers/labels
        employee_start_row = 4
        
        # Iterate through employee rows
        for row_idx in range(employee_start_row, self.roster_df.shape[0]):
            employee_name = self.roster_df.iloc[row_idx, 0]  # First column has names
            
            # Skip if name is empty or NaN
            if pd.isna(employee_name) or str(employee_name).strip() == '':
                continue
            
            employee_name = str(employee_name).strip()
            
            # Check if this employee has a shift on target date
            for col_idx in matching_columns:
                cell_value = self.roster_df.iloc[row_idx, col_idx]
                
                # Check if cell contains "1" (weekday) or "2" (weekend)
                if pd.notna(cell_value) and str(cell_value).strip() in ['1', '2', '1.0', '2.0']:
                    shift_type = "Weekday Support" if str(cell_value).strip() in ['1', '1.0'] else "Weekend Support"
                    
                    # Check if this employee is in our config
                    if employee_name in self.config['employee_emails']:
                        upcoming_shifts.append({
                            'employee': employee_name,
                            'date': target_date,
                            'shift_info': shift_type
                        })
                        break  # Only add once per employee per date
        
        return upcoming_shifts
    
    def send_reminder_email(self, employee_name, shift_date, shift_info='Standby Support'):
        """Send reminder email to employee"""
        email_address = self.config['employee_emails'].get(employee_name)
        
        if not email_address:
            print(f"No email address found for {employee_name}")
            return False
        
        # Determine time of day for email context
        current_hour = datetime.now().hour
        if current_hour < 12:
            time_context = "Morning Reminder"
            greeting_context = "Good morning"
        else:
            time_context = "Evening Reminder"
            greeting_context = "Good evening"
        
        # Create email message
        msg = MIMEMultipart('alternative')
        msg['Subject'] = f'{time_context}: On-Call Standby Support Tomorrow - {shift_date.strftime("%b %d")}'
        msg['From'] = self.config['sender_email']
        msg['To'] = email_address
        
        # Email body
        text_content = f"""
{greeting_context} {employee_name.split('(')[0]},

This is a reminder that you are scheduled for on-call standby support tomorrow:

Date: {shift_date.strftime('%A, %B %d, %Y')}
Shift: {shift_info}

Please ensure you are prepared and available for the standby shift.

Best regards,
On-Call Reminder System
        """
        
        html_content = f"""
<html>
  <body>
    <p>{greeting_context} <strong>{employee_name.split('(')[0]}</strong>,</p>
    
    <p>This is a <strong style="color: #2563eb;">{time_context.lower()}</strong> that you are scheduled for <strong>on-call standby support tomorrow</strong>:</p>
    
    <table style="border: 2px solid #2563eb; border-radius: 5px; padding: 15px; margin: 15px 0; background-color: #eff6ff;">
      <tr>
        <td style="padding: 5px;"><strong>📅 Date:</strong></td>
        <td style="padding: 5px;">{shift_date.strftime('%A, %B %d, %Y')}</td>
      </tr>
      <tr>
        <td style="padding: 5px;"><strong>🔔 Shift:</strong></td>
        <td style="padding: 5px;">{shift_info}</td>
      </tr>
    </table>
    
    <p>Please ensure you are prepared and available for the standby shift.</p>
    
    <p style="color: #666; font-size: 12px; margin-top: 20px;">
    You will receive reminders at 10:00 AM and 6:00 PM the day before your shift.
    </p>
    
    <p>Best regards,<br>
    <em>On-Call Reminder System</em></p>
  </body>
</html>
        """
        
        part1 = MIMEText(text_content, 'plain')
        part2 = MIMEText(html_content, 'html')
        
        msg.attach(part1)
        msg.attach(part2)
        
        # Send email
        try:
            # Check if using SSL port (465) or TLS port (587)
            if self.config['smtp_port'] == 465:
                # Use SMTP_SSL for port 465
                import smtplib
                with smtplib.SMTP_SSL(self.config['smtp_server'], self.config['smtp_port']) as server:
                    server.login(self.config['sender_email'], self.config['sender_password'])
                    server.send_message(msg)
            else:
                # Use SMTP with STARTTLS for port 587
                with smtplib.SMTP(self.config['smtp_server'], self.config['smtp_port']) as server:
                    server.starttls()
                    server.login(self.config['sender_email'], self.config['sender_password'])
                    server.send_message(msg)
            
            print(f"✓ Reminder sent to {employee_name} ({email_address})")
            return True
            
        except Exception as e:
            print(f"✗ Failed to send email to {employee_name}: {e}")
            return False
    
    def check_and_send_reminders(self):
        """Main function to check roster and send reminders"""
        print(f"\n{'='*60}")
        print(f"Running reminder check at {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        print(f"{'='*60}\n")
        
        # Parse roster
        if self.parse_excel_roster() is None:
            print("Failed to parse roster. Exiting.")
            return
        
        # Find upcoming shifts
        upcoming_shifts = self.find_upcoming_shifts()
        
        if not upcoming_shifts:
            print("No shifts scheduled for tomorrow.")
            return
        
        print(f"Found {len(upcoming_shifts)} shift(s) scheduled for tomorrow:\n")
        
        # Send reminders
        success_count = 0
        for shift in upcoming_shifts:
            print(f"Processing: {shift['employee']} - {shift['date']} ({shift['shift_info']})")
            if self.send_reminder_email(
                shift['employee'], 
                shift['date'], 
                shift.get('shift_info', 'Standby Support')
            ):
                success_count += 1
        
        print(f"\n{'='*60}")
        print(f"Reminder check complete: {success_count}/{len(upcoming_shifts)} emails sent")
        print(f"{'='*60}\n")
    
    def preview_roster(self, days=14):
        """Preview upcoming shifts for the next N days"""
        if self.parse_excel_roster() is None:
            print("Failed to parse roster.")
            return
        
        print(f"\n{'='*60}")
        print(f"ROSTER PREVIEW - Next {days} days")
        print(f"{'='*60}\n")
        
        for i in range(days):
            check_date = datetime.now().date() + timedelta(days=i)
            shifts = self.find_upcoming_shifts(check_date)
            
            if shifts:
                print(f"{check_date.strftime('%A, %B %d, %Y')}:")
                for shift in shifts:
                    email = self.config['employee_emails'].get(shift['employee'], 'No email configured')
                    print(f"  - {shift['employee']}: {shift['shift_info']} ({email})")
            else:
                print(f"{check_date.strftime('%A, %B %d, %Y')}: No shifts")
        
        print(f"\n{'='*60}\n")


def find_roster_file():
    """Find the most recent roster Excel file"""
    # Look for Excel files matching roster pattern
    excel_files = glob.glob("Standby_Roster*.xlsx") + glob.glob("*Roster*.xlsx")
    
    if not excel_files:
        # Fallback: look for any Excel file
        excel_files = glob.glob("*.xlsx")
    
    if not excel_files:
        return None
    
    # Return the most recently modified file
    excel_files.sort(key=lambda x: os.path.getmtime(x), reverse=True)
    return excel_files[0]


def main():
    """Main entry point"""
    # Try to auto-detect roster file
    excel_file = find_roster_file()
    
    if not excel_file:
        print("Error: No Excel roster file found!")
        print(f"Current directory: {os.getcwd()}")
        print(f"Files in directory: {os.listdir('.')}")
        sys.exit(1)
    
    print(f"Using roster file: {excel_file}")
    
    # Initialize the reminder system
    reminder_system = RosterReminderSystem(excel_file)
    
    # Check and send reminders
    reminder_system.check_and_send_reminders()


if __name__ == "__main__":
    main()
