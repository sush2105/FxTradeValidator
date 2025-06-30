import os
import logging
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from flask_mail import Message

class EmailService:
    def __init__(self, mail_instance):
        self.mail = mail_instance
        self.recipients = [
            'abhie2206@gmail.com',
            'abhishek.rathore@irsisoftware.com'
        ]
        
    def send_validation_report(self, report_path, trade_id):
        """Send validation report via email"""
        try:
            # Try Flask-Mail first
            if self._send_with_flask_mail(report_path, trade_id):
                return True
            
            # Fallback to smtplib
            return self._send_with_smtplib(report_path, trade_id)
            
        except Exception as e:
            logging.error(f"Error sending email: {str(e)}")
            return False
    
    def _send_with_flask_mail(self, report_path, trade_id):
        """Send email using Flask-Mail"""
        try:
            msg = Message(
                subject="Trade Analysis Report",
                recipients=self.recipients,
                body=self._get_email_body()
            )
            
            # Attach the validation report
            if os.path.exists(report_path):
                with open(report_path, 'rb') as f:
                    msg.attach(
                        filename="Trade_Validation_Report.xlsx",
                        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        data=f.read()
                    )
            
            self.mail.send(msg)
            logging.info(f"Email sent successfully via Flask-Mail for Trade ID: {trade_id}")
            return True
            
        except Exception as e:
            logging.error(f"Flask-Mail sending failed: {str(e)}")
            return False
    
    def _send_with_smtplib(self, report_path, trade_id):
        """Send email using smtplib as fallback"""
        try:
            # Email configuration
            smtp_server = os.getenv('MAIL_SERVER', 'smtp.gmail.com')
            smtp_port = int(os.getenv('MAIL_PORT', '587'))
            username = os.getenv('MAIL_USERNAME', '')
            password = os.getenv('MAIL_PASSWORD', '')
            sender_email = os.getenv('MAIL_DEFAULT_SENDER', username)
            
            if not username or not password:
                logging.error("Email credentials not configured")
                return False
            
            # Create message
            msg = MIMEMultipart()
            msg['From'] = sender_email
            msg['To'] = ', '.join(self.recipients)
            msg['Subject'] = "Trade Analysis Report"
            
            # Add body
            body = self._get_email_body()
            msg.attach(MIMEText(body, 'plain'))
            
            # Attach validation report
            if os.path.exists(report_path):
                with open(report_path, "rb") as attachment:
                    part = MIMEBase('application', 'octet-stream')
                    part.set_payload(attachment.read())
                
                encoders.encode_base64(part)
                part.add_header(
                    'Content-Disposition',
                    f'attachment; filename= Trade_Validation_Report.xlsx'
                )
                msg.attach(part)
            
            # Send email
            server = smtplib.SMTP(smtp_server, smtp_port)
            server.starttls()
            server.login(username, password)
            server.send_message(msg)
            server.quit()
            
            logging.info(f"Email sent successfully via smtplib for Trade ID: {trade_id}")
            return True
            
        except Exception as e:
            logging.error(f"smtplib sending failed: {str(e)}")
            return False
    
    def _get_email_body(self):
        """Get the email body content"""
        return """Hello Abhishek,

Please be advised that the Trade analysis on the trades provided by you is complete and is attached along with this email.

Thank You.

Regards,
ABCD"""
