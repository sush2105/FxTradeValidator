import os
import logging
from flask import Flask, render_template, request, jsonify, flash, redirect, url_for
from flask_mail import Mail, Message
from trade_validator import TradeValidator
from email_service import EmailService

logging.basicConfig(level=logging.DEBUG)

app = Flask(__name__)
app.secret_key = os.environ.get("SESSION_SECRET", "default_secret_key_for_development")

# Flask-Mail configuration
app.config['MAIL_SERVER'] = os.getenv('MAIL_SERVER', 'smtp.gmail.com')
app.config['MAIL_PORT'] = int(os.getenv('MAIL_PORT', '587'))
app.config['MAIL_USE_TLS'] = True
app.config['MAIL_USE_SSL'] = False
app.config['MAIL_USERNAME'] = os.getenv('MAIL_USERNAME', '')
app.config['MAIL_PASSWORD'] = os.getenv('MAIL_PASSWORD', '')
app.config['MAIL_DEFAULT_SENDER'] = os.getenv('MAIL_DEFAULT_SENDER', 'noreply@example.com')

mail = Mail(app)

# Initialize services
trade_validator = TradeValidator()
email_service = EmailService(mail)

@app.route('/')
def index():
    """Main page with trade search functionality"""
    return render_template('index.html')

@app.route('/search_trade', methods=['POST'])
def search_trade():
    """Search for a specific trade by ID"""
    try:
        trade_id = request.form.get('trade_id', '').strip()
        
        if not trade_id:
            flash('Please enter a Trade ID', 'error')
            return redirect(url_for('index'))
        
        # Load and validate data
        trade_validator.load_data()
        trade_validator.validate_all_trades()
        
        # Search for the trade
        trade_found = trade_validator.search_trade(trade_id)
        
        if trade_found:
            flash(f'Trade ID {trade_id} found successfully!', 'success')
            return render_template('index.html', 
                                 trade_found=True, 
                                 trade_id=trade_id,
                                 trade_data=trade_found)
        else:
            flash(f'Trade ID {trade_id} not found', 'error')
            return redirect(url_for('index'))
            
    except Exception as e:
        logging.error(f"Error searching trade: {str(e)}")
        flash(f'Error searching trade: {str(e)}', 'error')
        return redirect(url_for('index'))

@app.route('/send_email', methods=['POST'])
def send_email():
    """Send validation report via email"""
    try:
        trade_id = request.form.get('trade_id', '').strip()
        
        if not trade_id:
            flash('Trade ID is required', 'error')
            return redirect(url_for('index'))
        
        # Generate validation report
        report_path = trade_validator.generate_validation_report()
        
        # Send email with report
        email_sent = email_service.send_validation_report(report_path, trade_id)
        
        if email_sent:
            flash('Validation report sent successfully!', 'success')
        else:
            flash('Failed to send email. Please try again.', 'error')
            
    except Exception as e:
        logging.error(f"Error sending email: {str(e)}")
        flash(f'Error sending email: {str(e)}', 'error')
    
    return redirect(url_for('index'))

@app.route('/health')
def health_check():
    """Health check endpoint"""
    return jsonify({'status': 'healthy', 'service': 'FX Trade Validator'})

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
