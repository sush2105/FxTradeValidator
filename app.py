import os
import logging
from flask import Flask, render_template, request, jsonify, flash, redirect, url_for, send_file
from flask_mail import Mail, Message
from trade_validator import TradeValidator
from email_service import EmailService
from datetime import datetime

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
    """Search for multiple trade IDs"""
    try:
        trade_ids_input = request.form.get('trade_id', '').strip()
        
        if not trade_ids_input:
            flash('Please enter Trade ID(s)', 'error')
            return redirect(url_for('index'))
        
        # Parse multiple trade IDs (comma, space, or newline separated)
        import re
        trade_ids = re.split(r'[,\s\n]+', trade_ids_input)
        trade_ids = [tid.strip() for tid in trade_ids if tid.strip()]
        
        if len(trade_ids) > 50:
            flash('Maximum 50 trades can be searched at once', 'error')
            return redirect(url_for('index'))
        
        # Load and validate data
        trade_validator.load_data()
        trade_validator.validate_all_trades()
        
        # Search for all trades
        found_trades = []
        not_found_trades = []
        
        for trade_id in trade_ids:
            trade_found = trade_validator.search_trade(trade_id)
            if trade_found:
                found_trades.append({
                    'trade_id': trade_id,
                    'data': trade_found
                })
            else:
                not_found_trades.append(trade_id)
        
        if found_trades:
            flash(f'Found {len(found_trades)} trade(s) successfully!', 'success')
            if not_found_trades:
                flash(f'Not found: {", ".join(not_found_trades)}', 'warning')
        else:
            flash('No trades found', 'error')
            return redirect(url_for('index'))
        
        return render_template('index.html', 
                             trades_found=True, 
                             search_input=trade_ids_input,
                             found_trades=found_trades,
                             not_found_trades=not_found_trades)
            
    except Exception as e:
        logging.error(f"Error searching trades: {str(e)}")
        flash(f'Error searching trades: {str(e)}', 'error')
        return redirect(url_for('index'))

@app.route('/send_email', methods=['POST'])
def send_email():
    """Send validation report via email"""
    try:
        trade_id = request.form.get('trade_id', '').strip()
        
        if not trade_id:
            flash('Trade ID is required', 'error')
            return redirect(url_for('index'))
        
        # Generate validation report for requested trades
        report_path = trade_validator.generate_validation_report(trade_id)
        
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

@app.route('/export_excel')
def export_excel():
    """Export validation report as Excel file"""
    try:
        # Load and validate data
        trade_validator.load_data()
        trade_validator.validate_all_trades()
        
        # Generate validation report for all trades
        report_path = trade_validator.generate_validation_report()
        
        if os.path.exists(report_path):
            return send_file(
                report_path,
                as_attachment=True,
                download_name=f"Trade_Validation_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            flash('Error generating Excel report', 'error')
            return redirect(url_for('index'))
            
    except Exception as e:
        logging.error(f"Error exporting Excel: {str(e)}")
        flash(f'Error exporting Excel: {str(e)}', 'error')
        return redirect(url_for('index'))

@app.route('/download_sample_data')
def download_sample_data():
    """Download sample trade data file"""
    try:
        sample_path = './data/FX_Trade_Data.xlsx'
        if os.path.exists(sample_path):
            return send_file(
                sample_path,
                as_attachment=True,
                download_name=f"FX_Sample_Data_{datetime.now().strftime('%Y%m%d')}.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        else:
            flash('Sample data file not found', 'error')
            return redirect(url_for('index'))
            
    except Exception as e:
        logging.error(f"Error downloading sample data: {str(e)}")
        flash(f'Error downloading sample data: {str(e)}', 'error')
        return redirect(url_for('index'))

@app.route('/generate_daily_trades', methods=['POST'])
def generate_daily_trades():
    """Generate daily trades (15 trades with 1-2 discrepancies)"""
    try:
        import sys
        sys.path.append('.')
        from create_sample_data import create_daily_trades
        
        new_trades_count = create_daily_trades()
        flash(f'Generated {new_trades_count} new daily trades successfully!', 'success')
        
    except Exception as e:
        logging.error(f"Error generating daily trades: {str(e)}")
        flash(f'Error generating daily trades: {str(e)}', 'error')
    
    return redirect(url_for('index'))

@app.route('/setup_email')
def setup_email():
    """Setup email configuration"""
    flash('Email setup: Please configure MAIL_USERNAME and MAIL_PASSWORD environment variables for email functionality', 'info')
    return redirect(url_for('index'))

@app.route('/health')
def health_check():
    """Health check endpoint"""
    return jsonify({'status': 'healthy', 'service': 'FX Trade Validator'})

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
