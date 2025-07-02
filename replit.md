# FX Trade Data Validator

## Overview

The FX Trade Data Validator is a Flask-based web application designed to validate foreign exchange (FX) spot trade data against a comprehensive set of data quality rules. The system provides a web interface for searching specific trades, performing validation checks, and generating detailed validation reports that can be emailed to stakeholders.

## System Architecture

### Frontend Architecture
- **Framework**: Bootstrap 5.3.0 with custom CSS styling
- **UI Components**: Responsive web interface using HTML templates with Jinja2 templating
- **Styling**: Custom CSS with CSS custom properties (variables) for consistent theming
- **Icons**: Font Awesome 6.4.0 for enhanced visual elements
- **User Experience**: Card-based layout with hover effects and gradient backgrounds

### Backend Architecture
- **Framework**: Flask (Python web framework)
- **Structure**: Modular architecture with separate service classes
- **Core Components**:
  - `app.py`: Main Flask application with route definitions
  - `trade_validator.py`: Core validation logic and data processing
  - `email_service.py`: Email functionality with dual delivery methods
  - `main.py`: Application entry point

## Key Components

### TradeValidator Class
- **Purpose**: Handles loading, validation, and analysis of FX trade data
- **Data Sources**: Excel files (`FX_Trade_Data.xlsx` and `DQ_Rules_Extended.xlsx`)
- **Validation Logic**: Comprehensive rule-based validation system
- **Report Generation**: Creates Excel reports with formatted validation results
- **Backup Strategy**: Includes sample data structure creation when source files are unavailable

### EmailService Class
- **Dual Delivery**: Primary Flask-Mail integration with smtplib fallback
- **Recipients**: Pre-configured recipient list for automated reporting
- **Attachment Support**: Excel report attachment functionality
- **Error Handling**: Graceful degradation with comprehensive error logging

### Web Interface
- **Search Functionality**: Trade ID-based search and validation
- **Flash Messaging**: User feedback system for success/error states
- **Responsive Design**: Mobile-friendly Bootstrap-based interface

## Data Flow

1. **Data Loading**: Trade data and validation rules loaded from Excel files in `/mnt/data/`
2. **Trade Search**: User submits trade ID through web form
3. **Validation Process**: Trade data validated against defined rules
4. **Report Generation**: Excel validation report created with formatting
5. **Email Delivery**: Report automatically sent to configured recipients
6. **User Feedback**: Results displayed via web interface with flash messages

## External Dependencies

### Python Packages
- **Flask**: Web framework and routing
- **Flask-Mail**: Email functionality
- **pandas**: Data manipulation and analysis
- **numpy**: Numerical computations
- **openpyxl**: Excel file reading/writing with formatting

### Email Configuration
- **SMTP Server**: Configurable (default: Gmail SMTP)
- **Authentication**: Environment variable-based credentials
- **TLS Support**: Secure email transmission

### Data Storage
- **File-based**: Excel files for trade data and validation rules
- **Path Configuration**: Fixed paths in `/mnt/data/` directory
- **Backup Handling**: Sample data generation when files unavailable

## Deployment Strategy

### Environment Configuration
- **Secret Management**: Environment variables for sensitive data
- **Email Settings**: Configurable SMTP settings via environment variables
- **Debug Mode**: Development-friendly debug settings
- **Port Configuration**: Standard Flask development server (0.0.0.0:5000)

### File System Requirements
- **Data Directory**: `/mnt/data/` for Excel data files
- **Static Assets**: CSS and other static files served via Flask
- **Template System**: Jinja2 templates in `/templates/` directory

### Security Considerations
- **Session Management**: Configurable session secret key
- **Input Validation**: Trade ID validation and sanitization
- **Error Handling**: Comprehensive logging and graceful error recovery

## Recent Enhancements (June 30, 2025)

### Multi-Trade Search Capability
- **Enhanced Search Engine**: Now supports searching multiple Trade IDs simultaneously
- **Input Flexibility**: Accepts comma, space, or newline-separated Trade IDs
- **Batch Processing**: Can process up to 50 trades per search query
- **Comprehensive Results**: Displays individual validation results for each trade

### Direct Excel Export System
- **Download Validation Reports**: Direct Excel export functionality without email dependency
- **Sample Data Download**: Users can download the sample trade data file locally
- **Timestamped Reports**: Auto-generated filenames with date/time stamps

### Automated Trade Generation
- **Daily Trade Generator**: Creates 15 new trades daily with realistic data
- **Built-in Discrepancies**: Automatically includes 1-2 trades with validation errors
- **Data Continuity**: Appends to existing data while maintaining unique Trade IDs

### Enhanced User Interface
- **Night Mode Toggle**: Full dark/light theme switching with localStorage persistence
- **Responsive Design**: Mobile-optimized interface with improved button layouts
- **Professional Styling**: Enhanced gradients, animations, and visual feedback
- **System Tools Panel**: Centralized data management and export functions

### Improved User Experience
- **Loading States**: Visual feedback during form submissions and processing
- **Auto-dismiss Alerts**: Success messages automatically close after 5 seconds
- **Form Validation**: Enhanced client-side validation with Bootstrap styling
- **Smooth Scrolling**: Automatic navigation to results and alerts

## Latest Updates (July 2, 2025)

### Excel Export System - Fixed & Enhanced
- **Professional 5-Tab Reports**: Dashboard, Trades Received, Trade Validation, CDE Rules, Raw Data
- **Client-Ready Formatting**: Professional styling with emojis, color coding, and clear messaging
- **Filtered Data**: Reports now only include requested trades, not all trades in database
- **Fixed Export Issues**: Resolved merged cell conflicts and path handling for reliable downloads

### Report Structure Enhancements
- **Dashboard Tab**: Trade ID → Rule Checked → Pass/Fail → Professional Comments format
- **CDE Failed Column**: Shows "🎉 Congrats, All CDE Passed, No issue Observed" or "⚠️ Failed Rules: [Rule Names]"
- **Merged Rule Columns**: Combined status + message in single columns (no more separate status/message)
- **Professional Messaging**: Eye-catching format with status icons and clear language

### Advanced Features
- **Multi-Trade Search**: Search multiple Trade IDs simultaneously (comma/space/newline separated)
- **Direct Excel Download**: Export validation reports without email dependency
- **Daily Trade Generator**: Creates 15 trades with 1-2 validation discrepancies
- **Enhanced Dark Mode**: Consistent fonts, colors, and professional styling
- **Robust Error Handling**: Better error messages and graceful failure recovery

## Changelog

```
Changelog:
- July 2, 2025: Fixed Excel export issues, enhanced professional reporting, client-ready formatting
- June 30, 2025: Enhanced multi-trade search, Excel export, daily trade generation, night mode
- June 30, 2025: Initial setup with basic trade validation functionality
```

## User Preferences

```
Preferred communication style: Simple, everyday language.
```