import pandas as pd
import numpy as np
import os
import logging
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils.dataframe import dataframe_to_rows
import re
from datetime import datetime

class TradeValidator:
    def __init__(self):
        self.trades_df = None
        self.rules_df = None
        self.validation_results = []
        self.trade_data_path = './data/FX_Trade_Data.xlsx'
        self.rules_data_path = './data/DQ_Rules_Extended.xlsx'
        
    def load_data(self):
        """Load trade data and validation rules from Excel files"""
        try:
            # Load trade data
            if os.path.exists(self.trade_data_path):
                self.trades_df = pd.read_excel(self.trade_data_path)
                logging.info(f"Loaded {len(self.trades_df)} trades from {self.trade_data_path}")
            else:
                # Create sample data structure if file doesn't exist
                logging.warning(f"Trade data file not found at {self.trade_data_path}")
                self.trades_df = self._create_sample_trade_structure()
            
            # Load validation rules
            if os.path.exists(self.rules_data_path):
                self.rules_df = pd.read_excel(self.rules_data_path)
                logging.info(f"Loaded {len(self.rules_df)} rules from {self.rules_data_path}")
            else:
                # Create sample rules structure if file doesn't exist
                logging.warning(f"Rules data file not found at {self.rules_data_path}")
                self.rules_df = self._create_sample_rules_structure()
                
        except Exception as e:
            logging.error(f"Error loading data: {str(e)}")
            raise
    
    def _create_sample_trade_structure(self):
        """Create sample trade data structure when file is not available"""
        columns = [
            'Trade_ID', 'Trader_ID', 'Sales_Trader_ID', 'Algo_Order_Message',
            'Currency_1', 'Currency_2', 'Country', 'Product_Type',
            'Non_Deliverable_Fixing_Date', 'Trade_Type', 'Amount', 'Rate'
        ]
        return pd.DataFrame(columns=columns)
    
    def _create_sample_rules_structure(self):
        """Create sample rules structure when file is not available"""
        columns = ['Rule_ID', 'Rule_Name', 'Rule_Description', 'Field', 'Validation_Type']
        return pd.DataFrame(columns=columns)
    
    def validate_trader_id(self, trader_id):
        """Validate Trader ID format and completeness"""
        if pd.isna(trader_id) or str(trader_id).strip() == '':
            return False, "Trader ID is blank or missing"
        
        trader_id_str = str(trader_id).strip()
        
        # Check if it follows a standard format (alphanumeric, 3-10 characters)
        if not re.match(r'^[A-Za-z0-9]{3,10}$', trader_id_str):
            return False, "Trader ID format invalid (should be 3-10 alphanumeric characters)"
        
        return True, "Valid Trader ID"
    
    def validate_algo_order_message(self, message):
        """Validate Algo Order Message"""
        if pd.isna(message) or str(message).strip() == '':
            return False, "Algo Order Message is blank"
        
        message_str = str(message).strip()
        if len(message_str) < 5:
            return False, "Algo Order Message too short"
        
        return True, "Valid Algo Order Message"
    
    def validate_currency(self, currency, field_name):
        """Validate currency format (must be 3 letters)"""
        if pd.isna(currency) or str(currency).strip() == '':
            return False, f"{field_name} is blank"
        
        currency_str = str(currency).strip().upper()
        
        if not re.match(r'^[A-Z]{3}$', currency_str):
            return False, f"{field_name} must be exactly 3 letters"
        
        # Check against common currency codes
        valid_currencies = [
            'USD', 'EUR', 'GBP', 'JPY', 'CHF', 'CAD', 'AUD', 'NZD',
            'SEK', 'NOK', 'DKK', 'PLN', 'CZK', 'HUF', 'TRY', 'ZAR',
            'MXN', 'BRL', 'INR', 'CNY', 'HKD', 'SGD', 'KRW', 'TWD'
        ]
        
        if currency_str not in valid_currencies:
            return True, f"Warning: {field_name} '{currency_str}' is not a common currency code"
        
        return True, f"Valid {field_name}"
    
    def validate_country(self, country):
        """Validate country field (5-30 characters)"""
        if pd.isna(country) or str(country).strip() == '':
            return False, "Country is blank"
        
        country_str = str(country).strip()
        
        if len(country_str) < 5:
            return False, "Country name too short (minimum 5 characters)"
        
        if len(country_str) > 30:
            return False, "Country name too long (maximum 30 characters)"
        
        return True, "Valid Country"
    
    def validate_non_deliverable_fixing_date(self, fixing_date, product_type):
        """Validate Non-deliverable fixing date with FX Spot override logic"""
        product_type_str = str(product_type).strip().upper() if not pd.isna(product_type) else ''
        
        # If product type is FX Spot, fixing date is not applicable
        if product_type_str == 'FX SPOT':
            return True, "Product Type is FX Spot, Not applicable -> applicable only for FX NDF trades"
        
        # For other product types, fixing date must not be blank
        if pd.isna(fixing_date) or str(fixing_date).strip() == '':
            return False, "Non-deliverable fixing date must not be blank for non-FX Spot trades"
        
        return True, "Valid Non-deliverable fixing date"
    
    def validate_sales_trader_id_override(self, sales_trader_id, trade_type):
        """Override rule: if Sales Trader ID fails but Trade Type is blank → override to "Not Applicable" """
        trade_type_str = str(trade_type).strip() if not pd.isna(trade_type) else ''
        
        # Check if Sales Trader ID is invalid
        sales_trader_valid, _ = self.validate_trader_id(sales_trader_id)
        
        # If Sales Trader ID fails but Trade Type is blank, override
        if not sales_trader_valid and trade_type_str == '':
            return True, "Override: Trade type is not sales therefore not applicable"
        
        # Otherwise, apply normal validation
        return self.validate_trader_id(sales_trader_id)
    
    def validate_single_trade(self, trade_row):
        """Validate a single trade record"""
        validations = []
        
        # 1. Trader ID validation
        trader_valid, trader_msg = self.validate_trader_id(trade_row.get('Trader_ID'))
        validations.append({
            'field': 'Trader_ID',
            'valid': trader_valid,
            'message': trader_msg,
            'value': trade_row.get('Trader_ID')
        })
        
        # 2. Algo Order Message validation
        algo_valid, algo_msg = self.validate_algo_order_message(trade_row.get('Algo_Order_Message'))
        validations.append({
            'field': 'Algo_Order_Message',
            'valid': algo_valid,
            'message': algo_msg,
            'value': trade_row.get('Algo_Order_Message')
        })
        
        # 3. Currency 1 validation
        curr1_valid, curr1_msg = self.validate_currency(trade_row.get('Currency_1'), 'Currency_1')
        validations.append({
            'field': 'Currency_1',
            'valid': curr1_valid,
            'message': curr1_msg,
            'value': trade_row.get('Currency_1')
        })
        
        # 4. Currency 2 validation
        curr2_valid, curr2_msg = self.validate_currency(trade_row.get('Currency_2'), 'Currency_2')
        validations.append({
            'field': 'Currency_2',
            'valid': curr2_valid,
            'message': curr2_msg,
            'value': trade_row.get('Currency_2')
        })
        
        # 5. Country validation
        country_valid, country_msg = self.validate_country(trade_row.get('Country'))
        validations.append({
            'field': 'Country',
            'valid': country_valid,
            'message': country_msg,
            'value': trade_row.get('Country')
        })
        
        # 6. Non-deliverable fixing date validation
        fixing_valid, fixing_msg = self.validate_non_deliverable_fixing_date(
            trade_row.get('Non_Deliverable_Fixing_Date'),
            trade_row.get('Product_Type')
        )
        validations.append({
            'field': 'Non_Deliverable_Fixing_Date',
            'valid': fixing_valid,
            'message': fixing_msg,
            'value': trade_row.get('Non_Deliverable_Fixing_Date')
        })
        
        # 7. Sales Trader ID override validation
        sales_valid, sales_msg = self.validate_sales_trader_id_override(
            trade_row.get('Sales_Trader_ID'),
            trade_row.get('Trade_Type')
        )
        validations.append({
            'field': 'Sales_Trader_ID',
            'valid': sales_valid,
            'message': sales_msg,
            'value': trade_row.get('Sales_Trader_ID')
        })
        
        return validations
    
    def validate_all_trades(self):
        """Validate all trades in the dataset"""
        if self.trades_df is None or self.trades_df.empty:
            logging.warning("No trade data available for validation")
            self.validation_results = []
            return
        
        self.validation_results = []
        
        for index, trade in self.trades_df.iterrows():
            trade_validations = self.validate_single_trade(trade)
            
            trade_result = {
                'trade_id': trade.get('Trade_ID'),
                'row_index': index,
                'validations': trade_validations,
                'overall_valid': all(v['valid'] for v in trade_validations)
            }
            
            self.validation_results.append(trade_result)
        
        logging.info(f"Validated {len(self.validation_results)} trades")
    
    def search_trade(self, trade_id):
        """Search for a specific trade by ID"""
        if self.trades_df is None or self.trades_df.empty:
            return None
        
        # Convert trade_id to string for comparison
        trade_id_str = str(trade_id).strip()
        
        # Search in the trades dataframe
        matching_trades = self.trades_df[
            self.trades_df['Trade_ID'].astype(str).str.strip() == trade_id_str
        ]
        
        if not matching_trades.empty:
            trade_data = matching_trades.iloc[0].to_dict()
            
            # Find validation results for this trade
            validation_result = None
            for result in self.validation_results:
                if str(result['trade_id']).strip() == trade_id_str:
                    validation_result = result
                    break
            
            return {
                'trade_data': trade_data,
                'validation_result': validation_result
            }
        
        return None
    
    def generate_validation_report(self, requested_trade_ids=None):
        """Generate Enhanced Excel validation report with 5 tabs"""
        try:
            wb = Workbook()
            
            # Remove default sheet
            if wb.active:
                wb.remove(wb.active)
            
            # Create five worksheets
            ws_dashboard = wb.create_sheet("Dashboard")
            ws_trades_received = wb.create_sheet("Trades Received") 
            ws_validation = wb.create_sheet("Trade Validation")
            ws_cde_rules = wb.create_sheet("CDE Rules")
            ws_raw_data = wb.create_sheet("Raw Data")
            
            # Define professional colors
            red_fill = PatternFill(start_color="FF6B6B", end_color="FF6B6B", fill_type="solid")
            green_fill = PatternFill(start_color="51CF66", end_color="51CF66", fill_type="solid")
            blue_fill = PatternFill(start_color="4DABF7", end_color="4DABF7", fill_type="solid")
            header_fill = PatternFill(start_color="495057", end_color="495057", fill_type="solid")
            warning_fill = PatternFill(start_color="FFD43B", end_color="FFD43B", fill_type="solid")
            
            # Professional fonts
            header_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
            title_font = Font(name="Calibri", size=16, bold=True, color="495057")
            content_font = Font(name="Calibri", size=11)
            
            # Filter validation results for requested trades if provided
            filtered_results = self.validation_results
            if requested_trade_ids:
                trade_ids_list = [tid.strip() for tid in requested_trade_ids.replace(',', ' ').split()]
                filtered_results = [r for r in self.validation_results if str(r['trade_id']) in trade_ids_list]
            
            # 1. DASHBOARD TAB - Professional overview
            self._create_dashboard_tab(ws_dashboard, filtered_results, header_fill, header_font, title_font, content_font, green_fill, red_fill)
            
            # 2. TRADES RECEIVED TAB - Only requested trades with CDE Failed column
            self._create_trades_received_tab(ws_trades_received, filtered_results, header_fill, header_font, title_font, content_font, green_fill, red_fill)
            
            # 3. TRADE VALIDATION TAB - Merged rule columns
            self._create_trade_validation_tab(ws_validation, filtered_results, header_fill, header_font, title_font, content_font, green_fill, red_fill, warning_fill)
            
            # 4. CDE RULES TAB - All validation rules
            self._create_cde_rules_tab(ws_cde_rules, header_fill, header_font, title_font, content_font, blue_fill)
            
            # 5. RAW DATA TAB - Filtered raw trade data
            self._create_raw_data_tab(ws_raw_data, filtered_results, header_fill, header_font, content_font)
            
            # Auto-adjust column widths for all sheets
            for ws in [ws_dashboard, ws_trades_received, ws_validation, ws_cde_rules, ws_raw_data]:
                self._auto_adjust_columns(ws)
            
            # Save the report with absolute path
            report_filename = f"Trade_Validation_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            report_path = os.path.abspath(report_filename)
            wb.save(report_path)
            logging.info(f"Enhanced validation report generated: {report_path}")
            return report_path
            
        except Exception as e:
            logging.error(f"Error generating validation report: {str(e)}")
            import traceback
            logging.error(f"Traceback: {traceback.format_exc()}")
            return None
    
    def _create_dashboard_tab(self, ws, filtered_results, header_fill, header_font, title_font, content_font, green_fill, red_fill):
        """Create professional dashboard tab"""
        # Title
        ws.merge_cells('A1:D1')
        ws['A1'] = "📊 VALIDATION DASHBOARD"
        ws['A1'].font = Font(name="Calibri", size=18, bold=True, color="495057")
        ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
        
        # Subtitle
        ws.merge_cells('A2:D2')
        ws['A2'] = f"Generated on {datetime.now().strftime('%Y-%m-%d at %H:%M:%S')}"
        ws['A2'].font = Font(name="Calibri", size=11, italic=True, color="6C757D")
        ws['A2'].alignment = Alignment(horizontal="center")
        
        # Headers
        headers = ["Trade ID", "Rule Checked", "Result", "Comments"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=4, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Data rows
        row = 5
        for result in filtered_results:
            trade_id = result['trade_id']
            for validation in result['validations']:
                rule_name = validation['field'].replace('_', ' ').title()
                status = "✅ PASS" if validation['valid'] else "❌ FAIL"
                comments = "✅ No Issue Observed" if validation['valid'] else "⚠️ Issue observed, please refer Trade Validation sheet for more reference"
                
                ws.cell(row=row, column=1, value=trade_id).font = content_font
                ws.cell(row=row, column=2, value=rule_name).font = content_font
                
                status_cell = ws.cell(row=row, column=3, value=status)
                status_cell.font = Font(name="Calibri", size=11, bold=True)
                status_cell.fill = green_fill if validation['valid'] else red_fill
                status_cell.alignment = Alignment(horizontal="center")
                
                comment_cell = ws.cell(row=row, column=4, value=comments)
                comment_cell.font = content_font
                comment_cell.alignment = Alignment(wrap_text=True)
                
                row += 1
    
    def _create_trades_received_tab(self, ws, filtered_results, header_fill, header_font, title_font, content_font, green_fill, red_fill):
        """Create trades received tab with CDE Failed column"""
        # Title
        ws.merge_cells('A1:E1')
        ws['A1'] = "📋 TRADES RECEIVED FOR VALIDATION"
        ws['A1'].font = title_font
        ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
        
        # Summary stats
        total_trades = len(filtered_results)
        passed_trades = sum(1 for r in filtered_results if r['overall_valid'])
        failed_trades = total_trades - passed_trades
        
        ws.merge_cells('A3:B3')
        ws['A3'] = f"📊 Summary: {total_trades} trades | ✅ {passed_trades} passed | ❌ {failed_trades} failed"
        ws['A3'].font = Font(name="Calibri", size=12, bold=True, color="495057")
        
        # Headers
        headers = ["Trade ID", "Overall Status", "Issues Count", "CDE Failed", "Success Rate"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=5, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Data rows
        for row_idx, result in enumerate(filtered_results, start=6):
            trade_id = result['trade_id']
            status = "✅ PASSED" if result['overall_valid'] else "❌ FAILED"
            issues_count = sum(1 for v in result['validations'] if not v['valid'])
            
            # CDE Failed column logic
            if result['overall_valid']:
                cde_failed = "🎉 Congrats, All CDE Passed, No issue Observed"
                cde_cell_fill = green_fill
            else:
                failed_rules = [v['field'].replace('_', ' ').title() for v in result['validations'] if not v['valid']]
                cde_failed = f"⚠️ Failed Rules: {', '.join(failed_rules)}"
                cde_cell_fill = red_fill
            
            success_rate = f"{((len(result['validations']) - issues_count) / len(result['validations']) * 100):.0f}%"
            
            ws.cell(row=row_idx, column=1, value=trade_id).font = content_font
            
            status_cell = ws.cell(row=row_idx, column=2, value=status)
            status_cell.font = Font(name="Calibri", size=11, bold=True)
            status_cell.fill = green_fill if result['overall_valid'] else red_fill
            status_cell.alignment = Alignment(horizontal="center")
            
            ws.cell(row=row_idx, column=3, value=issues_count).font = content_font
            
            cde_cell = ws.cell(row=row_idx, column=4, value=cde_failed)
            cde_cell.font = content_font
            cde_cell.fill = cde_cell_fill
            cde_cell.alignment = Alignment(wrap_text=True)
            
            ws.cell(row=row_idx, column=5, value=success_rate).font = content_font
    
    def _create_trade_validation_tab(self, ws, filtered_results, header_fill, header_font, title_font, content_font, green_fill, red_fill, warning_fill):
        """Create trade validation tab with merged rule columns"""
        # Title
        ws.merge_cells('A1:H1')
        ws['A1'] = "🔍 DETAILED TRADE VALIDATION RESULTS"
        ws['A1'].font = title_font
        ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
        
        # Headers - merged columns for each rule
        headers = ['Trade ID', 'Overall Status', 'Trader ID', 'Algo Order Message', 'Currency 1', 'Currency 2', 'Country', 'Non Deliverable Fixing Date', 'Sales Trader ID']
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        
        # Data rows with merged information
        for row_idx, result in enumerate(filtered_results, start=4):
            ws.cell(row=row_idx, column=1, value=result['trade_id']).font = content_font
            
            # Overall status
            overall_status = "✅ PASSED" if result['overall_valid'] else "❌ FAILED"
            status_cell = ws.cell(row=row_idx, column=2, value=overall_status)
            status_cell.font = Font(name="Calibri", size=11, bold=True)
            status_cell.fill = green_fill if result['overall_valid'] else red_fill
            status_cell.alignment = Alignment(horizontal="center")
            
            # Individual rule results (merged status + message)
            validation_dict = {v['field']: v for v in result['validations']}
            rule_fields = ['Trader_ID', 'Algo_Order_Message', 'Currency_1', 'Currency_2', 'Country', 'Non_Deliverable_Fixing_Date', 'Sales_Trader_ID']
            
            for col_idx, field in enumerate(rule_fields, start=3):
                if field in validation_dict:
                    v = validation_dict[field]
                    status_icon = "✅" if v['valid'] else "❌"
                    merged_text = f"{status_icon} {v['message']}"
                    cell = ws.cell(row=row_idx, column=col_idx, value=merged_text)
                    cell.font = content_font
                    cell.fill = green_fill if v['valid'] else red_fill
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
                else:
                    ws.cell(row=row_idx, column=col_idx, value="ℹ️ Not validated").font = content_font
    
    def _create_cde_rules_tab(self, ws, header_fill, header_font, title_font, content_font, blue_fill):
        """Create CDE rules reference tab"""
        # Title
        ws.merge_cells('A1:E1')
        ws['A1'] = "📋 CDE VALIDATION RULES REFERENCE"
        ws['A1'].font = title_font
        ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
        
        # Headers
        headers = ["Rule ID", "Rule Name", "Field", "Description", "Validation Type"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=3, column=col, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # Rule data
        rules_data = [
            ("CDE-001", "Trader ID Validation", "Trader_ID", "Trader ID must be 3-10 alphanumeric characters and not blank", "Format & Completeness"),
            ("CDE-002", "Algo Order Message Validation", "Algo_Order_Message", "Algo Order Message must not be blank and minimum 5 characters", "Completeness & Length"),
            ("CDE-003", "Currency 1 Validation", "Currency_1", "Currency 1 must be exactly 3 letters (ISO currency code)", "Format"),
            ("CDE-004", "Currency 2 Validation", "Currency_2", "Currency 2 must be exactly 3 letters (ISO currency code)", "Format"),
            ("CDE-005", "Country Validation", "Country", "Country name must be between 5-30 characters", "Length"),
            ("CDE-006", "Non-deliverable Fixing Date", "Non_Deliverable_Fixing_Date", "Must not be blank except for FX Spot products (conditional logic)", "Conditional"),
            ("CDE-007", "Sales Trader ID Override", "Sales_Trader_ID", "Override rule: Not applicable if Trade Type is blank", "Override Logic")
        ]
        
        for row_idx, rule in enumerate(rules_data, start=4):
            for col_idx, value in enumerate(rule, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
                cell.font = content_font
                if col_idx == 1:  # Rule ID column
                    cell.fill = blue_fill
                    cell.font = Font(name="Calibri", size=11, bold=True)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    
    def _create_raw_data_tab(self, ws, filtered_results, header_fill, header_font, content_font):
        """Create raw data tab with filtered trade data"""
        if not filtered_results or self.trades_df is None or self.trades_df.empty:
            # Create empty message
            ws['A1'] = "📄 RAW TRADE DATA (FILTERED)"
            ws['A1'].font = Font(name="Calibri", size=16, bold=True, color="495057")
            ws['A3'] = "No trade data available"
            ws['A3'].font = content_font
            return
        
        # Get trade IDs from filtered results
        filtered_trade_ids = [str(r['trade_id']) for r in filtered_results]
        
        # Filter trades dataframe
        filtered_trades_df = self.trades_df[self.trades_df['Trade_ID'].astype(str).isin(filtered_trade_ids)]
        
        # Title
        max_cols = max(len(filtered_trades_df.columns), 5) if not filtered_trades_df.empty else 5
        ws.merge_cells(f'A1:{chr(64 + max_cols)}1')
        ws['A1'] = "📄 RAW TRADE DATA (FILTERED)"
        ws['A1'].font = Font(name="Calibri", size=16, bold=True, color="495057")
        ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
        
        # Add filtered dataframe to sheet
        if not filtered_trades_df.empty:
            # Add headers
            for c_idx, col_name in enumerate(filtered_trades_df.columns, start=1):
                cell = ws.cell(row=3, column=c_idx, value=col_name)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            
            # Add data rows
            for r_idx, row in enumerate(filtered_trades_df.itertuples(index=False), start=4):
                for c_idx, value in enumerate(row, start=1):
                    ws.cell(row=r_idx, column=c_idx, value=value).font = content_font
        else:
            ws['A3'] = "No matching trade data found"
            ws['A3'].font = content_font
    
    def _auto_adjust_columns(self, ws):
        """Auto-adjust column widths"""
        from openpyxl.utils import get_column_letter
        
        for col_num in range(1, ws.max_column + 1):
            max_length = 0
            column_letter = get_column_letter(col_num)
            
            for row_num in range(1, ws.max_row + 1):
                try:
                    cell = ws.cell(row=row_num, column=col_num)
                    # Skip merged cells
                    if hasattr(cell, '__class__') and 'MergedCell' in str(cell.__class__):
                        continue
                    
                    if hasattr(cell, 'value') and cell.value:
                        cell_length = len(str(cell.value))
                        if cell_length > max_length:
                            max_length = cell_length
                except:
                    pass
            
            adjusted_width = min(max(max_length + 2, 12), 60)  # Min width 12, Max width 60
            ws.column_dimensions[column_letter].width = adjusted_width
