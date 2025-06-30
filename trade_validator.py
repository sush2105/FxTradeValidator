import pandas as pd
import numpy as np
import os
import logging
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils.dataframe import dataframe_to_rows
import re
from datetime import datetime

class TradeValidator:
    def __init__(self):
        self.trades_df = None
        self.rules_df = None
        self.validation_results = []
        self.trade_data_path = '/mnt/data/FX_Trade_Data.xlsx'
        self.rules_data_path = '/mnt/data/DQ_Rules_Extended.xlsx'
        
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
    
    def generate_validation_report(self):
        """Generate Excel validation report with 3 tabs"""
        try:
            wb = Workbook()
            
            # Remove default sheet
            wb.remove(wb.active)
            
            # Create three worksheets
            ws_trades_received = wb.create_sheet("Trades Received")
            ws_raw_data = wb.create_sheet("Raw Data")
            ws_validation = wb.create_sheet("Trade Validation")
            
            # Define colors
            red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
            green_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
            header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
            
            # 1. Trades Received Tab
            if self.trades_df is not None and not self.trades_df.empty:
                # Add summary information
                ws_trades_received.append(["FX Spot Trade Data Validation Report"])
                ws_trades_received.append(["Generated on:", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
                ws_trades_received.append([])
                ws_trades_received.append(["Total Trades Received:", len(self.trades_df)])
                
                valid_trades = sum(1 for result in self.validation_results if result['overall_valid'])
                ws_trades_received.append(["Valid Trades:", valid_trades])
                ws_trades_received.append(["Invalid Trades:", len(self.validation_results) - valid_trades])
                ws_trades_received.append([])
                
                # Add trade summary table
                ws_trades_received.append(["Trade ID", "Status", "Issues Count"])
                
                for i, result in enumerate(self.validation_results, start=9):
                    trade_id = result['trade_id']
                    status = "PASSED" if result['overall_valid'] else "FAILED"
                    issues_count = sum(1 for v in result['validations'] if not v['valid'])
                    
                    ws_trades_received.append([trade_id, status, issues_count])
                    
                    # Color code the row
                    row_num = i
                    if result['overall_valid']:
                        for col in range(1, 4):
                            ws_trades_received.cell(row=row_num, column=col).fill = green_fill
                    else:
                        for col in range(1, 4):
                            ws_trades_received.cell(row=row_num, column=col).fill = red_fill
            
            # 2. Raw Data Tab
            if self.trades_df is not None and not self.trades_df.empty:
                for r in dataframe_to_rows(self.trades_df, index=False, header=True):
                    ws_raw_data.append(r)
                
                # Format header row
                for col in range(1, len(self.trades_df.columns) + 1):
                    ws_raw_data.cell(row=1, column=col).fill = header_fill
                    ws_raw_data.cell(row=1, column=col).font = Font(bold=True)
            
            # 3. Trade Validation Tab
            if self.validation_results:
                # Create headers
                headers = ['Trade_ID', 'Overall_Status']
                validation_fields = ['Trader_ID', 'Algo_Order_Message', 'Currency_1', 'Currency_2', 
                                   'Country', 'Non_Deliverable_Fixing_Date', 'Sales_Trader_ID']
                
                for field in validation_fields:
                    headers.extend([f"{field}_Status", f"{field}_Message"])
                
                ws_validation.append(headers)
                
                # Format header row
                for col in range(1, len(headers) + 1):
                    ws_validation.cell(row=1, column=col).fill = header_fill
                    ws_validation.cell(row=1, column=col).font = Font(bold=True)
                
                # Add validation data
                for row_idx, result in enumerate(self.validation_results, start=2):
                    row_data = [result['trade_id'], "PASSED" if result['overall_valid'] else "FAILED"]
                    
                    # Add validation details for each field
                    validation_dict = {v['field']: v for v in result['validations']}
                    
                    for field in validation_fields:
                        if field in validation_dict:
                            v = validation_dict[field]
                            status = "PASSED" if v['valid'] else "FAILED"
                            message = v['message']
                        else:
                            status = "N/A"
                            message = "Not validated"
                        
                        row_data.extend([status, message])
                    
                    ws_validation.append(row_data)
                    
                    # Color code the overall status
                    if result['overall_valid']:
                        ws_validation.cell(row=row_idx, column=2).fill = green_fill
                    else:
                        ws_validation.cell(row=row_idx, column=2).fill = red_fill
                    
                    # Color code individual field statuses
                    col_idx = 3
                    for field in validation_fields:
                        if field in validation_dict:
                            if validation_dict[field]['valid']:
                                ws_validation.cell(row=row_idx, column=col_idx).fill = green_fill
                            else:
                                ws_validation.cell(row=row_idx, column=col_idx).fill = red_fill
                        col_idx += 2
            
            # Auto-adjust column widths
            for ws in [ws_trades_received, ws_raw_data, ws_validation]:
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
            
            # Save the workbook
            report_path = "Trade_Validation_Report.xlsx"
            wb.save(report_path)
            
            logging.info(f"Validation report generated: {report_path}")
            return report_path
            
        except Exception as e:
            logging.error(f"Error generating validation report: {str(e)}")
            raise
