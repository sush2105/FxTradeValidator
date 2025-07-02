import pandas as pd
import numpy as np
from datetime import datetime, timedelta
import random

# Create sample FX trade data
def create_sample_trade_data():
    trade_data = []
    
    # Sample currencies
    currencies = ['USD', 'EUR', 'GBP', 'JPY', 'CHF', 'CAD', 'AUD', 'NZD']
    countries = ['United States', 'United Kingdom', 'Germany', 'France', 'Japan', 'Switzerland', 'Canada', 'Australia']
    product_types = ['FX Spot', 'FX NDF', 'FX Forward']
    
    # Create 100 sample trades
    for i in range(1, 101):
        trade_id = f"TRD{i:03d}"
        
        # Mix of valid and invalid data for testing
        if i <= 80:  # 80% valid trades
            trader_id = f"TDR{random.randint(100, 999)}"
            sales_trader_id = f"STD{random.randint(100, 999)}" if random.random() > 0.2 else ""
            algo_message = f"AUTO_ORDER_{random.randint(1000, 9999)}_EXECUTED"
            currency_1 = random.choice(currencies)
            currency_2 = random.choice([c for c in currencies if c != currency_1])
            country = random.choice(countries)
            product_type = random.choice(product_types)
            trade_type = random.choice(['', 'SALES', 'PROP']) if random.random() > 0.3 else ''
            
            # Non-deliverable fixing date logic
            if product_type == 'FX Spot':
                fixing_date = ""  # Should be blank for FX Spot
            else:
                fixing_date = (datetime.now() + timedelta(days=random.randint(1, 30))).strftime('%Y-%m-%d')
            
            amount = round(random.uniform(10000, 1000000), 2)
            rate = round(random.uniform(0.5, 2.0), 6)
            
        else:  # 20% invalid trades for testing validation
            trader_id = "" if random.random() > 0.5 else "INV"  # Invalid trader ID
            sales_trader_id = "INVALID" if random.random() > 0.5 else ""
            algo_message = "" if random.random() > 0.5 else "SHORT"  # Too short or blank
            currency_1 = "US" if random.random() > 0.5 else random.choice(currencies)  # Invalid currency
            currency_2 = "EURO" if random.random() > 0.5 else random.choice(currencies)  # Invalid currency
            country = "USA" if random.random() > 0.5 else random.choice(countries)  # Too short
            product_type = random.choice(product_types)
            trade_type = ""
            
            # Intentionally wrong fixing date logic for testing
            if product_type == 'FX NDF':
                fixing_date = ""  # Should NOT be blank for FX NDF
            else:
                fixing_date = (datetime.now() + timedelta(days=random.randint(1, 30))).strftime('%Y-%m-%d')
            
            amount = round(random.uniform(1000, 100000), 2)
            rate = round(random.uniform(0.1, 3.0), 6)
        
        trade_data.append({
            'Trade_ID': trade_id,
            'Trader_ID': trader_id,
            'Sales_Trader_ID': sales_trader_id,
            'Algo_Order_Message': algo_message,
            'Currency_1': currency_1,
            'Currency_2': currency_2,
            'Country': country,
            'Product_Type': product_type,
            'Non_Deliverable_Fixing_Date': fixing_date,
            'Trade_Type': trade_type,
            'Amount': amount,
            'Rate': rate
        })
    
    return pd.DataFrame(trade_data)

# Create sample rules data
def create_sample_rules_data():
    rules_data = [
        {
            'Rule_ID': 'R001',
            'Rule_Name': 'Trader ID Validation',
            'Rule_Description': 'Trader ID must be 3-10 alphanumeric characters',
            'Field': 'Trader_ID',
            'Validation_Type': 'Format'
        },
        {
            'Rule_ID': 'R002',
            'Rule_Name': 'Algo Order Message Validation',
            'Rule_Description': 'Algo Order Message must not be blank and minimum 5 characters',
            'Field': 'Algo_Order_Message',
            'Validation_Type': 'Completeness'
        },
        {
            'Rule_ID': 'R003',
            'Rule_Name': 'Currency 1 Validation',
            'Rule_Description': 'Currency 1 must be exactly 3 letters',
            'Field': 'Currency_1',
            'Validation_Type': 'Format'
        },
        {
            'Rule_ID': 'R004',
            'Rule_Name': 'Currency 2 Validation',
            'Rule_Description': 'Currency 2 must be exactly 3 letters',
            'Field': 'Currency_2',
            'Validation_Type': 'Format'
        },
        {
            'Rule_ID': 'R005',
            'Rule_Name': 'Country Validation',
            'Rule_Description': 'Country must be 5-30 characters',
            'Field': 'Country',
            'Validation_Type': 'Length'
        },
        {
            'Rule_ID': 'R006',
            'Rule_Name': 'Non-deliverable Fixing Date',
            'Rule_Description': 'Must not be blank except for FX Spot products',
            'Field': 'Non_Deliverable_Fixing_Date',
            'Validation_Type': 'Conditional'
        },
        {
            'Rule_ID': 'R007',
            'Rule_Name': 'Sales Trader ID Override',
            'Rule_Description': 'Override if Trade Type is blank',
            'Field': 'Sales_Trader_ID',
            'Validation_Type': 'Override'
        }
    ]
    
    return pd.DataFrame(rules_data)

def create_daily_trades():
    """Create daily trades (15 trades with 1-2 discrepancies)"""
    # Load existing data
    try:
        existing_df = pd.read_excel('./data/FX_Trade_Data.xlsx')
        last_trade_id = existing_df['Trade_ID'].str.extract(r'TRD(\d+)').astype(int).max().iloc[0]
    except:
        last_trade_id = 0
    
    # Create 15 new daily trades
    daily_trades = []
    currencies = ['USD', 'EUR', 'GBP', 'JPY', 'CHF', 'CAD', 'AUD', 'NZD']
    countries = ['United States', 'United Kingdom', 'Germany', 'France', 'Japan', 'Switzerland', 'Canada', 'Australia']
    product_types = ['FX Spot', 'FX NDF', 'FX Forward']
    
    for i in range(1, 16):  # 15 trades
        trade_id = f"TRD{last_trade_id + i:03d}"
        
        # 1-2 trades with discrepancies (trades 14-15)
        if i >= 14:
            # Create discrepancy trades
            trader_id = "" if i == 14 else "INV"  # Invalid trader ID
            sales_trader_id = "BADID" if i == 15 else ""
            algo_message = "SHORT" if i == 14 else ""  # Too short or blank
            currency_1 = "US" if i == 15 else random.choice(currencies)  # Invalid currency
            currency_2 = random.choice(currencies)
            country = "USA" if i == 14 else random.choice(countries)  # Too short
            product_type = random.choice(product_types)
            trade_type = ""
            
            # Wrong fixing date logic for testing
            if product_type == 'FX NDF':
                fixing_date = ""  # Should NOT be blank for FX NDF
            else:
                fixing_date = (datetime.now() + timedelta(days=random.randint(1, 30))).strftime('%Y-%m-%d')
            
        else:
            # Valid trades
            trader_id = f"TDR{random.randint(100, 999)}"
            sales_trader_id = f"STD{random.randint(100, 999)}" if random.random() > 0.2 else ""
            algo_message = f"AUTO_ORDER_{random.randint(1000, 9999)}_EXECUTED"
            currency_1 = random.choice(currencies)
            currency_2 = random.choice([c for c in currencies if c != currency_1])
            country = random.choice(countries)
            product_type = random.choice(product_types)
            trade_type = random.choice(['', 'SALES', 'PROP']) if random.random() > 0.3 else ''
            
            # Proper fixing date logic
            if product_type == 'FX Spot':
                fixing_date = ""  # Should be blank for FX Spot
            else:
                fixing_date = (datetime.now() + timedelta(days=random.randint(1, 30))).strftime('%Y-%m-%d')
        
        amount = round(random.uniform(10000, 1000000), 2)
        rate = round(random.uniform(0.5, 2.0), 6)
        
        daily_trades.append({
            'Trade_ID': trade_id,
            'Trader_ID': trader_id,
            'Sales_Trader_ID': sales_trader_id,
            'Algo_Order_Message': algo_message,
            'Currency_1': currency_1,
            'Currency_2': currency_2,
            'Country': country,
            'Product_Type': product_type,
            'Non_Deliverable_Fixing_Date': fixing_date,
            'Trade_Type': trade_type,
            'Amount': amount,
            'Rate': rate
        })
    
    # Append to existing data
    try:
        existing_df = pd.read_excel('./data/FX_Trade_Data.xlsx')
        new_df = pd.DataFrame(daily_trades)
        combined_df = pd.concat([existing_df, new_df], ignore_index=True)
        combined_df.to_excel('./data/FX_Trade_Data.xlsx', index=False)
    except:
        # If no existing file, create new
        new_df = pd.DataFrame(daily_trades)
        new_df.to_excel('./data/FX_Trade_Data.xlsx', index=False)
    
    return len(daily_trades)

if __name__ == "__main__":
    # Create the data
    trades_df = create_sample_trade_data()
    rules_df = create_sample_rules_data()
    
    # Save to Excel files
    trades_df.to_excel('./data/FX_Trade_Data.xlsx', index=False)
    rules_df.to_excel('./data/DQ_Rules_Extended.xlsx', index=False)
    
    print("Sample data created successfully!")
    print(f"Created {len(trades_df)} trades")
    print(f"Created {len(rules_df)} validation rules")
    
    # Show some sample trade IDs
    print("\nSample Trade IDs to test:")
    sample_trades = trades_df['Trade_ID'].head(10).tolist()
    for trade_id in sample_trades:
        print(f"- {trade_id}")
    
    print("\nSome invalid trade IDs to test validation:")
    invalid_trades = trades_df['Trade_ID'].tail(10).tolist()
    for trade_id in invalid_trades:
        print(f"- {trade_id}")