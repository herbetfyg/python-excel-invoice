import pandas as pd
import random
import os
from datetime import datetime, timedelta

# --- CONFIGURATION ---
FOLDER_NAME = 'data_franchise'
os.makedirs(FOLDER_NAME, exist_ok=True)

# Reference Data
franchisees = [
    {'id': 'FR-001', 'name': 'Burger King Jakarta'},
    {'id': 'FR-002', 'name': 'Burger King Bandung'},
    {'id': 'FR-003', 'name': 'Burger King Surabaya'}
]

items = [
    {'desc': 'Beef Patty Box (50 pcs)', 'price': 500000},
    {'desc': 'Burger Bun Pack (100 pcs)', 'price': 200000},
    {'desc': 'Cheese Slice Pack', 'price': 150000},
    {'desc': 'Secret Sauce 5L', 'price': 300000},
    {'desc': 'Packaging Wrapper', 'price': 50000}
]

def generate_random_data(num_rows, month_offset=0):
    """
    Generates a DataFrame with random transaction data.
    """
    data = []
    base_date = datetime.now() - timedelta(days=30 * month_offset)
    
    for i in range(num_rows):
        # Randomly select Franchise & Item
        fran = random.choice(franchisees)
        item = random.choice(items)
        qty = random.randint(1, 20)
        
        row = {
            'Date': base_date.replace(day=random.randint(1, 28)).strftime('%Y-%m-%d'),
            'Transaction ID': f"TX-{random.randint(1000, 9999)}",
            'Franchisee Name': fran['name'],
            'Franchisee ID': fran['id'],
            'Item Description': item['desc'],
            'Qty': qty,
            'Unit Price': item['price'],
            'Total Amount': qty * item['price']
        }
        data.append(row)
    return pd.DataFrame(data)

# --- FILE GENERATION EXECUTION ---
print("Generating dummy Excel files...")

# File 1: January Data (Simulating multi-tab/sheet file)
df_jan_part1 = generate_random_data(10, month_offset=1) # 10 Transactions
df_jan_part2 = generate_random_data(5, month_offset=1)  # 5 Transactions

with pd.ExcelWriter(f'{FOLDER_NAME}/Data_January.xlsx') as writer:
    df_jan_part1.to_excel(writer, sheet_name='Week_1_2', index=False)
    df_jan_part2.to_excel(writer, sheet_name='Week_3_4', index=False)
print(f"File '{FOLDER_NAME}/Data_January.xlsx' successfully created (2 Tabs).")

# File 2: February Data (Single Tab)
df_feb = generate_random_data(15, month_offset=0)
df_feb.to_excel(f'{FOLDER_NAME}/Data_February.xlsx', sheet_name='Full_Month', index=False)
print(f"File '{FOLDER_NAME}/Data_February.xlsx' successfully created.")

print(f"\nREADY! The folder '{FOLDER_NAME}' now contains files for testing.")