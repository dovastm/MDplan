
import pandas as pd
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ==============================================================================
# 1. TIMELINE & GENERAL CONFIGURATION V1
# ==============================================================================
START_YEAR = 2026
YEARS = 20
CASH_MINIMUM = 50000.0

# --- ADVANCED RISK & MULTI-PHASE BEAR CONFIGURATION ---
BEAR_CASE = True                      # Set to True to active risk testing, False for normal run
BEAR_START_YEAR = 2029                # The calendar year the economic winter begins
CHOSEN_BEAR_SCENARIO = 'U_Shape_Grind'  # Pick from: 'V_Shape', 'U_Shape_Grind', 'Stagflation_Stall'

BEAR_SCENARIOS = {
    'V_Shape': [-0.25, 0.25],       # Quick shock and instant rebound
    'U_Shape_Grind': [-0.20, -0.15, -0.05, 0.00, 0.10, 0.20], # 4 years of decline/stagnation, 2 years recovery
    'Stagflation_Stall': [-0.10, -0.08, -0.02, 0.02, 0.03, 0.05] # Persistent single-digit erosion over 6 years
}

# --- DYNAMIC YIELD SHIELD & CASH RUNWAY RULES ---
ENABLE_CASH_BUFFER_SHIELD = True      # True: Protects equities. Drains cash to zero during bear markets.
                                      # False: Keeps original rule (drains cash only to CASH_MINIMUM).

# Custom liquidation orders based on the macro climate
NORMAL_LIQUIDATION_ORDER = ['Sweep_Account', 'Investments', 'ISA', 'Cash']
BEAR_LIQUIDATION_ORDER   = ['Cash', 'Sweep_Account', 'Investments', 'ISA']

# --- EXTERNAL PORTFOLIO INJECTION ---
ENABLE_EXTERNAL_INJECTION = True      # Set to True to model a large capital injection
INJECTION_AMOUNT = 500000.0           # Amount to inject (e.g., £500k)
INJECTION_YEAR = 2031                 # The calendar year the cash is injected into the portfolio
INJECTION_TARGET = 'Sweep_Account'    # Destination asset wrapper

# --- PERSONAL MULTI-ACCOUNT TAX RULES ---
ITALY_ACTIVE_TRADING_TAX_RATE = 0.43  # Italian tax bracket (43% Irpef) on active day trading

# --- RISK MANAGEMENT & FLEXIBLE EXPENSE CONTROLS ---
ENABLE_FLEX_EXPENSES = True         # Set to True to trim spending during bear market years
FLEX_TARGET_REDUCTION = 0.15        # Target percentage to cut from lifestyle spending (e.g., 15%)
FLEX_EXPENSE_FLOOR = 60000.0        # Absolute essential floor. Spending cannot drop below this value

# --- EXCEL ALERT ENGINE FLAGS ---
ENABLE_DEFICIT_ALERTS = True        # Set to True to color-code cashflow deficit years in bright orange/red

# Base asset values today (used as the base cost for CGT calculations)
INITIAL_VALUES = {
    'Rental_House_1': 225000.0,
    'Rental_House_2': 250000.0,
    'Rental_House_3': 365000.0
}

# Initial Asset Setup
assets = {
    'Cash': 50000.0,
    'Investments': 750000.0,
    'Manor_House': 2000000.0,
    'Rental_House_1': INITIAL_VALUES['Rental_House_1'],
    'Rental_House_2': INITIAL_VALUES['Rental_House_2'],
    'Rental_House_3': INITIAL_VALUES['Rental_House_3'],
    'UK_Pensions': 443000.0,
    'Gibraltar_ROPS': 1370000.0,
    'AD_Pension': 100000.0,
    'ISA': 280000.0
}

# Initial Mortgages
mortgages = {
    'Manor_House': 550000.0,
    'Rental_House_1': 150000.0,
    'Rental_House_2': 178000.0,
    'Rental_House_3': 200000.0
}

# Specific property divestment timeline
SALE_YEARS = {
    'Rental_House_1': 2050,  
    'Rental_House_2': 2050,
    'Rental_House_3': 2050
}

# Property debt refixing milestones
REFIX_YEARS = {
    'Rental_House_1': 2032,
    'Rental_House_2': 2032,
    'Rental_House_3': 2028,
    'Manor_House': 2028
}

growth_rates = {
    'Cash': 0.03, 'Investments': 0.05, 'Manor_House': 0.03, 
    'Rental_House_1': 0.03, 'Rental_House_2': 0.03, 'Rental_House_3': 0.03,
    'UK_Pensions': 0.05, 'Gibraltar_ROPS': 0.05, 'AD_Pension': 0.05, 'ISA': 0.05,
    'Sweep_Account': 0.05   
}

# Asset inflation rates
inflation_rates = {
    'Cash': 0.00, 'Investments': 0.00, 'Manor_House': 0.00, 
    'Rental_House_1': 0.00, 'Rental_House_2': 0.00, 'Rental_House_3': 0.00,
    'UK_Pensions': 0.00, 'Gibraltar_ROPS': 0.00, 'AD_Pension': 0.00, 'ISA': 0.00,
    'Expenses': 0.03, 'Sweep_Account': 0.0, 'Rental_Income': 0.03
}

# Operational Cashflows (Base values)
GROSS_SALARY_BASE = 15000 
UK_RENTAL_BASE = 45000
IBKR_TRADING_BASE = 10000

expense_tiers = {'Low': 90000, 'Medium': 108000, 'High': 126000}
CHOSEN_TIER = 'Low'

# Tax Jurisdiction Windows
ENABLE_ITALY = True               # True to activate Italy move, False to remain in UK
ITALY_START_YEAR = 2028
ITALY_END_YEAR = 2037
IVAFE_RATE = 0.0020                # 0.2% wealth tax on foreign financial assets
IVIE_RATE = 0.0040                 # 0.4% wealth tax on foreign real estate
ITALY_PROP_CGT_RATE = 0.26         # 26% Italian flat-tax rate on property capital gains

# Manor House Mortgage Settings
MANOR_REPAYMENT_YEAR = 2050
SELL_MANOR_HOUSE = True           
SELL_MANOR_YEAR = 2050           
MANOR_HOUSE_BASE_COST = 1200000.0

# ==============================================================================
# 2. STANDALONE UK HMRC TAX CALCULATOR
# ==============================================================================
def calculate_uk_tax(taxable_uk_income):
    personal_allowance = 12570
    higher_rate_threshold = 50270
    additional_rate_threshold = 125140
    
    # Handle the personal allowance taper
    if taxable_uk_income > 100000:
        reduction = (taxable_uk_income - 100000) / 2
        personal_allowance = max(0, personal_allowance - reduction)
        
    taxable = max(0, taxable_uk_income - personal_allowance)
    tax = 0
    basic_rate_limit = higher_rate_threshold - 12570
    
    if taxable > 0:
        basic_taxable = min(taxable, basic_rate_limit)
        tax += basic_taxable * 0.20
        taxable -= basic_taxable
    if taxable > 0:
        higher_rate_limit = additional_rate_threshold - higher_rate_threshold
        higher_taxable = min(taxable, higher_rate_limit)
        tax += higher_taxable * 0.40
        taxable -= higher_taxable
    if taxable > 0:
        tax += taxable * 0.45
        
    return tax

# ==============================================================================
# 3A. CORE ENGINE LOOP: INCOME, REAL ESTATE, & TAX CALCULATIONS
# ==============================================================================
data_rows = []
current_assets = assets.copy()
current_debts = mortgages.copy()
sold_flags = {'Rental_House_1': False, 'Rental_House_2': False, 'Rental_House_3': False}
manor_house_sold = False

if 'Sweep_Account' not in current_assets:
    current_assets['Sweep_Account'] = 0.0

for i in range(YEARS):
    current_year = START_YEAR + i
    row_data = {'Year': current_year}
    
    is_year_before_italy = (current_year == ITALY_START_YEAR - 1) if ENABLE_ITALY else False
    is_in_italy = (ITALY_START_YEAR <= current_year <= ITALY_END_YEAR) if ENABLE_ITALY else False
    italy_year_index = (current_year - ITALY_START_YEAR + 1) if is_in_italy else 0
    
    # Dynamic Bear Market Scenarios Lookup
    is_bear_year = False
    bear_index = -1
    active_bear_returns = BEAR_SCENARIOS.get(CHOSEN_BEAR_SCENARIO, [0.0])
    
    if BEAR_CASE:
        bear_end_year = BEAR_START_YEAR + len(active_bear_returns) - 1
        if BEAR_START_YEAR <= current_year <= bear_end_year:
            is_bear_year = True
            bear_index = current_year - BEAR_START_YEAR
            
    # Process mid-timeline external capital injections
    if ENABLE_EXTERNAL_INJECTION and current_year == INJECTION_YEAR:
        current_assets[INJECTION_TARGET] += INJECTION_AMOUNT
            
    inf_factor = (1 + inflation_rates['Expenses']) ** i
    salary = GROSS_SALARY_BASE * inf_factor
    trading = IBKR_TRADING_BASE * inf_factor
    
    active_rentals = sum([1 for prop, sold in sold_flags.items() if not sold])
    rental_income = (UK_RENTAL_BASE / 3.0) * active_rentals * inf_factor
    
    total_mortgage_interest = 0.0
    manor_principal_payoff = 0.0
    property_sale_windfall = 0.0
    cgt_paid = 0.0
    
    # Manor House Liquidation Logic
    manor_current_val = current_assets.get('Manor_House', 0.0)
    if SELL_MANOR_HOUSE and current_year == SELL_MANOR_YEAR and not manor_house_sold:
        manor_debt = current_debts.get('Manor_House', 0.0)
        net_manor_cash = manor_current_val - manor_debt
        current_assets['Sweep_Account'] += net_manor_cash
        current_assets['Manor_House'] = 0.0
        current_debts['Manor_House'] = 0.0
        manor_house_sold = True
        
    manor_current_val = current_assets.get('Manor_House', 0.0)
    if is_in_italy and manor_current_val > 0:
        manor_growth_gain = max(0.0, manor_current_val - MANOR_HOUSE_BASE_COST)
        estimated_italy_ppr_cgt = manor_growth_gain * ITALY_PROP_CGT_RATE
        italy_wealth_tax_exposure = (manor_current_val * IVIE_RATE) + ((current_assets['Investments'] + current_assets['Sweep_Account']) * IVAFE_RATE)
    else:
        estimated_italy_ppr_cgt = 0.0
        italy_wealth_tax_exposure = 0.0
        
    row_data['Italy Manor PPR CGT Exposure'] = round(estimated_italy_ppr_cgt, 2)
    row_data['Italy Asset Wealth Tax Exposure'] = round(italy_wealth_tax_exposure, 2)
    
    if current_debts.get('Manor_House', 0) > 0:
        manor_rate = 0.0200 if current_year < REFIX_YEARS['Manor_House'] else 0.045
        total_mortgage_interest += current_debts['Manor_House'] * manor_rate
        if current_year == MANOR_REPAYMENT_YEAR:
            manor_principal_payoff = current_debts['Manor_House']
            current_debts['Manor_House'] = 0.0
            
    # Rental Properties Loop
    for prop in ['Rental_House_1', 'Rental_House_2', 'Rental_House_3']:
        if not sold_flags[prop]:
            if current_year == SALE_YEARS[prop]:
                total_gain = max(0.0, current_assets[prop] - INITIAL_VALUES[prop])
                taxable_gain = max(0.0, total_gain - 3000.0)
                cgt_paid = taxable_gain * 0.24
                net_sale_cash = current_assets[prop] - current_debts[prop] - cgt_paid
                property_sale_windfall += net_sale_cash
                current_assets[prop] = 0.0
                current_debts[prop] = 0.0
                sold_flags[prop] = True
            else:
                if prop in ['Rental_House_1', 'Rental_House_2']:
                    rate = 0.0229 if current_year < REFIX_YEARS[prop] else 0.040
                elif prop == 'Rental_House_3':
                    rate = 0.0387 if current_year < REFIX_YEARS[prop] else 0.040
                total_mortgage_interest += current_debts[prop] * rate
                
    row_data['Total Mortgage Debt'] = round(sum(current_debts.values()), 2)
    row_data['Total Interest Expensed'] = round(total_mortgage_interest, 2)
    row_data['Debt Principal Paydowns'] = round(manor_principal_payoff, 2)
    
    # Pension T-1 Extraction Logic
    pension_lump_sum_extracted = 0.0
    if is_year_before_italy:
        uk_p_tf = current_assets['UK_Pensions'] * 0.25
        rops_tf = current_assets['Gibraltar_ROPS'] * 0.25
        pension_lump_sum_extracted = uk_p_tf + rops_tf
        current_assets['UK_Pensions'] -= uk_p_tf
        current_assets['Gibraltar_ROPS'] -= rops_tf
        current_assets['Sweep_Account'] += pension_lump_sum_extracted
        
    # Italian Flat 7% ROPS Drawdown
    rops_drawdown_gross = 0.0
    if is_in_italy:
        if 1 <= italy_year_index <= 5:
            rops_drawdown_gross = current_assets['Gibraltar_ROPS'] * 0.10
        elif 6 <= italy_year_index <= 10:
            years_remaining = 11 - italy_year_index
            rops_drawdown_gross = current_assets['Gibraltar_ROPS'] / years_remaining
        current_assets['Gibraltar_ROPS'] -= rops_drawdown_gross
        
    total_gross_income = salary + rental_income + trading + rops_drawdown_gross
    row_data['Total Gross Income'] = round(total_gross_income, 2)
    
    # Multi-Bracket Tax Split
    if is_in_italy:
        uk_tax = calculate_uk_tax(rental_income)
        net_uk_rental = rental_income - uk_tax
        italy_trading_tax = trading * ITALY_ACTIVE_TRADING_TAX_RATE
        net_trading_income = trading - italy_trading_tax
        taxable_italy_flat_pool = salary + rops_drawdown_gross
        italy_flat_tax = taxable_italy_flat_pool * 0.07
        net_income = net_uk_rental + net_trading_income + (taxable_italy_flat_pool - italy_flat_tax)
    else:
        total_gross = salary + rental_income + trading
        uk_tax = calculate_uk_tax(total_gross)
        net_income = total_gross - uk_tax

  # ==============================================================================
    # 3B. CORE ENGINE LOOP: EXPENSES, WATERFALL SHIELD, & WEALTH LOGGING
    # ==============================================================================
    # Dynamic Lifestyle Expense Cuts
    base_expenses = expense_tiers[CHOSEN_TIER] * inf_factor
    if ENABLE_FLEX_EXPENSES and is_bear_year:
        trimmed_expenses = base_expenses * (1.0 - FLEX_TARGET_REDUCTION)
        adjusted_floor = FLEX_EXPENSE_FLOOR * inf_factor
        base_expenses = max(trimmed_expenses, adjusted_floor)
        
    row_data['Lifestyle Living Budget'] = round(base_expenses, 2)
    total_outflows = base_expenses + total_mortgage_interest + manor_principal_payoff
    row_data['Total Expenses'] = round(total_outflows, 2)
    
    net_cashflow = net_income - total_outflows
    initial_net_cashflow = net_cashflow 
    
    if property_sale_windfall > 0:
        current_assets['Sweep_Account'] += property_sale_windfall
        
    # --- DUAL-STATE CASH WATERFALL (THE YIELD SHIELD) ---
    emergency_liquidation_levy = 0.0
    capital_impairment_loss = 0.0
    
    if is_bear_year and ENABLE_CASH_BUFFER_SHIELD:
        current_hierarchy = BEAR_LIQUIDATION_ORDER
    else:
        current_hierarchy = NORMAL_LIQUIDATION_ORDER

    if net_cashflow >= 0:
        if not (is_bear_year and ENABLE_CASH_BUFFER_SHIELD):
            if current_assets['Cash'] < CASH_MINIMUM:
                cash_needed = CASH_MINIMUM - current_assets['Cash']
                cash_allocation = min(net_cashflow, cash_needed)
                current_assets['Cash'] += cash_allocation
                net_cashflow -= cash_allocation
            
        if net_cashflow > 0:
            if not is_in_italy:
                isa_allocation = min(net_cashflow, 40000.0)
                current_assets['ISA'] += isa_allocation
                net_cashflow -= isa_allocation
            if net_cashflow > 0:
                current_assets['Sweep_Account'] += net_cashflow
    else:
        shortfall = abs(net_cashflow)
        emergency_liquidation_levy = shortfall 
        
        for asset_type in current_hierarchy:
            if shortfall <= 0:
                break
                
            if asset_type == 'Cash' and not (is_bear_year and ENABLE_CASH_BUFFER_SHIELD):
                available_liquidity = max(0.0, current_assets['Cash'] - CASH_MINIMUM)
            else:
                available_liquidity = current_assets.get(asset_type, 0.0)
                
            if available_liquidity > 0:
                if is_bear_year and asset_type in ['Sweep_Account', 'Investments', 'ISA']:
                    capital_impairment_loss += min(shortfall, available_liquidity)
                    
                if available_liquidity >= shortfall:
                    current_assets[asset_type] -= shortfall
                    shortfall = 0.0
                else:
                    shortfall -= available_liquidity
                    current_assets[asset_type] = 0.0
                
        if shortfall > 0:
            current_assets['Cash'] = max(0.0, current_assets['Cash'] - shortfall)
    
    # Balanced ISA Contribution Tracker
    isa_injection_this_year = 0.0
    if not is_in_italy:
        if initial_net_cashflow >= 0:
            isa_injection_this_year = min(initial_net_cashflow, 40000.0)
        else:
            available_portfolio_liquidity = current_assets.get('Sweep_Account', 0.0) + current_assets.get('Investments', 0.0)
            if available_portfolio_liquidity >= 40000.0:
                current_assets['ISA'] += 40000.0
                isa_injection_this_year = 40000.0
                if current_assets['Sweep_Account'] >= 40000.0:
                    current_assets['Sweep_Account'] -= 40000.0
                else:
                    remainder_to_draw = 40000.0 - current_assets['Sweep_Account']
                    current_assets['Sweep_Account'] = 0.0
                    current_assets['Investments'] -= remainder_to_draw
                    
    row_data['Annual ISA Injection'] = round(isa_injection_this_year, 2)
    
    # --- MARKET COMPOUNDING LAYER ---
    total_wealth = 0
    paper_assets = ['Investments', 'ISA', 'UK_Pensions', 'Gibraltar_ROPS', 'AD_Pension', 'Sweep_Account']
    
    for asset_type in list(current_assets.keys()):
        row_data[asset_type] = round(current_assets[asset_type], 2)
        if current_assets[asset_type] > 0 and asset_type != 'Cash':
            if is_bear_year and asset_type in paper_assets:
                real_rate = active_bear_returns[bear_index]
            else:
                inf_rate = inflation_rates.get(asset_type, 0.0)
                real_rate = growth_rates.get(asset_type, 0.0) - inf_rate
            current_assets[asset_type] *= (1 + real_rate)
            
        if current_assets[asset_type] < 0.01:
            current_assets[asset_type] = 0.0
        total_wealth += row_data[asset_type]
        
    pension_trap_balance = current_assets.get('UK_Pensions', 0.0) + current_assets.get('Gibraltar_ROPS', 0.0)
    estimated_future_tax_drag = pension_trap_balance * 0.33 
    actual_net_worth = total_wealth - sum(current_debts.values())
    spendable_net_worth = actual_net_worth - estimated_future_tax_drag
    
    row_data['Total Net Worth'] = round(actual_net_worth, 2)
    row_data['Estimated Pension Tax Drag'] = round(estimated_future_tax_drag, 2)
    row_data['True Spendable Net Worth'] = round(spendable_net_worth, 2)
    row_data['Emergency Liquidation Levy'] = round(emergency_liquidation_levy, 2)
    row_data['Forced Equity Sales At Loss'] = round(capital_impairment_loss, 2)
    row_data['Cashflow Deficit Alert'] = "CRITICAL DEFICIT" if emergency_liquidation_levy > 30000 else "HEALTHY CASHFLOW"
    
    if i == 0:
        row_data['YoY Change GBP'] = 0.0
        row_data['YoY Change (%)'] = 0.0
    else:
        prev_wealth = data_rows[-1]['True Spendable Net Worth'] 
        change_val = spendable_net_worth - prev_wealth
        row_data['YoY Change GBP'] = round(change_val, 2)
        row_data['YoY Change (%)'] = round((change_val / prev_wealth) * 100, 2) if prev_wealth != 0 else 0.0
        
    base_status = f"Italy Yr {italy_year_index} (7%)" if is_in_italy else "UK Resident"
    if is_bear_year:
        row_data['Tax Status'] = f"{base_status} [{CHOSEN_BEAR_SCENARIO} Yr {bear_index + 1}: {int(active_bear_returns[bear_index]*100)}%]"
    else:
        row_data['Tax Status'] = base_status
        
    row_data['Net Income After Tax'] = round(net_income, 2)
    row_data['Net Annual Operational Cashflow'] = round(initial_net_cashflow, 2)
    row_data['CGT Paid This Year'] = round(cgt_paid, 2)
    row_data['Property Windfall Swept to Portfolio'] = round(property_sale_windfall, 2)
    data_rows.append(row_data)      



# ==============================================================================
# 4. DATA EXPORT TO EXCEL
# ==============================================================================
df = pd.DataFrame(data_rows)

ordered_columns = [
    'Year', 'Tax Status', 'Cashflow Deficit Alert', 'Total Gross Income', 'Lifestyle Living Budget', 'Total Expenses', 
    'Net Income After Tax', 'Net Annual Operational Cashflow', 'Emergency Liquidation Levy', 'Forced Equity Sales At Loss', 'Cash', 
    'Sweep_Account', 'Investments', 'Annual ISA Injection','ISA', 'Manor_House', 'UK_Pensions', 'Gibraltar_ROPS',
    'Total Net Worth', 'Estimated Pension Tax Drag', 'True Spendable Net Worth',
    'Italy Manor PPR CGT Exposure', 'Italy Asset Wealth Tax Exposure',
    'Total Mortgage Debt', 'YoY Change GBP', 'YoY Change (%)'
]

final_columns = [col for col in ordered_columns if col in df.columns]
df = df[final_columns]

output_filename = 'rental_portfolio_exit_strategy.xlsx'
with pd.ExcelWriter(output_filename, engine='openpyxl') as writer:
    df.to_excel(writer, sheet_name='Exit Strategy', index=False)
    workbook = writer.book
    worksheet = writer.sheets['Exit Strategy']
    
    header_font = Font(name='Arial', size=11, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid')
    italy_fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
    bear_fill = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid') 
    thin_border = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))
    
    for col_num, column_title in enumerate(df.columns, 1):
        cell = worksheet.cell(row=1, column=col_num)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    for row_idx in range(2, len(df) + 2):
        tax_status_val = str(worksheet.cell(row=row_idx, column=2).value)
        is_italy = "Italy" in tax_status_val
        is_bear = any(scen in tax_status_val for scen in BEAR_SCENARIOS.keys())
        
        for col_idx, col_name in enumerate(df.columns, 1):
            cell = worksheet.cell(row=row_idx, column=col_idx)
            cell.border = thin_border
            cell.font = Font(name='Arial', size=10)
            
            # Colour prioritization rules
            if is_bear:
                cell.fill = bear_fill
            elif is_italy:
                cell.fill = italy_fill
                
            if col_name in ['Year']:
                cell.number_format = '0'
                cell.alignment = Alignment(horizontal='center')
            elif col_name in ['Tax Status', 'Cashflow Deficit Alert']:
                cell.alignment = Alignment(horizontal='left')
            elif col_name in ['YoY Change (%)']:
                cell.number_format = '0.00"%"'
                cell.alignment = Alignment(horizontal='right')
            else:
                cell.number_format = '£#,##0.00'
                cell.alignment = Alignment(horizontal='right')
                
    for col_idx, col in enumerate(worksheet.columns, 1):
        max_len = 0
        col_letter = get_column_letter(col_idx)
        for cell in col:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))
        worksheet.column_dimensions[col_letter].width = max(max_len + 4, 12)

print(f"Master Engine processed successfully! Segmented cost sheet saved as '{output_filename}'")

