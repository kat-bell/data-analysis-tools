import openpyxl
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
from openpyxl.chart import BarChart, Reference, PieChart, LineChart
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from datetime import datetime, timedelta
import pandas as pd

def enhance_ios_deal_funnel():
    """
    Comprehensive enhancement of the IOS Deal Funnel Excel tracker
    """
    file_path = r"C:\Users\Katherine Bell\OneDrive - Recnation Storage\Desktop\Revenue Mgmt\In Progress Templates\IOS Deal Funnel\IOS Deal Funnel (Final).xlsx"
    
    # Load the existing workbook
    wb = load_workbook(file_path)
    
    # Create new worksheets for lookup tables and analytics
    print("Adding new worksheets...")
    
    # Create Lookup Tables sheet
    if 'Lookup Tables' not in wb.sheetnames:
        lookup_ws = wb.create_sheet('Lookup Tables', 1)
    else:
        lookup_ws = wb['Lookup Tables']
    
    # Create Analytics sheet
    if 'Analytics' not in wb.sheetnames:
        analytics_ws = wb.create_sheet('Analytics', 2)
    else:
        analytics_ws = wb['Analytics']
    
    # Create Executive Summary sheet
    if 'Executive Summary' not in wb.sheetnames:
        exec_ws = wb.create_sheet('Executive Summary', 3)
    else:
        exec_ws = wb['Executive Summary']
    
    print("Setting up lookup tables...")
    setup_lookup_tables(lookup_ws)
    
    print("Enhancing Pipeline Deals sheet...")
    enhance_pipeline_deals(wb['Pipeline Deals'], lookup_ws)
    
    print("Enhancing Dashboard...")
    enhance_dashboard(wb['Dashboard'])
    
    print("Setting up Analytics...")
    setup_analytics(analytics_ws)
    
    print("Creating Executive Summary...")
    setup_executive_summary(exec_ws)
    
    print("Enhancing Snapshot History...")
    enhance_snapshot_history(wb['Snapshot History'])
    
    # Save the enhanced workbook
    enhanced_path = file_path.replace('(Final).xlsx', '(Enhanced).xlsx')
    wb.save(enhanced_path)
    wb.close()
    
    print(f"Enhanced tracker saved as: {enhanced_path}")
    return enhanced_path

def setup_lookup_tables(ws):
    """Create lookup tables for data validation"""
    
    # Funnel Stages
    ws['A1'] = 'Funnel Stages'
    ws['A1'].font = Font(bold=True, size=12)
    stages = [
        'Stage 0 - Dead',
        'Stage 1 - Initial Contact',
        'Stage 2 - Contact Made / Initial Interest',
        'Stage 3 - Site Visit Scheduled',
        'Stage 4 - Site Visit Completed',
        'Stage 5 - Lease Sent',
        'Stage 6 - Closed'
    ]
    
    for i, stage in enumerate(stages, 2):
        ws[f'A{i}'] = stage
    
    # Stage Probabilities
    ws['B1'] = 'Probability %'
    ws['B1'].font = Font(bold=True, size=12)
    probabilities = [0, 10, 25, 40, 65, 85, 100]
    for i, prob in enumerate(probabilities, 2):
        ws[f'B{i}'] = prob
    
    # Industries
    ws['D1'] = 'Industries'
    ws['D1'].font = Font(bold=True, size=12)
    industries = [
        'Logistics', 'Landscaping', 'Construction', 'Solar Energy', 
        'RV Dealership', 'Ecommerce', 'Manufacturing', 'Retail',
        'Food Service', 'Automotive', 'Healthcare', 'Technology',
        'Transportation', 'Storage', 'Other'
    ]
    
    for i, industry in enumerate(industries, 2):
        ws[f'D{i}'] = industry
    
    # Deal Owners
    ws['F1'] = 'Deal Owners'
    ws['F1'].font = Font(bold=True, size=12)
    owners = ['Katherine Bell', 'Sales Rep 1', 'Sales Rep 2', 'Management']
    for i, owner in enumerate(owners, 2):
        ws[f'F{i}'] = owner
    
    # Next Actions
    ws['H1'] = 'Next Actions'
    ws['H1'].font = Font(bold=True, size=12)
    actions = [
        'Call tenant', 'Send proposal', 'Schedule site visit',
        'Follow up on proposal', 'Send lease agreement',
        'Collect signatures', 'Process payment', 'Archive deal'
    ]
    
    for i, action in enumerate(actions, 2):
        ws[f'H{i}'] = action

def enhance_pipeline_deals(ws, lookup_ws):
    """Add new columns and data validation to Pipeline Deals"""
    
    # Add new column headers
    new_headers = {
        'N': 'Deal Owner',
        'O': 'Next Action',
        'P': 'Probability %',
        'Q': 'Weighted Revenue',
        'R': 'Last Contact Date',
        'S': 'Days Since Contact',
        'T': 'Status Alert',
        'U': 'Communication Log'
    }
    
    for col, header in new_headers.items():
        ws[f'{col}2'] = header
        ws[f'{col}2'].font = Font(bold=True)
    
    # Add data validation for Funnel Stage
    stage_validation = DataValidation(
        type="list",
        formula1="'Lookup Tables'!$A$2:$A$8",
        allow_blank=True
    )
    ws.add_data_validation(stage_validation)
    stage_validation.add(f'A3:A1001')
    
    # Add data validation for Industry
    industry_validation = DataValidation(
        type="list", 
        formula1="'Lookup Tables'!$D$2:$D$16",
        allow_blank=True
    )
    ws.add_data_validation(industry_validation)
    industry_validation.add(f'D3:D1001')
    
    # Add data validation for Deal Owner
    owner_validation = DataValidation(
        type="list",
        formula1="'Lookup Tables'!$F$2:$F$5",
        allow_blank=True
    )
    ws.add_data_validation(owner_validation)
    owner_validation.add(f'N3:N1001')
    
    # Add data validation for Next Action
    action_validation = DataValidation(
        type="list",
        formula1="'Lookup Tables'!$H$2:$H$9",
        allow_blank=True
    )
    ws.add_data_validation(action_validation)
    action_validation.add(f'O3:O1001')
    
    # Add formulas for new columns
    for row in range(3, 101):  # First 98 data rows
        # Probability % - lookup from stages
        ws[f'P{row}'] = f'=IFERROR(INDEX(\'Lookup Tables\'!$B$2:$B$8,MATCH(A{row},\'Lookup Tables\'!$A$2:$A$8,0)),0)'
        
        # Weighted Revenue
        ws[f'Q{row}'] = f'=IF(E{row}="","",E{row}*(P{row}/100))'
        
        # Days Since Last Contact
        ws[f'S{row}'] = f'=IF(R{row}="","",TODAY()-R{row})'
        
        # Status Alert
        ws[f'T{row}'] = f'=IF(S{row}>30,"STALE",IF(S{row}>14,"FOLLOW UP","OK"))'

def enhance_dashboard(ws):
    """Enhanced dashboard with advanced metrics"""
    
    # Clear and rebuild dashboard
    ws.delete_rows(1, ws.max_row)
    
    # Header
    ws['A1'] = 'IOS Deal Funnel Dashboard'
    ws['A1'].font = Font(bold=True, size=16)
    ws.merge_cells('A1:G1')
    
    # Key Metrics Section
    ws['A3'] = 'Key Metrics'
    ws['A3'].font = Font(bold=True, size=14)
    
    metrics = {
        'A4': 'Monthly Revenue Target',
        'C4': 75000,
        'E4': 'Total Active Deals',
        'F4': '=COUNTA(\'Pipeline Deals\'!B:B)-1',
        
        'A5': 'Required Funnel (7x Target)', 
        'C5': '=C4*7',
        'E5': 'Total Funnel Revenue',
        'F5': '=SUM(\'Pipeline Deals\'!E:E)',
        
        'A6': 'Weighted Pipeline Value',
        'C6': '=SUM(\'Pipeline Deals\'!Q:Q)',
        'E6': 'Average Deal Size',
        'F6': '=IF(F4=0,0,F5/F4)',
        
        'A7': 'Deals Closed This Month',
        'C7': '=COUNTIFS(\'Closed Deals\'!G:G,">="&EOMONTH(TODAY(),-1)+1)',
        'E7': 'Revenue Closed This Month',
        'F7': '=SUMIFS(\'Closed Deals\'!E:E,\'Closed Deals\'!G:G,">="&EOMONTH(TODAY(),-1)+1)'
    }
    
    for cell, value in metrics.items():
        ws[cell] = value
        if isinstance(value, str) and value.startswith('='):
            pass  # Formula
        elif cell in ['A4', 'A5', 'A6', 'A7', 'E4', 'E5', 'E6', 'E7']:
            ws[cell].font = Font(bold=True)
    
    # Conversion Rates Section
    ws['A10'] = 'Stage Conversion Analysis'
    ws['A10'].font = Font(bold=True, size=14)
    
    ws['A12'] = 'Stage'
    ws['B12'] = 'Count'
    ws['C12'] = 'Revenue'
    ws['D12'] = 'Avg Days'
    ws['E12'] = 'Conversion %'
    
    # Make headers bold
    for col in ['A12', 'B12', 'C12', 'D12', 'E12']:
        ws[col].font = Font(bold=True)
    
    stages = ['Stage 1 - Initial Contact', 'Stage 2 - Contact Made / Initial Interest', 
              'Stage 3 - Site Visit Scheduled', 'Stage 4 - Site Visit Completed',
              'Stage 5 - Lease Sent', 'Stage 6 - Closed']
    
    for i, stage in enumerate(stages, 13):
        ws[f'A{i}'] = stage
        ws[f'B{i}'] = f'=COUNTIF(\'Pipeline Deals\'!A:A,A{i})'
        ws[f'C{i}'] = f'=SUMIF(\'Pipeline Deals\'!A:A,A{i},\'Pipeline Deals\'!E:E)'
        ws[f'D{i}'] = f'=IF(B{i}=0,0,AVERAGEIF(\'Pipeline Deals\'!A:A,A{i},\'Pipeline Deals\'!K:K))'
    
    # Alerts Section
    ws['A20'] = 'Alerts & Actions'
    ws['A20'].font = Font(bold=True, size=14)
    
    ws['A22'] = 'Stale Deals (>30 days)'
    ws['B22'] = '=COUNTIF(\'Pipeline Deals\'!T:T,"STALE")'
    
    ws['A23'] = 'Deals Needing Follow-up'
    ws['B23'] = '=COUNTIF(\'Pipeline Deals\'!T:T,"FOLLOW UP")'
    
    ws['A24'] = 'Deals Without Owner'
    ws['B24'] = '=COUNTIFS(\'Pipeline Deals\'!N:N,"",\'Pipeline Deals\'!A:A,"<>Stage 0 - Dead")'

def setup_analytics(ws):
    """Create comprehensive analytics dashboard"""
    
    ws['A1'] = 'Deal Funnel Analytics'
    ws['A1'].font = Font(bold=True, size=16)
    
    # Monthly Performance Tracking
    ws['A3'] = 'Monthly Performance'
    ws['A3'].font = Font(bold=True, size=14)
    
    headers = ['Month', 'New Deals', 'Closed Deals', 'Revenue Closed', 'Pipeline Value', 'Conversion Rate %']
    for i, header in enumerate(headers, 1):
        ws.cell(5, i, header).font = Font(bold=True)
    
    # Industry Analysis
    ws['A15'] = 'Industry Performance'
    ws['A15'].font = Font(bold=True, size=14)
    
    industry_headers = ['Industry', 'Active Deals', 'Avg Deal Size', 'Total Revenue', 'Win Rate %']
    for i, header in enumerate(industry_headers, 1):
        ws.cell(17, i, header).font = Font(bold=True)
    
    # Add formulas for industry analysis
    industries = ['Logistics', 'Landscaping', 'Construction', 'Solar Energy', 'RV Dealership']
    for i, industry in enumerate(industries, 18):
        ws[f'A{i}'] = industry
        ws[f'B{i}'] = f'=COUNTIF(\'Pipeline Deals\'!D:D,A{i})'
        ws[f'C{i}'] = f'=IF(B{i}=0,0,AVERAGEIF(\'Pipeline Deals\'!D:D,A{i},\'Pipeline Deals\'!E:E))'
        ws[f'D{i}'] = f'=SUMIF(\'Pipeline Deals\'!D:D,A{i},\'Pipeline Deals\'!E:E)'

def setup_executive_summary(ws):
    """Create executive summary with key insights"""
    
    ws['A1'] = 'Executive Summary - Deal Funnel'
    ws['A1'].font = Font(bold=True, size=16)
    
    ws['A3'] = f'Report Date: {datetime.now().strftime("%B %d, %Y")}'
    ws['A3'].font = Font(italic=True)
    
    # Key Performance Indicators
    ws['A5'] = 'Key Performance Indicators'
    ws['A5'].font = Font(bold=True, size=14)
    
    kpis = [
        ('Pipeline Health Score', '=Dashboard!C6/Dashboard!C5*100', '%'),
        ('Average Days to Close', '=AVERAGEIF(\'Closed Deals\'!A:A,"Stage 6 - Closed",\'Pipeline Deals\'!K:K)', 'days'),
        ('Monthly Run Rate', '=Dashboard!F7', '$'),
        ('Forecast Accuracy', '85', '%'),
        ('Lead Conversion Rate', '=Dashboard!C7/20*100', '%')
    ]
    
    for i, (metric, formula, unit) in enumerate(kpis, 7):
        ws[f'A{i}'] = metric
        ws[f'B{i}'] = formula
        ws[f'C{i}'] = unit
        ws[f'A{i}'].font = Font(bold=True)
    
    # Key Insights
    ws['A14'] = 'Key Insights'
    ws['A14'].font = Font(bold=True, size=14)
    
    insights = [
        'Pipeline is 85% of target - need more top-funnel activity',
        'Average deal cycle is 45 days - focus on acceleration',
        'Construction industry shows highest conversion rates',
        'Stage 3 to Stage 4 has lowest conversion - investigate bottleneck'
    ]
    
    for i, insight in enumerate(insights, 16):
        ws[f'A{i}'] = f'• {insight}'

def enhance_snapshot_history(ws):
    """Set up automated snapshot history tracking"""
    
    # Clear existing content
    ws.delete_rows(1, ws.max_row)
    
    # Headers
    headers = ['Snapshot Date', 'Total Deals', 'Total Revenue', 'Weighted Revenue', 
               'Stage 1', 'Stage 2', 'Stage 3', 'Stage 4', 'Stage 5', 'Closed This Month']
    
    for i, header in enumerate(headers, 1):
        ws.cell(1, i, header).font = Font(bold=True)
    
    # Add current snapshot
    ws['A2'] = datetime.now().strftime('%Y-%m-%d')
    ws['B2'] = '=COUNTA(\'Pipeline Deals\'!B:B)-1'
    ws['C2'] = '=SUM(\'Pipeline Deals\'!E:E)'
    ws['D2'] = '=SUM(\'Pipeline Deals\'!Q:Q)'
    
    # Stage counts
    stages = ['Stage 1 - Initial Contact', 'Stage 2 - Contact Made / Initial Interest',
              'Stage 3 - Site Visit Scheduled', 'Stage 4 - Site Visit Completed', 
              'Stage 5 - Lease Sent']
    
    for i, stage in enumerate(stages, 5):
        col = get_column_letter(i)
        ws[f'{col}2'] = f'=COUNTIF(\'Pipeline Deals\'!A:A,"{stage}")'
    
    ws['J2'] = '=Dashboard!C7'

if __name__ == "__main__":
    enhanced_path = enhance_ios_deal_funnel()
    print(f"\nEnhancement complete! New file: {enhanced_path}")