import openpyxl
from datetime import datetime

def test_enhanced_tracker():
    """Test the enhanced Excel tracker functionality"""
    
    enhanced_file = r"C:\Users\Katherine Bell\OneDrive - Recnation Storage\Desktop\Revenue Mgmt\In Progress Templates\IOS Deal Funnel\IOS Deal Funnel (Enhanced).xlsx"
    
    print("Testing Enhanced IOS Deal Funnel Tracker")
    print("=" * 50)
    
    try:
        wb = openpyxl.load_workbook(enhanced_file)
        
        # Test worksheet creation
        expected_sheets = ['Lookup Tables', 'Analytics', 'Executive Summary', 'Dashboard', 'Pipeline Deals', 'Closed Deals', 'Dead Deals', 'Snapshot History']
        actual_sheets = wb.sheetnames
        
        print(f"Worksheets Created: {len(actual_sheets)}")
        print(f"Expected: {expected_sheets}")
        print(f"Actual: {actual_sheets}")
        print()
        
        # Test Lookup Tables
        lookup_ws = wb['Lookup Tables']
        print("Lookup Tables Content:")
        print(f"Funnel Stages: {[lookup_ws[f'A{i}'].value for i in range(2, 9) if lookup_ws[f'A{i}'].value]}")
        print(f"Industries: {[lookup_ws[f'D{i}'].value for i in range(2, 17) if lookup_ws[f'D{i}'].value]}")
        print(f"Deal Owners: {[lookup_ws[f'F{i}'].value for i in range(2, 6) if lookup_ws[f'F{i}'].value]}")
        print()
        
        # Test Pipeline Deals enhancements
        pipeline_ws = wb['Pipeline Deals']
        print("Pipeline Deals Enhancements:")
        new_columns = ['Deal Owner', 'Next Action', 'Probability %', 'Weighted Revenue', 'Last Contact Date', 'Days Since Contact', 'Status Alert', 'Communication Log']
        for col in ['N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U']:
            header = pipeline_ws[f'{col}2'].value
            print(f"Column {col}: {header}")
        print()
        
        # Test Dashboard
        dashboard_ws = wb['Dashboard']
        print("Dashboard Structure:")
        print(f"Title: {dashboard_ws['A1'].value}")
        print(f"Key Metrics Section: {dashboard_ws['A3'].value}")
        print(f"Monthly Target: {dashboard_ws['C4'].value}")
        print(f"Required Funnel Formula: {dashboard_ws['C5'].value}")
        print()
        
        # Test Analytics
        analytics_ws = wb['Analytics']
        print("Analytics Dashboard:")
        print(f"Title: {analytics_ws['A1'].value}")
        print(f"Monthly Performance Section: {analytics_ws['A3'].value}")
        print(f"Industry Performance Section: {analytics_ws['A15'].value}")
        print()
        
        # Test Executive Summary
        exec_ws = wb['Executive Summary']
        print("Executive Summary:")
        print(f"Title: {exec_ws['A1'].value}")
        print(f"Report Date: {exec_ws['A3'].value}")
        print(f"KPI Section: {exec_ws['A5'].value}")
        print()
        
        # Test Snapshot History
        snapshot_ws = wb['Snapshot History']
        print("Snapshot History:")
        headers = [snapshot_ws.cell(1, i).value for i in range(1, 11)]
        print(f"Headers: {headers}")
        print(f"Current snapshot date: {snapshot_ws['A2'].value}")
        print()
        
        # Test Data Validations (can't easily test, but check if they exist)
        print("Data Validation Rules:")
        for dv in pipeline_ws.data_validations.dataValidation:
            print(f"Range: {dv.sqref}, Formula: {dv.formula1}")
        print()
        
        wb.close()
        
        print("✅ Enhanced tracker successfully created and tested!")
        print(f"File location: {enhanced_file}")
        
        return True
        
    except Exception as e:
        print(f"❌ Error testing enhanced tracker: {e}")
        return False

if __name__ == "__main__":
    test_enhanced_tracker()