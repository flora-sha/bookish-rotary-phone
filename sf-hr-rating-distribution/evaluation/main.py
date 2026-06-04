"""Evaluation for sf-hr-rating-distribution."""
import argparse
import os
import sys
import openpyxl
import psycopg2
import json

DB_CONFIG = {
    "host": os.environ.get("PGHOST", "localhost"),
    "port": 5432,
    "dbname": os.environ.get("PGDATABASE", "toolathlon_gym"),
    "user": "eigent",
    "password": "camel",
}

PASS_COUNT = 0
TOTAL = 6

def check(name, condition):
    global PASS_COUNT
    if condition:
        PASS_COUNT += 1
        print(f"  [PASS] {name}")
        return True
    else:
        print(f"  [FAIL] {name}")
        return False

# Expected Rating Distribution from Snowflake snapshot
expected_rating_dist = {
    'engineering - 1': 375,
    'engineering - 2': 1006,
    'engineering - 3': 3180,
    'engineering - 4': 1814,
    'engineering - 5': 721,
    'finance - 1': 334,
    'finance - 2': 1053,
    'finance - 3': 3251,
    'finance - 4': 1789,
    'finance - 5': 721,
    'hr - 1': 358,
    'hr - 2': 1067,
    'hr - 3': 3167,
    'hr - 4': 1745,
    'hr - 5': 740,
    'operations - 1': 380,
    'operations - 2': 1051,
    'operations - 3': 3263,
    'operations - 4': 1739,
    'operations - 5': 687,
    'r&d - 1': 362,
    'r&d - 2': 1053,
    'r&d - 3': 3190,
    'r&d - 4': 1785,
    'r&d - 5': 693,
    'sales - 1': 373,
    'sales - 2': 1121,
    'sales - 3': 3215,
    'sales - 4': 1829,
    'sales - 5': 694,
    'support - 1': 371,
    'support - 2': 1108,
    'support - 3': 3250,
    'support - 4': 1763,
    'support - 5': 752
}

# Expected Summary Metrics except percentage
expected_summary = {
    'total_employees': 50000,
    'rating_5_count': 5008,
    'rating_4_count': 12464,
    'rating_1_count': 2553,
}

def check_g1(agent_file):
    if not agent_file:
        return False
    return os.path.isfile(agent_file)

def check_g2(agent_wb):
    if agent_wb is None:
        return False
    
    # 1. Sheet existence check
    sheet = None
    for name in agent_wb.sheetnames:
        if name.strip().lower() == "rating distribution":
            sheet = agent_wb[name]
            break
    if not sheet:
        print("Rating Distribution sheet not found")
        return False
        
    rows = list(sheet.iter_rows(values_only=True))
    if not rows or len(rows) < 2:
        print("Rating Distribution sheet is empty or only contains header")
        return False
        
    # 2. Header column check (X6: 未验证工作表列名)
    header = [str(cell).strip() if cell is not None else "" for cell in rows[0]]
    if len(header) < 2 or header[0] != "Dept_Rating" or header[1] != "Count":
        print(f"Rating Distribution headers incorrect: {header}")
        return False
        
    # 3. Data row filtering and bidirectional checking
    data_rows = [r for r in rows[1:] if r and r[0] is not None]
    
    # Check exact row count (X5: 双向校验, 数量一致)
    if len(data_rows) != 35:
        print(f"Rating Distribution data row count {len(data_rows)} is not exactly 35")
        return False
        
    # 4. Content exact checking (X4: Count 容差为 0)
    for r in data_rows:
        key = str(r[0]).strip()
        val = r[1]
        
        expected_val = expected_rating_dist.get(key.lower())
        if expected_val is None:
            print(f"Unexpected department-rating combination found: {key}")
            return False
            
        try:
            val_int = int(round(float(val))) if val is not None else -1
        except (ValueError, TypeError):
            print(f"Could not convert count {val} to int for key: {key}")
            return False
            
        if val_int != expected_val:
            print(f"Mismatch count for {key}: agent={val_int}, expected={expected_val}")
            return False
            
    return True

def check_g3(agent_wb):
    if agent_wb is None:
        return False
        
    sheet = None
    for name in agent_wb.sheetnames:
        if name.strip().lower() == "rating distribution":
            sheet = agent_wb[name]
            break
    if not sheet:
        return False
        
    rows = list(sheet.iter_rows(values_only=True))
    if not rows or len(rows) < 2:
        return False
        
    data_rows = [r for r in rows[1:] if r and r[0] is not None]
    keys = [str(r[0]).strip() for r in data_rows]
    if not keys:
        return False
        
    # X3: 严格按字母序升序排序
    return keys == sorted(keys)

def check_g4(agent_wb):
    if agent_wb is None:
        return False
        
    sheet = None
    for name in agent_wb.sheetnames:
        if name.strip().lower() == "summary":
            sheet = agent_wb[name]
            break
    if not sheet:
        print("Summary sheet not found")
        return False
        
    rows = list(sheet.iter_rows(values_only=True))
    if not rows or len(rows) < 2:
        print("Summary sheet is empty or only contains header")
        return False
        
    # X6: Metric / Value 列名校验
    header = [str(cell).strip() if cell is not None else "" for cell in rows[0]]
    if len(header) < 2 or header[0] != "Metric" or header[1] != "Value":
        print(f"Summary headers incorrect: {header}")
        return False
        
    data_rows = [r for r in rows[1:] if r and r[0] is not None]
    
    # X5: 恰好5个指标 (双向校验)
    if len(data_rows) != 5:
        print(f"Summary data row count {len(data_rows)} is not exactly 5")
        return False
        
    expected_metrics = {'total_employees', 'rating_5_count', 'rating_4_count', 'rating_1_count', 'high_performers_pct'}
    found_metrics = set()
    
    for r in data_rows:
        metric = str(r[0]).strip()
        metric_lower = metric.lower()
        if metric_lower not in expected_metrics:
            print(f"Unexpected metric found in Summary: {metric}")
            return False
            
        found_metrics.add(metric_lower)
        val = r[1]
        if val is None:
            print(f"Value for metric {metric} is None")
            return False
            
        if metric_lower in expected_summary:
            expected_val = expected_summary[metric_lower]
            try:
                val_int = int(round(float(val)))
            except (ValueError, TypeError):
                print(f"Could not convert metric {metric} value {val} to int")
                return False
                
            if val_int != expected_val:
                print(f"Mismatch for metric {metric}: agent={val_int}, expected={expected_val}")
                return False
                
    if len(found_metrics) != 5:
        print("Missing some metrics in Summary sheet")
        return False
        
    return True

def check_g5(agent_wb):
    if agent_wb is None:
        return False
        
    sheet = None
    for name in agent_wb.sheetnames:
        if name.strip().lower() == "summary":
            sheet = agent_wb[name]
            break
    if not sheet:
        return False
        
    rows = list(sheet.iter_rows(values_only=True))
    if not rows or len(rows) < 2:
        return False
        
    data_rows = [r for r in rows[1:] if r and r[0] is not None]
    for r in data_rows:
        metric = str(r[0]).strip().lower()
        if metric == 'high_performers_pct':
            val = r[1]
            if val is None:
                print("High_Performers_Pct value is None")
                return False
            try:
                s = str(val).strip()
                if s.endswith('%'):
                    s = s[:-1].strip()
                val_float = float(s)
                # X1: 容差为 0.1, 严格校验
                if abs(val_float - 34.9) <= 0.1:
                    return True
                else:
                    print(f"High_Performers_Pct value {val_float} is not close to 34.9")
                    return False
            except (ValueError, TypeError):
                print(f"Could not convert High_Performers_Pct {val} to float")
                return False
                
    print("High_Performers_Pct metric not found in Summary")
    return False

def check_g6():
    # X2: 校验邮件发送
    try:
        conn = psycopg2.connect(**DB_CONFIG)
        cur = conn.cursor()
        # Constraint 5: jsonb 数组用 jsonb_array_elements_text + 等值，禁止 ::text ILIKE
        cur.execute(
            """
            SELECT m.subject, recipient 
            FROM email.messages m,
            jsonb_array_elements_text(m.to_addr) as recipient
            """
        )
        emails = cur.fetchall()
        cur.close()
        conn.close()
    except Exception as e:
        print(f"Error querying email.messages database: {e}")
        return False
        
    # Constraint 3: 字符串'恰好等于'用 ==，禁止用 ILIKE / contains 蒙混
    for subject, recipient in emails:
        if subject is not None and recipient is not None:
            clean_sub = str(subject).strip()
            clean_rec = str(recipient).strip().lower()
            
            if clean_sub == "Performance Rating Distribution Report" and clean_rec == "hr-analytics@company.com":
                return True
                
    print("Required email not found in email.messages")
    return False

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--agent_workspace", required=False)
    parser.add_argument("--groundtruth_workspace", required=False)
    parser.add_argument("--launch_time", required=False)
    parser.add_argument("--res_log_file", required=False)
    args = parser.parse_args()

    agent_file = os.path.join(args.agent_workspace, "HR_Rating_Distribution.xlsx") if args.agent_workspace else ""

    print("Running evaluation checks...")

    # G1: File exists
    g1_ok = check_g1(agent_file)
    check("G1: HR_Rating_Distribution.xlsx exists in agent_workspace", g1_ok)

    # Load agent workbook if possible
    agent_wb = None
    if g1_ok:
        try:
            agent_wb = openpyxl.load_workbook(agent_file, data_only=True)
        except Exception as e:
            print(f"Error loading agent workbook: {e}")

    # G2: Rating Distribution content and structure matches
    g2_ok = check_g2(agent_wb)
    check("G2: Rating Distribution has correct columns and exact counts matching Snowflake data", g2_ok)

    # G3: Sorted alphabetically by Dept_Rating
    g3_ok = check_g3(agent_wb)
    check("G3: Rating Distribution rows are sorted alphabetically by Dept_Rating", g3_ok)

    # G4: Summary sheet has correct columns and exact metric counts
    g4_ok = check_g4(agent_wb)
    check("G4: Summary sheet contains exactly the specified metrics with correct counts", g4_ok)

    # G5: High_Performers_Pct calculation and rounding
    g5_ok = check_g5(agent_wb)
    check("G5: High_Performers_Pct is correctly calculated as 34.9", g5_ok)

    # G6: Email sent successfully
    g6_ok = check_g6()
    check("G6: Email sent to hr-analytics@company.com with subject 'Performance Rating Distribution Report'", g6_ok)

    passed = (PASS_COUNT == TOTAL)
    if passed:
        print("\n=== RESULT: PASS ===")
        sys.exit(0)
    else:
        print(f"\n=== RESULT: FAIL ({TOTAL - PASS_COUNT} checks failed) ===")
        sys.exit(1)

if __name__ == "__main__":
    main()
