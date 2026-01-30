"""
Compensation Analysis Dashboard Generator
Analyzes employee compensation data and generates a comprehensive Excel dashboard
"""

import pandas as pd
import numpy as np
from datetime import datetime

def load_and_clean_data(file_path):
    """Load and clean the compensation data"""
    df = pd.read_excel(file_path, sheet_name='Sheet1')

    # Skip the header description row
    df = df.iloc[1:].reset_index(drop=True)

    # Rename columns for easier handling
    column_mapping = {
        'Employee Code': 'EmpCode',
        'Country / Location': 'Country',
        'City': 'City',
        'State / Province': 'State',
        'Internal Job Title': 'JobTitle',
        'Hire Date': 'HireDate',
        'Business Unit Name': 'BusinessUnit',
        'Division': 'Division',
        'Department Name': 'Department',
        'Gender': 'Gender',
        'Basic Salary [CFY] in INR lakhs (annual)': 'BasicSalary',
        'Cash Incentives Eligibility [CFY]': 'CashIncentiveEligibility',
        'Target Cash Incentives [CFY]': 'TargetCashIncentive',
        'Retirals / Superannuation [CFY]': 'Retirals',
        'Gratuity [CFY]': 'Gratuity',
        'Housing and Rent Allowance [CFY]': 'HRA',
        'Insurance Schemes Premium [CFY]': 'Insurance',
        'Other Allowances [CFY]': 'OtherAllowances',
        'Client TFP [CFY]': 'TFP',
        'Client TCC [CFY]': 'TCC'
    }

    df = df.rename(columns=column_mapping)

    # Keep only relevant columns
    cols_to_keep = list(column_mapping.values())
    cols_to_keep = [c for c in cols_to_keep if c in df.columns]
    df = df[cols_to_keep]

    # Convert numeric columns
    numeric_cols = ['BasicSalary', 'CashIncentiveEligibility', 'TargetCashIncentive',
                    'Retirals', 'Gratuity', 'HRA', 'Insurance', 'OtherAllowances', 'TFP', 'TCC']

    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')

    # Convert date
    if 'HireDate' in df.columns:
        df['HireDate'] = pd.to_datetime(df['HireDate'], errors='coerce')
        df['YearsOfService'] = (datetime.now() - df['HireDate']).dt.days / 365.25

    # Extract level from job title
    df['Level'] = df['JobTitle'].apply(extract_level)

    return df


def extract_level(job_title):
    """Extract level/seniority from job title"""
    if pd.isna(job_title):
        return 'Unknown'

    job_title = str(job_title).lower()

    # Define level hierarchy
    if 'founder' in job_title or 'ceo' in job_title or 'cto' in job_title or 'cfo' in job_title:
        return 'C-Level/Founder'
    elif 'head' in job_title or 'director' in job_title or 'vp' in job_title:
        return 'Head/Director'
    elif 'senior manager' in job_title or 'sr manager' in job_title:
        return 'Senior Manager'
    elif 'manager' in job_title and 'senior' not in job_title:
        return 'Manager'
    elif 'lead' in job_title or 'principal' in job_title or 'group' in job_title:
        return 'Lead/Principal'
    elif 'senior' in job_title or 'sr ' in job_title or ' 3' in job_title or ' 2' in job_title:
        return 'Senior IC'
    elif ' 1' in job_title or 'junior' in job_title or 'associate' in job_title:
        return 'Junior IC'
    else:
        return 'IC'


def create_summary_dashboard(df):
    """Create overall summary metrics"""
    summary = {
        'Metric': [
            'Total Employees',
            'Total Divisions',
            'Total Departments',
            'Total Locations',
            '',
            '--- COMPENSATION OVERVIEW ---',
            'Average Basic Salary (Lakhs)',
            'Median Basic Salary (Lakhs)',
            'Average TFP (Lakhs)',
            'Median TFP (Lakhs)',
            'Average TCC (Lakhs)',
            'Median TCC (Lakhs)',
            'Min TCC (Lakhs)',
            'Max TCC (Lakhs)',
            '',
            '--- GENDER DISTRIBUTION ---',
            'Male Employees',
            'Female Employees',
            'Male %',
            'Female %',
            '',
            '--- DIVISION DISTRIBUTION ---',
        ],
        'Value': [
            len(df),
            df['Division'].nunique(),
            df['Department'].nunique(),
            df['City'].nunique(),
            '',
            '',
            round(df['BasicSalary'].mean(), 2),
            round(df['BasicSalary'].median(), 2),
            round(df['TFP'].mean(), 2),
            round(df['TFP'].median(), 2),
            round(df['TCC'].mean(), 2),
            round(df['TCC'].median(), 2),
            round(df['TCC'].min(), 2),
            round(df['TCC'].max(), 2),
            '',
            '',
            len(df[df['Gender'] == 'Male']),
            len(df[df['Gender'] == 'Female']),
            round(len(df[df['Gender'] == 'Male']) / len(df) * 100, 1),
            round(len(df[df['Gender'] == 'Female']) / len(df) * 100, 1),
            '',
            '',
        ]
    }

    # Add division distribution
    for div in df['Division'].dropna().unique():
        summary['Metric'].append(f'{div} Headcount')
        summary['Value'].append(len(df[df['Division'] == div]))

    return pd.DataFrame(summary)


def create_division_analysis(df):
    """Create division-wise compensation analysis"""
    division_stats = df.groupby('Division').agg({
        'EmpCode': 'count',
        'BasicSalary': ['mean', 'median', 'min', 'max', 'std'],
        'TFP': ['mean', 'median', 'min', 'max'],
        'TCC': ['mean', 'median', 'min', 'max'],
        'TargetCashIncentive': 'mean',
        'HRA': 'mean',
        'Retirals': 'mean'
    }).round(2)

    # Flatten column names
    division_stats.columns = ['_'.join(col).strip() for col in division_stats.columns.values]
    division_stats = division_stats.rename(columns={'EmpCode_count': 'Headcount'})
    division_stats = division_stats.reset_index()

    return division_stats


def create_department_analysis(df):
    """Create department-wise compensation analysis"""
    dept_stats = df.groupby(['Division', 'Department']).agg({
        'EmpCode': 'count',
        'BasicSalary': ['mean', 'median', 'min', 'max'],
        'TFP': ['mean', 'median'],
        'TCC': ['mean', 'median', 'min', 'max'],
    }).round(2)

    dept_stats.columns = ['_'.join(col).strip() for col in dept_stats.columns.values]
    dept_stats = dept_stats.rename(columns={'EmpCode_count': 'Headcount'})
    dept_stats = dept_stats.reset_index()
    dept_stats = dept_stats.sort_values(['Division', 'TCC_mean'], ascending=[True, False])

    return dept_stats


def create_level_analysis(df):
    """Create level/seniority-wise compensation analysis"""
    level_stats = df.groupby('Level').agg({
        'EmpCode': 'count',
        'BasicSalary': ['mean', 'median', 'min', 'max'],
        'TFP': ['mean', 'median'],
        'TCC': ['mean', 'median', 'min', 'max'],
        'TargetCashIncentive': 'mean',
    }).round(2)

    level_stats.columns = ['_'.join(col).strip() for col in level_stats.columns.values]
    level_stats = level_stats.rename(columns={'EmpCode_count': 'Headcount'})
    level_stats = level_stats.reset_index()

    # Sort by hierarchy
    level_order = ['C-Level/Founder', 'Head/Director', 'Senior Manager', 'Manager',
                   'Lead/Principal', 'Senior IC', 'IC', 'Junior IC', 'Unknown']
    level_stats['Level'] = pd.Categorical(level_stats['Level'], categories=level_order, ordered=True)
    level_stats = level_stats.sort_values('Level')

    return level_stats


def create_job_title_analysis(df):
    """Create job title-wise compensation analysis"""
    job_stats = df.groupby('JobTitle').agg({
        'EmpCode': 'count',
        'Division': 'first',
        'Department': 'first',
        'BasicSalary': ['mean', 'median', 'min', 'max'],
        'TFP': ['mean', 'median'],
        'TCC': ['mean', 'median', 'min', 'max'],
    }).round(2)

    job_stats.columns = ['_'.join(col).strip() for col in job_stats.columns.values]
    job_stats = job_stats.rename(columns={
        'EmpCode_count': 'Headcount',
        'Division_first': 'Division',
        'Department_first': 'Department'
    })
    job_stats = job_stats.reset_index()
    job_stats = job_stats.sort_values('TCC_mean', ascending=False)

    return job_stats


def create_gender_analysis(df):
    """Create gender-wise compensation analysis"""
    # Overall gender stats
    gender_overall = df.groupby('Gender').agg({
        'EmpCode': 'count',
        'BasicSalary': ['mean', 'median'],
        'TFP': ['mean', 'median'],
        'TCC': ['mean', 'median'],
        'TargetCashIncentive': 'mean',
    }).round(2)

    gender_overall.columns = ['_'.join(col).strip() for col in gender_overall.columns.values]
    gender_overall = gender_overall.rename(columns={'EmpCode_count': 'Headcount'})
    gender_overall = gender_overall.reset_index()

    return gender_overall


def create_gender_by_level(df):
    """Create gender analysis by level"""
    gender_level = df.groupby(['Level', 'Gender']).agg({
        'EmpCode': 'count',
        'BasicSalary': 'mean',
        'TCC': 'mean',
    }).round(2)

    gender_level.columns = ['Headcount', 'Avg_BasicSalary', 'Avg_TCC']
    gender_level = gender_level.reset_index()

    # Pivot for easier comparison
    gender_pivot = gender_level.pivot_table(
        index='Level',
        columns='Gender',
        values=['Headcount', 'Avg_BasicSalary', 'Avg_TCC'],
        fill_value=0
    )
    gender_pivot.columns = ['_'.join(col).strip() for col in gender_pivot.columns.values]
    gender_pivot = gender_pivot.reset_index()

    # Calculate pay gap
    if 'Avg_TCC_Male' in gender_pivot.columns and 'Avg_TCC_Female' in gender_pivot.columns:
        gender_pivot['TCC_Gap_%'] = round(
            (gender_pivot['Avg_TCC_Male'] - gender_pivot['Avg_TCC_Female']) /
            gender_pivot['Avg_TCC_Male'] * 100, 2
        )

    return gender_pivot


def create_gender_by_division(df):
    """Create gender analysis by division"""
    gender_div = df.groupby(['Division', 'Gender']).agg({
        'EmpCode': 'count',
        'TCC': 'mean',
    }).round(2)

    gender_div.columns = ['Headcount', 'Avg_TCC']
    gender_div = gender_div.reset_index()

    # Pivot for easier comparison
    gender_pivot = gender_div.pivot_table(
        index='Division',
        columns='Gender',
        values=['Headcount', 'Avg_TCC'],
        fill_value=0
    )
    gender_pivot.columns = ['_'.join(col).strip() for col in gender_pivot.columns.values]
    gender_pivot = gender_pivot.reset_index()

    return gender_pivot


def create_location_analysis(df):
    """Create location-wise compensation analysis"""
    location_stats = df.groupby('City').agg({
        'EmpCode': 'count',
        'BasicSalary': ['mean', 'median', 'min', 'max'],
        'TFP': ['mean', 'median'],
        'TCC': ['mean', 'median', 'min', 'max'],
    }).round(2)

    location_stats.columns = ['_'.join(col).strip() for col in location_stats.columns.values]
    location_stats = location_stats.rename(columns={'EmpCode_count': 'Headcount'})
    location_stats = location_stats.reset_index()

    return location_stats


def create_percentile_analysis(df):
    """Create percentile analysis for compensation"""
    percentiles = [10, 25, 50, 75, 90, 95]

    # Overall percentiles
    overall_pct = pd.DataFrame({
        'Percentile': [f'P{p}' for p in percentiles],
        'BasicSalary': [round(df['BasicSalary'].quantile(p/100), 2) for p in percentiles],
        'TFP': [round(df['TFP'].quantile(p/100), 2) for p in percentiles],
        'TCC': [round(df['TCC'].quantile(p/100), 2) for p in percentiles],
    })

    return overall_pct


def create_percentile_by_division(df):
    """Create percentile analysis by division"""
    results = []
    percentiles = [25, 50, 75, 90]

    for division in df['Division'].dropna().unique():
        div_df = df[df['Division'] == division]
        for p in percentiles:
            results.append({
                'Division': division,
                'Percentile': f'P{p}',
                'BasicSalary': round(div_df['BasicSalary'].quantile(p/100), 2),
                'TFP': round(div_df['TFP'].quantile(p/100), 2),
                'TCC': round(div_df['TCC'].quantile(p/100), 2),
            })

    return pd.DataFrame(results)


def create_percentile_by_level(df):
    """Create percentile analysis by level"""
    results = []
    percentiles = [25, 50, 75, 90]

    for level in df['Level'].dropna().unique():
        level_df = df[df['Level'] == level]
        if len(level_df) >= 4:  # Need at least 4 data points for meaningful percentiles
            for p in percentiles:
                results.append({
                    'Level': level,
                    'Percentile': f'P{p}',
                    'BasicSalary': round(level_df['BasicSalary'].quantile(p/100), 2),
                    'TFP': round(level_df['TFP'].quantile(p/100), 2),
                    'TCC': round(level_df['TCC'].quantile(p/100), 2),
                })

    return pd.DataFrame(results)


def create_comp_breakdown(df):
    """Create compensation breakdown analysis"""
    # Calculate average breakdown
    breakdown = pd.DataFrame({
        'Component': ['Basic Salary', 'Target Cash Incentive', 'Retirals', 'Gratuity',
                      'HRA', 'Insurance', 'Other Allowances'],
        'Average (Lakhs)': [
            round(df['BasicSalary'].mean(), 2),
            round(df['TargetCashIncentive'].mean(), 2),
            round(df['Retirals'].mean(), 2),
            round(df['Gratuity'].mean(), 2),
            round(df['HRA'].mean(), 2),
            round(df['Insurance'].mean(), 2),
            round(df['OtherAllowances'].mean(), 2),
        ]
    })

    total = breakdown['Average (Lakhs)'].sum()
    breakdown['% of Total'] = round(breakdown['Average (Lakhs)'] / total * 100, 1)

    return breakdown


def create_comp_breakdown_by_division(df):
    """Create compensation breakdown by division"""
    results = []

    for division in df['Division'].dropna().unique():
        div_df = df[df['Division'] == division]
        results.append({
            'Division': division,
            'Headcount': len(div_df),
            'Avg_BasicSalary': round(div_df['BasicSalary'].mean(), 2),
            'Avg_TargetIncentive': round(div_df['TargetCashIncentive'].mean(), 2),
            'Avg_Retirals': round(div_df['Retirals'].mean(), 2),
            'Avg_HRA': round(div_df['HRA'].mean(), 2),
            'Avg_Insurance': round(div_df['Insurance'].mean(), 2),
            'Avg_OtherAllowances': round(div_df['OtherAllowances'].mean(), 2),
            'Avg_TFP': round(div_df['TFP'].mean(), 2),
            'Avg_TCC': round(div_df['TCC'].mean(), 2),
        })

    return pd.DataFrame(results)


def create_tenure_analysis(df):
    """Create tenure/experience-wise analysis"""
    if 'YearsOfService' not in df.columns:
        return pd.DataFrame()

    # Create tenure buckets
    bins = [0, 1, 2, 3, 5, 10, 100]
    labels = ['0-1 years', '1-2 years', '2-3 years', '3-5 years', '5-10 years', '10+ years']
    df['TenureBucket'] = pd.cut(df['YearsOfService'], bins=bins, labels=labels, right=False)

    tenure_stats = df.groupby('TenureBucket', observed=True).agg({
        'EmpCode': 'count',
        'BasicSalary': ['mean', 'median'],
        'TCC': ['mean', 'median'],
    }).round(2)

    tenure_stats.columns = ['_'.join(col).strip() for col in tenure_stats.columns.values]
    tenure_stats = tenure_stats.rename(columns={'EmpCode_count': 'Headcount'})
    tenure_stats = tenure_stats.reset_index()

    return tenure_stats


def generate_dashboard(input_file, output_file):
    """Generate the complete compensation dashboard"""
    print(f"Loading data from {input_file}...")
    df = load_and_clean_data(input_file)
    print(f"Loaded {len(df)} employee records")

    print("Generating analysis...")

    # Create all analysis dataframes
    analyses = {
        'Summary': create_summary_dashboard(df),
        'Division Analysis': create_division_analysis(df),
        'Department Analysis': create_department_analysis(df),
        'Level Analysis': create_level_analysis(df),
        'Job Title Analysis': create_job_title_analysis(df),
        'Gender Overall': create_gender_analysis(df),
        'Gender by Level': create_gender_by_level(df),
        'Gender by Division': create_gender_by_division(df),
        'Location Analysis': create_location_analysis(df),
        'Percentile Overall': create_percentile_analysis(df),
        'Percentile by Division': create_percentile_by_division(df),
        'Percentile by Level': create_percentile_by_level(df),
        'Comp Breakdown': create_comp_breakdown(df),
        'Comp by Division': create_comp_breakdown_by_division(df),
        'Tenure Analysis': create_tenure_analysis(df),
        'Raw Data (Cleaned)': df,
    }

    # Write to Excel with multiple sheets
    print(f"Writing dashboard to {output_file}...")
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        for sheet_name, data in analyses.items():
            if len(data) > 0:
                data.to_excel(writer, sheet_name=sheet_name[:31], index=False)  # Sheet names max 31 chars
                print(f"  - Created sheet: {sheet_name}")

    print(f"\nDashboard generated successfully: {output_file}")
    print("\nSheets included:")
    for sheet_name in analyses.keys():
        print(f"  - {sheet_name}")

    return analyses


if __name__ == "__main__":
    input_file = "Claude comp data.xlsx"
    output_file = "Compensation_Dashboard.xlsx"

    generate_dashboard(input_file, output_file)
