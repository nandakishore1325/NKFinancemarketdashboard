"""
Interactive Compensation Analysis Dashboard
Built with Streamlit for visual exploration of compensation data
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import numpy as np
from datetime import datetime

# Page configuration
st.set_page_config(
    page_title="Compensation Analytics Dashboard",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for better styling
st.markdown("""
<style>
    .metric-card {
        background-color: #f0f2f6;
        border-radius: 10px;
        padding: 20px;
        margin: 10px 0;
    }
    .big-font {
        font-size: 24px !important;
        font-weight: bold;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 24px;
    }
    .stTabs [data-baseweb="tab"] {
        height: 50px;
        padding-left: 20px;
        padding-right: 20px;
    }
</style>
""", unsafe_allow_html=True)


@st.cache_data
def load_data():
    """Load and clean the compensation data"""
    df = pd.read_excel('Claude comp data.xlsx', sheet_name='Sheet1')

    # Skip the header description row
    df = df.iloc[1:].reset_index(drop=True)

    # Rename columns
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
    cols_to_keep = [c for c in column_mapping.values() if c in df.columns]
    df = df[cols_to_keep]

    # Convert numeric columns
    numeric_cols = ['BasicSalary', 'CashIncentiveEligibility', 'TargetCashIncentive',
                    'Retirals', 'Gratuity', 'HRA', 'Insurance', 'OtherAllowances', 'TFP', 'TCC']

    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')

    # Convert to lakhs for display
    for col in numeric_cols:
        if col in df.columns:
            df[f'{col}_Lakhs'] = df[col] / 100000

    # Convert date and calculate tenure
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


def format_inr(value):
    """Format number as INR with lakhs/crores"""
    if pd.isna(value):
        return "N/A"
    if value >= 10000000:
        return f"₹{value/10000000:.2f} Cr"
    elif value >= 100000:
        return f"₹{value/100000:.2f} L"
    else:
        return f"₹{value:,.0f}"


def create_kpi_metrics(df_filtered):
    """Create KPI metric cards"""
    col1, col2, col3, col4, col5 = st.columns(5)

    with col1:
        st.metric(
            label="Total Employees",
            value=f"{len(df_filtered):,}",
            delta=f"{len(df_filtered)/len(load_data())*100:.1f}% of total" if len(df_filtered) != len(load_data()) else None
        )

    with col2:
        avg_tcc = df_filtered['TCC'].mean()
        st.metric(
            label="Avg TCC",
            value=format_inr(avg_tcc)
        )

    with col3:
        median_tcc = df_filtered['TCC'].median()
        st.metric(
            label="Median TCC",
            value=format_inr(median_tcc)
        )

    with col4:
        avg_basic = df_filtered['BasicSalary'].mean()
        st.metric(
            label="Avg Basic Salary",
            value=format_inr(avg_basic)
        )

    with col5:
        female_pct = len(df_filtered[df_filtered['Gender'] == 'Female']) / len(df_filtered) * 100 if len(df_filtered) > 0 else 0
        st.metric(
            label="Female %",
            value=f"{female_pct:.1f}%"
        )


def division_analysis(df_filtered):
    """Division-wise analysis charts"""
    st.subheader("Division Analysis")

    col1, col2 = st.columns(2)

    with col1:
        # Headcount by Division
        div_counts = df_filtered['Division'].value_counts().reset_index()
        div_counts.columns = ['Division', 'Headcount']

        fig = px.pie(div_counts, values='Headcount', names='Division',
                     title='Headcount by Division',
                     color_discrete_sequence=px.colors.qualitative.Set2)
        fig.update_traces(textposition='inside', textinfo='percent+label')
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        # Avg TCC by Division
        div_tcc = df_filtered.groupby('Division')['TCC_Lakhs'].mean().reset_index()
        div_tcc.columns = ['Division', 'Avg TCC (Lakhs)']
        div_tcc = div_tcc.sort_values('Avg TCC (Lakhs)', ascending=True)

        fig = px.bar(div_tcc, x='Avg TCC (Lakhs)', y='Division',
                     title='Average TCC by Division (in Lakhs)',
                     orientation='h',
                     color='Avg TCC (Lakhs)',
                     color_continuous_scale='Blues')
        st.plotly_chart(fig, use_container_width=True)

    # Box plot for TCC distribution by Division
    fig = px.box(df_filtered, x='Division', y='TCC_Lakhs',
                 title='TCC Distribution by Division (in Lakhs)',
                 color='Division',
                 color_discrete_sequence=px.colors.qualitative.Set2)
    fig.update_layout(showlegend=False)
    st.plotly_chart(fig, use_container_width=True)


def department_analysis(df_filtered):
    """Department-wise analysis"""
    st.subheader("Department Analysis")

    # Department selector
    selected_division = st.selectbox(
        "Filter by Division",
        options=['All'] + list(df_filtered['Division'].dropna().unique()),
        key='dept_div_filter'
    )

    if selected_division != 'All':
        dept_df = df_filtered[df_filtered['Division'] == selected_division]
    else:
        dept_df = df_filtered

    col1, col2 = st.columns(2)

    with col1:
        # Headcount by Department
        dept_counts = dept_df.groupby('Department').size().reset_index(name='Headcount')
        dept_counts = dept_counts.sort_values('Headcount', ascending=True).tail(15)

        fig = px.bar(dept_counts, x='Headcount', y='Department',
                     title='Headcount by Department (Top 15)',
                     orientation='h',
                     color='Headcount',
                     color_continuous_scale='Viridis')
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        # Avg TCC by Department
        dept_tcc = dept_df.groupby('Department')['TCC_Lakhs'].mean().reset_index()
        dept_tcc.columns = ['Department', 'Avg TCC (Lakhs)']
        dept_tcc = dept_tcc.sort_values('Avg TCC (Lakhs)', ascending=True).tail(15)

        fig = px.bar(dept_tcc, x='Avg TCC (Lakhs)', y='Department',
                     title='Avg TCC by Department (Top 15)',
                     orientation='h',
                     color='Avg TCC (Lakhs)',
                     color_continuous_scale='RdYlGn')
        st.plotly_chart(fig, use_container_width=True)

    # Detailed department table
    with st.expander("View Detailed Department Data"):
        dept_stats = dept_df.groupby('Department').agg({
            'EmpCode': 'count',
            'BasicSalary_Lakhs': ['mean', 'median'],
            'TCC_Lakhs': ['mean', 'median', 'min', 'max']
        }).round(2)
        dept_stats.columns = ['Headcount', 'Avg Basic (L)', 'Median Basic (L)',
                              'Avg TCC (L)', 'Median TCC (L)', 'Min TCC (L)', 'Max TCC (L)']
        dept_stats = dept_stats.sort_values('Avg TCC (L)', ascending=False)
        st.dataframe(dept_stats, use_container_width=True)


def level_analysis(df_filtered):
    """Level/Seniority analysis"""
    st.subheader("Level & Seniority Analysis")

    level_order = ['C-Level/Founder', 'Head/Director', 'Senior Manager', 'Manager',
                   'Lead/Principal', 'Senior IC', 'IC', 'Junior IC', 'Unknown']

    col1, col2 = st.columns(2)

    with col1:
        # Headcount by Level
        level_counts = df_filtered['Level'].value_counts().reset_index()
        level_counts.columns = ['Level', 'Headcount']
        level_counts['Level'] = pd.Categorical(level_counts['Level'], categories=level_order, ordered=True)
        level_counts = level_counts.sort_values('Level')

        fig = px.bar(level_counts, x='Level', y='Headcount',
                     title='Headcount by Level',
                     color='Headcount',
                     color_continuous_scale='Blues')
        fig.update_xaxes(tickangle=45)
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        # Avg TCC by Level
        level_tcc = df_filtered.groupby('Level')['TCC_Lakhs'].mean().reset_index()
        level_tcc.columns = ['Level', 'Avg TCC (Lakhs)']
        level_tcc['Level'] = pd.Categorical(level_tcc['Level'], categories=level_order, ordered=True)
        level_tcc = level_tcc.sort_values('Level')

        fig = px.bar(level_tcc, x='Level', y='Avg TCC (Lakhs)',
                     title='Average TCC by Level (in Lakhs)',
                     color='Avg TCC (Lakhs)',
                     color_continuous_scale='RdYlGn')
        fig.update_xaxes(tickangle=45)
        st.plotly_chart(fig, use_container_width=True)

    # Compensation range by level
    fig = px.box(df_filtered, x='Level', y='TCC_Lakhs',
                 title='TCC Distribution by Level',
                 color='Level',
                 category_orders={'Level': level_order})
    fig.update_layout(showlegend=False)
    fig.update_xaxes(tickangle=45)
    st.plotly_chart(fig, use_container_width=True)


def gender_analysis(df_filtered):
    """Gender pay equity analysis"""
    st.subheader("Gender Pay Equity Analysis")

    col1, col2, col3 = st.columns(3)

    with col1:
        # Gender distribution
        gender_counts = df_filtered['Gender'].value_counts().reset_index()
        gender_counts.columns = ['Gender', 'Count']

        fig = px.pie(gender_counts, values='Count', names='Gender',
                     title='Gender Distribution',
                     color_discrete_map={'Male': '#3498db', 'Female': '#e74c3c'})
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        # Avg TCC by Gender
        gender_tcc = df_filtered.groupby('Gender').agg({
            'TCC_Lakhs': 'mean',
            'BasicSalary_Lakhs': 'mean'
        }).round(2).reset_index()

        fig = px.bar(gender_tcc, x='Gender', y='TCC_Lakhs',
                     title='Average TCC by Gender (Lakhs)',
                     color='Gender',
                     color_discrete_map={'Male': '#3498db', 'Female': '#e74c3c'})
        st.plotly_chart(fig, use_container_width=True)

    with col3:
        # Pay gap metric
        male_tcc = df_filtered[df_filtered['Gender'] == 'Male']['TCC'].mean()
        female_tcc = df_filtered[df_filtered['Gender'] == 'Female']['TCC'].mean()

        if male_tcc and female_tcc:
            pay_gap = ((male_tcc - female_tcc) / male_tcc) * 100
            st.metric(
                label="Gender Pay Gap",
                value=f"{pay_gap:.1f}%",
                help="Percentage difference between male and female average TCC"
            )

            if pay_gap > 0:
                st.warning(f"Males earn {pay_gap:.1f}% more on average")
            else:
                st.success(f"Females earn {abs(pay_gap):.1f}% more on average")

    # Gender by Level analysis
    st.markdown("### Gender Distribution by Level")

    gender_level = df_filtered.groupby(['Level', 'Gender']).size().reset_index(name='Count')

    fig = px.bar(gender_level, x='Level', y='Count', color='Gender',
                 title='Headcount by Level and Gender',
                 barmode='group',
                 color_discrete_map={'Male': '#3498db', 'Female': '#e74c3c'})
    fig.update_xaxes(tickangle=45)
    st.plotly_chart(fig, use_container_width=True)

    # Pay gap by level
    st.markdown("### Pay Gap by Level")

    gender_level_tcc = df_filtered.groupby(['Level', 'Gender'])['TCC_Lakhs'].mean().reset_index()
    gender_pivot = gender_level_tcc.pivot(index='Level', columns='Gender', values='TCC_Lakhs').reset_index()

    if 'Male' in gender_pivot.columns and 'Female' in gender_pivot.columns:
        gender_pivot['Pay_Gap_%'] = ((gender_pivot['Male'] - gender_pivot['Female']) / gender_pivot['Male'] * 100).round(1)
        gender_pivot = gender_pivot.fillna(0)

        fig = px.bar(gender_pivot, x='Level', y='Pay_Gap_%',
                     title='Pay Gap by Level (%)',
                     color='Pay_Gap_%',
                     color_continuous_scale='RdYlGn_r')
        fig.update_xaxes(tickangle=45)
        st.plotly_chart(fig, use_container_width=True)


def location_analysis(df_filtered):
    """Location-wise analysis"""
    st.subheader("Location Analysis")

    col1, col2 = st.columns(2)

    with col1:
        # Headcount by Location
        loc_counts = df_filtered['City'].value_counts().reset_index()
        loc_counts.columns = ['City', 'Headcount']

        fig = px.pie(loc_counts, values='Headcount', names='City',
                     title='Headcount by Location',
                     color_discrete_sequence=px.colors.qualitative.Pastel)
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        # Avg TCC by Location
        loc_tcc = df_filtered.groupby('City')['TCC_Lakhs'].mean().reset_index()
        loc_tcc.columns = ['City', 'Avg TCC (Lakhs)']

        fig = px.bar(loc_tcc, x='City', y='Avg TCC (Lakhs)',
                     title='Average TCC by Location (Lakhs)',
                     color='Avg TCC (Lakhs)',
                     color_continuous_scale='Viridis')
        st.plotly_chart(fig, use_container_width=True)

    # Distribution comparison
    fig = px.box(df_filtered, x='City', y='TCC_Lakhs',
                 title='TCC Distribution by Location',
                 color='City')
    fig.update_layout(showlegend=False)
    st.plotly_chart(fig, use_container_width=True)


def percentile_analysis(df_filtered):
    """Percentile analysis"""
    st.subheader("Percentile Analysis")

    percentiles = [10, 25, 50, 75, 90, 95]

    col1, col2 = st.columns(2)

    with col1:
        # Overall percentiles
        pct_data = {
            'Percentile': [f'P{p}' for p in percentiles],
            'Basic Salary (Lakhs)': [df_filtered['BasicSalary_Lakhs'].quantile(p/100) for p in percentiles],
            'TFP (Lakhs)': [df_filtered['TFP_Lakhs'].quantile(p/100) for p in percentiles],
            'TCC (Lakhs)': [df_filtered['TCC_Lakhs'].quantile(p/100) for p in percentiles]
        }
        pct_df = pd.DataFrame(pct_data).round(2)

        fig = px.bar(pct_df, x='Percentile', y='TCC (Lakhs)',
                     title='TCC Percentiles',
                     color='TCC (Lakhs)',
                     color_continuous_scale='Blues')
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        st.markdown("### Percentile Table")
        st.dataframe(pct_df, use_container_width=True)

    # Percentiles by Division
    st.markdown("### Percentiles by Division")

    division_selector = st.multiselect(
        "Select Divisions to Compare",
        options=list(df_filtered['Division'].dropna().unique()),
        default=list(df_filtered['Division'].dropna().unique())[:3]
    )

    if division_selector:
        pct_by_div = []
        for div in division_selector:
            div_df = df_filtered[df_filtered['Division'] == div]
            for p in [25, 50, 75, 90]:
                pct_by_div.append({
                    'Division': div,
                    'Percentile': f'P{p}',
                    'TCC (Lakhs)': div_df['TCC_Lakhs'].quantile(p/100)
                })

        pct_div_df = pd.DataFrame(pct_by_div)

        fig = px.bar(pct_div_df, x='Percentile', y='TCC (Lakhs)', color='Division',
                     title='TCC Percentiles by Division',
                     barmode='group')
        st.plotly_chart(fig, use_container_width=True)


def comp_breakdown_analysis(df_filtered):
    """Compensation breakdown analysis"""
    st.subheader("Compensation Breakdown")

    # Average breakdown
    components = {
        'Basic Salary': df_filtered['BasicSalary'].mean(),
        'Target Incentive': df_filtered['TargetCashIncentive'].mean(),
        'HRA': df_filtered['HRA'].mean(),
        'Retirals': df_filtered['Retirals'].mean(),
        'Insurance': df_filtered['Insurance'].mean(),
        'Other Allowances': df_filtered['OtherAllowances'].mean()
    }

    breakdown_df = pd.DataFrame({
        'Component': list(components.keys()),
        'Amount': list(components.values())
    })
    breakdown_df['Amount_Lakhs'] = breakdown_df['Amount'] / 100000
    breakdown_df = breakdown_df[breakdown_df['Amount'] > 0]

    col1, col2 = st.columns(2)

    with col1:
        fig = px.pie(breakdown_df, values='Amount_Lakhs', names='Component',
                     title='Average Compensation Breakdown',
                     color_discrete_sequence=px.colors.qualitative.Set3)
        fig.update_traces(textposition='inside', textinfo='percent+label')
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        fig = px.bar(breakdown_df, x='Component', y='Amount_Lakhs',
                     title='Compensation Components (Lakhs)',
                     color='Amount_Lakhs',
                     color_continuous_scale='Viridis')
        fig.update_xaxes(tickangle=45)
        st.plotly_chart(fig, use_container_width=True)

    # Breakdown by Division
    st.markdown("### Compensation Breakdown by Division")

    div_breakdown = df_filtered.groupby('Division').agg({
        'BasicSalary_Lakhs': 'mean',
        'TargetCashIncentive': lambda x: x.mean() / 100000,
        'HRA': lambda x: x.mean() / 100000,
        'OtherAllowances': lambda x: x.mean() / 100000
    }).round(2).reset_index()

    div_breakdown.columns = ['Division', 'Basic Salary', 'Incentive', 'HRA', 'Other']

    fig = px.bar(div_breakdown, x='Division',
                 y=['Basic Salary', 'Incentive', 'HRA', 'Other'],
                 title='Compensation Mix by Division (Lakhs)',
                 barmode='stack')
    st.plotly_chart(fig, use_container_width=True)


def individual_lookup(df_filtered):
    """Individual employee lookup"""
    st.subheader("Individual Employee Analysis")

    # Search/filter options
    col1, col2, col3 = st.columns(3)

    with col1:
        job_titles = ['All'] + sorted(df_filtered['JobTitle'].dropna().unique().tolist())
        selected_title = st.selectbox("Filter by Job Title", job_titles)

    with col2:
        departments = ['All'] + sorted(df_filtered['Department'].dropna().unique().tolist())
        selected_dept = st.selectbox("Filter by Department", departments, key='ind_dept')

    with col3:
        tcc_range = st.slider(
            "TCC Range (Lakhs)",
            min_value=float(df_filtered['TCC_Lakhs'].min()),
            max_value=float(df_filtered['TCC_Lakhs'].max()),
            value=(float(df_filtered['TCC_Lakhs'].min()), float(df_filtered['TCC_Lakhs'].max()))
        )

    # Filter data
    lookup_df = df_filtered.copy()

    if selected_title != 'All':
        lookup_df = lookup_df[lookup_df['JobTitle'] == selected_title]

    if selected_dept != 'All':
        lookup_df = lookup_df[lookup_df['Department'] == selected_dept]

    lookup_df = lookup_df[
        (lookup_df['TCC_Lakhs'] >= tcc_range[0]) &
        (lookup_df['TCC_Lakhs'] <= tcc_range[1])
    ]

    # Display results
    st.markdown(f"**Found {len(lookup_df)} employees**")

    display_cols = ['EmpCode', 'JobTitle', 'Department', 'Division', 'City', 'Gender',
                    'BasicSalary_Lakhs', 'TFP_Lakhs', 'TCC_Lakhs']
    display_cols = [c for c in display_cols if c in lookup_df.columns]

    st.dataframe(
        lookup_df[display_cols].round(2).rename(columns={
            'BasicSalary_Lakhs': 'Basic (L)',
            'TFP_Lakhs': 'TFP (L)',
            'TCC_Lakhs': 'TCC (L)'
        }),
        use_container_width=True,
        height=400
    )


def tenure_analysis(df_filtered):
    """Tenure/Experience analysis"""
    st.subheader("Tenure Analysis")

    if 'YearsOfService' not in df_filtered.columns:
        st.warning("Tenure data not available")
        return

    # Create tenure buckets
    df_tenure = df_filtered.copy()
    bins = [0, 1, 2, 3, 5, 10, 100]
    labels = ['0-1 yrs', '1-2 yrs', '2-3 yrs', '3-5 yrs', '5-10 yrs', '10+ yrs']
    df_tenure['TenureBucket'] = pd.cut(df_tenure['YearsOfService'], bins=bins, labels=labels, right=False)

    col1, col2 = st.columns(2)

    with col1:
        # Headcount by tenure
        tenure_counts = df_tenure['TenureBucket'].value_counts().reset_index()
        tenure_counts.columns = ['Tenure', 'Headcount']

        fig = px.bar(tenure_counts, x='Tenure', y='Headcount',
                     title='Headcount by Tenure',
                     color='Headcount',
                     color_continuous_scale='Blues')
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        # Avg TCC by tenure
        tenure_tcc = df_tenure.groupby('TenureBucket', observed=True)['TCC_Lakhs'].mean().reset_index()
        tenure_tcc.columns = ['Tenure', 'Avg TCC (Lakhs)']

        fig = px.bar(tenure_tcc, x='Tenure', y='Avg TCC (Lakhs)',
                     title='Average TCC by Tenure (Lakhs)',
                     color='Avg TCC (Lakhs)',
                     color_continuous_scale='RdYlGn')
        st.plotly_chart(fig, use_container_width=True)

    # Scatter plot: Tenure vs TCC
    fig = px.scatter(df_tenure, x='YearsOfService', y='TCC_Lakhs',
                     color='Division', size='TCC_Lakhs',
                     title='Tenure vs TCC',
                     labels={'YearsOfService': 'Years of Service', 'TCC_Lakhs': 'TCC (Lakhs)'})
    st.plotly_chart(fig, use_container_width=True)


def main():
    """Main application"""
    st.title("💰 Compensation Analytics Dashboard")
    st.markdown("---")

    # Load data
    try:
        df = load_data()
    except Exception as e:
        st.error(f"Error loading data: {e}")
        st.info("Please ensure 'Claude comp data.xlsx' is in the same directory as this app.")
        return

    # Sidebar filters
    st.sidebar.title("🔍 Filters")

    # Division filter
    divisions = ['All'] + sorted(df['Division'].dropna().unique().tolist())
    selected_divisions = st.sidebar.multiselect(
        "Division",
        options=df['Division'].dropna().unique().tolist(),
        default=df['Division'].dropna().unique().tolist()
    )

    # Department filter
    available_depts = df[df['Division'].isin(selected_divisions)]['Department'].dropna().unique().tolist()
    selected_departments = st.sidebar.multiselect(
        "Department",
        options=sorted(available_depts),
        default=[]
    )

    # Level filter
    levels = df['Level'].dropna().unique().tolist()
    selected_levels = st.sidebar.multiselect(
        "Level",
        options=levels,
        default=levels
    )

    # Gender filter
    genders = df['Gender'].dropna().unique().tolist()
    selected_genders = st.sidebar.multiselect(
        "Gender",
        options=genders,
        default=genders
    )

    # Location filter
    locations = df['City'].dropna().unique().tolist()
    selected_locations = st.sidebar.multiselect(
        "Location",
        options=locations,
        default=locations
    )

    # Apply filters
    df_filtered = df[
        (df['Division'].isin(selected_divisions)) &
        (df['Level'].isin(selected_levels)) &
        (df['Gender'].isin(selected_genders)) &
        (df['City'].isin(selected_locations))
    ]

    if selected_departments:
        df_filtered = df_filtered[df_filtered['Department'].isin(selected_departments)]

    # Show filter summary
    st.sidebar.markdown("---")
    st.sidebar.markdown(f"**Showing {len(df_filtered)} of {len(df)} employees**")

    # Reset filters button
    if st.sidebar.button("Reset Filters"):
        st.rerun()

    # KPI Metrics
    create_kpi_metrics(df_filtered)

    st.markdown("---")

    # Main tabs
    tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8, tab9 = st.tabs([
        "📊 Division",
        "🏢 Department",
        "📈 Levels",
        "👥 Gender",
        "📍 Location",
        "📉 Percentiles",
        "💵 Breakdown",
        "⏱️ Tenure",
        "🔎 Lookup"
    ])

    with tab1:
        division_analysis(df_filtered)

    with tab2:
        department_analysis(df_filtered)

    with tab3:
        level_analysis(df_filtered)

    with tab4:
        gender_analysis(df_filtered)

    with tab5:
        location_analysis(df_filtered)

    with tab6:
        percentile_analysis(df_filtered)

    with tab7:
        comp_breakdown_analysis(df_filtered)

    with tab8:
        tenure_analysis(df_filtered)

    with tab9:
        individual_lookup(df_filtered)

    # Footer
    st.markdown("---")
    st.markdown("*Dashboard generated from employee compensation data*")


if __name__ == "__main__":
    main()
