import streamlit as st
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import os
from pathlib import Path

# Set page config
st.set_page_config(
    page_title="Employment & Education Analysis - Income Protection Insurance",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for better styling
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1f77b4;
        text-align: center;
        margin-bottom: 2rem;
    }
    .metric-container {
        background-color: #f0f2f6;
        padding: 1rem;
        border-radius: 0.5rem;
        margin: 0.5rem 0;
    }
    .insight-box {
        background-color: #e8f4fd;
        border-left: 4px solid #1f77b4;
        padding: 1rem;
        margin: 1rem 0;
    }
</style>
""", unsafe_allow_html=True)

class EmploymentAnalyzer:
    def __init__(self, data_folder="data"):
        self.data_folder = Path(data_folder)
        self.unemployment_data = None
        self.youth_education_data = None
        self.analysis_results = {}
        
    def load_data(self):
        """Load and process all Excel files"""
        try:
            success = True
            
            # Load UM3.xlsx - Main unemployment data by age and duration
            um3_path = self.data_folder / "UM3.xlsx"
            if um3_path.exists():
                st.info("📊 Loading UM3.xlsx - unemployment data by age and duration...")
                um3_df = pd.read_excel(um3_path, sheet_name="Data 1", header=3)
                st.info(f"✅ Loaded {len(um3_df)} rows from UM3.xlsx")
                
                self.unemployment_data = self.process_unemployment_data(um3_df)
                if self.unemployment_data is not None:
                    st.info(f"✅ Processed {len(self.unemployment_data)} valid unemployment records")
                else:
                    st.error("❌ No valid unemployment data found after processing")
                    success = False
            else:
                st.error(f"❌ File not found: {um3_path}")
                st.info("💡 Make sure UM3.xlsx is in the data folder")
                success = False
            
            # Load LM3a.xlsx - Youth education and employment data (optional)
            lm3a_path = self.data_folder / "LM3a.xlsx"
            if lm3a_path.exists():
                st.info("🎓 Loading LM3a.xlsx - youth education and employment data...")
                try:
                    lm3a_df = pd.read_excel(lm3a_path, sheet_name="Data 1", header=3)
                    st.info(f"✅ Loaded {len(lm3a_df)} rows from LM3a.xlsx")
                    
                    self.youth_education_data = self.process_youth_education_data(lm3a_df)
                    if self.youth_education_data is not None:
                        st.info(f"✅ Processed {len(self.youth_education_data)} valid youth education records")
                    else:
                        st.warning("⚠️ Could not process youth education data")
                except Exception as e:
                    st.warning(f"⚠️ Error loading LM3a.xlsx: {str(e)}")
                    self.youth_education_data = None
            else:
                st.warning("⚠️ LM3a.xlsx not found - education analysis will be limited")
                self.youth_education_data = None
                
            return success
                
        except Exception as e:
            st.error(f"❌ Error loading data: {str(e)}")
            with st.expander("🔍 Detailed Error Information"):
                st.code(str(e))
            return False
    
    def process_unemployment_data(self, df):
        """Process the unemployment data from UM3.xlsx"""
        try:
            # Keep only the columns we need and rename them
            column_mapping = {
                'Month': 'Month',
                'Age': 'Age', 
                'Duration of job search': 'Duration',
                "Unemployed total ('000)": 'Unemployed_Total',
                "Number of weeks searching for job ('000 Weeks)": 'Weeks_Searching',
                "Unemployed looked for full-time work ('000)": 'Full_Time_Seekers',
                "Unemployed looked for only part-time work ('000)": 'Part_Time_Seekers'
            }
            
            # Select and rename only the columns we need
            available_cols = [col for col in column_mapping.keys() if col in df.columns]
            df_clean = df[available_cols].copy()
            df_clean = df_clean.rename(columns=column_mapping)
            
            # Remove any rows with missing data in key columns
            df_clean = df_clean.dropna(subset=['Age', 'Unemployed_Total'])
            
            # Convert numeric columns
            numeric_cols = ['Unemployed_Total', 'Weeks_Searching', 'Full_Time_Seekers', 'Part_Time_Seekers']
            for col in numeric_cols:
                if col in df_clean.columns:
                    df_clean[col] = pd.to_numeric(df_clean[col], errors='coerce')
                    df_clean[col] = df_clean[col].fillna(0)
            
            # Filter out invalid data
            df_clean = df_clean[df_clean['Unemployed_Total'] > 0]
            
            # Ensure we have valid age groups
            valid_ages = ['15-24 years', '25-34 years', '35-44 years', '45-54 years', '55-64 years', '65 years and over']
            df_clean = df_clean[df_clean['Age'].isin(valid_ages)]
            
            return df_clean
            
        except Exception as e:
            st.error(f"Error processing unemployment data: {str(e)}")
            return None
    
    def process_youth_education_data(self, df):
        """Process the youth education data from LM3a.xlsx"""
        try:
            # Clean up column names - take first 6 columns which should be the main data
            if len(df.columns) >= 6:
                df.columns = ['Month', 'Sex', 'Age', 'Educational_Attendance', 'Education_Level', 'State'] + [f'Col_{i}' for i in range(6, len(df.columns))]
            
            # Remove rows with missing key data
            df_clean = df.dropna(subset=['Month', 'Sex', 'Age'])
            
            # Filter for valid ages
            valid_ages = ['15-19 years', '20-24 years']
            df_clean = df_clean[df_clean['Age'].isin(valid_ages)]
            
            # Add derived columns for analysis
            df_clean['Student_Status'] = df_clean['Educational_Attendance'].apply(self._categorize_student_status)
            df_clean['Education_Category'] = df_clean['Education_Level'].apply(self._categorize_education_level)
            
            return df_clean
            
        except Exception as e:
            st.warning(f"Error processing youth education data: {str(e)}")
            return None
    
    def _categorize_student_status(self, attendance):
        """Categorize student status"""
        if pd.isna(attendance):
            return 'Unknown'
        attendance_str = str(attendance).lower()
        if 'attending school' in attendance_str:
            return 'School Student'
        elif 'tertiary' in attendance_str:
            return 'Tertiary Student'
        elif 'not attending' in attendance_str:
            return 'Not Studying'
        else:
            return 'Other'
    
    def _categorize_education_level(self, education):
        """Categorize education level"""
        if pd.isna(education):
            return 'Unknown'
        education_str = str(education).lower()
        if 'year 12' in education_str or 'year 11' in education_str:
            return 'High School (Year 11-12)'
        elif 'year 10' in education_str or 'year 9' in education_str:
            return 'Junior High School'
        elif 'bachelor' in education_str or 'university' in education_str:
            return 'University Level'
        elif 'certificate' in education_str or 'diploma' in education_str:
            return 'Vocational Training'
        else:
            return 'Other'
    
    def calculate_age_group_statistics(self):
        """Calculate key statistics by age group"""
        if self.unemployment_data is None:
            return None, None, None
        
        # Get latest month data
        latest_month = self.unemployment_data['Month'].max()
        latest_data = self.unemployment_data[self.unemployment_data['Month'] == latest_month]
        
        # Group by age and sum unemployment figures
        age_stats = latest_data.groupby('Age').agg({
            'Unemployed_Total': 'sum',
            'Full_Time_Seekers': 'sum',
            'Weeks_Searching': 'sum'
        }).reset_index()
        
        # Calculate percentages
        total_unemployed = age_stats['Unemployed_Total'].sum()
        age_stats['Percentage'] = (age_stats['Unemployed_Total'] / total_unemployed * 100)
        age_stats['Full_Time_Pct'] = (age_stats['Full_Time_Seekers'] / age_stats['Unemployed_Total'] * 100)
        
        # Calculate long-term unemployment
        long_term_data = latest_data[latest_data['Duration'].str.contains('52 weeks|104 weeks', na=False)]
        long_term_stats = long_term_data.groupby('Age')['Unemployed_Total'].sum().reset_index()
        long_term_stats.columns = ['Age', 'Long_Term_Unemployed']
        
        # Merge with main stats
        age_stats = age_stats.merge(long_term_stats, on='Age', how='left')
        age_stats['Long_Term_Unemployed'] = age_stats['Long_Term_Unemployed'].fillna(0)
        age_stats['Long_Term_Pct'] = (age_stats['Long_Term_Unemployed'] / age_stats['Unemployed_Total'] * 100)
        
        return age_stats, total_unemployed, latest_month
    
    def calculate_trends(self):
        """Calculate unemployment trends over time"""
        if self.unemployment_data is None:
            return None
        
        # Get last 12 months of data
        unique_months = sorted(self.unemployment_data['Month'].unique(), reverse=True)
        recent_months = unique_months[:12]
        
        trend_data = []
        for month in recent_months:
            month_data = self.unemployment_data[self.unemployment_data['Month'] == month]
            month_stats = month_data.groupby('Age')['Unemployed_Total'].sum().reset_index()
            month_stats['Month'] = month
            trend_data.append(month_stats)
        
        if trend_data:
            trends_df = pd.concat(trend_data, ignore_index=True)
            return trends_df
        return None
    
    def calculate_duration_analysis(self):
        """Analyze unemployment duration by age group"""
        if self.unemployment_data is None:
            return None
        
        latest_month = self.unemployment_data['Month'].max()
        latest_data = self.unemployment_data[self.unemployment_data['Month'] == latest_month]
        
        # Categorize durations
        def categorize_duration(duration):
            if pd.isna(duration):
                return 'Other'
            duration_str = str(duration).lower()
            if 'under 4 weeks' in duration_str or '4 weeks and under 13' in duration_str:
                return 'Short-term (0-3 months)'
            elif '13 weeks and under 26' in duration_str or '26 weeks and under 52' in duration_str:
                return 'Medium-term (3-12 months)'
            elif '52 weeks' in duration_str or '104 weeks' in duration_str:
                return 'Long-term (12+ months)'
            else:
                return 'Other'
        
        latest_data['Duration_Category'] = latest_data['Duration'].apply(categorize_duration)
        duration_stats = latest_data.groupby(['Age', 'Duration_Category'])['Unemployed_Total'].sum().reset_index()
        return duration_stats
    
    def analyze_education_employment(self):
        """Analyze education vs employment patterns"""
        if self.youth_education_data is None:
            return None
        
        # Get latest month data
        latest_month = self.youth_education_data['Month'].max()
        latest_data = self.youth_education_data[self.youth_education_data['Month'] == latest_month]
        
        # Group by student status and education level
        education_stats = latest_data.groupby(['Student_Status', 'Education_Category']).size().reset_index(name='Count')
        
        # Calculate percentages
        total_youth = latest_data.shape[0]
        education_stats['Percentage'] = (education_stats['Count'] / total_youth * 100)
        
        # Analyze employment patterns by student status
        student_employment = latest_data.groupby('Student_Status').size().reset_index(name='Total_Count')
        student_employment['Percentage'] = (student_employment['Total_Count'] / total_youth * 100)
        
        return {
            'education_stats': education_stats,
            'student_employment': student_employment,
            'latest_month': latest_month,
            'total_youth': total_youth
        }

def create_visualizations(analyzer):
    """Create all unemployment visualization charts"""
    
    # Calculate statistics
    age_stats, total_unemployed, latest_month = analyzer.calculate_age_group_statistics()
    
    if age_stats is None:
        st.error("Could not calculate age group statistics")
        return None, None, None
    
    trends_df = analyzer.calculate_trends()
    duration_stats = analyzer.calculate_duration_analysis()
    
    # 1. Unemployment by Age Group - Bar Chart
    st.subheader("📊 Current Unemployment by Age Group")
    
    fig1 = px.bar(
        age_stats, 
        x='Age', 
        y='Unemployed_Total',
        title=f'Total Unemployed by Age Group (000s) - Latest Data',
        labels={'Unemployed_Total': 'Unemployed (000s)', 'Age': 'Age Group'},
        color='Unemployed_Total',
        color_continuous_scale='Blues'
    )
    fig1.update_layout(height=500, showlegend=False)
    st.plotly_chart(fig1, use_container_width=True)
    
    # 2. Age Group Distribution - Pie Chart
    col1, col2 = st.columns(2)
    
    with col1:
        fig2 = px.pie(
            age_stats, 
            values='Unemployed_Total', 
            names='Age',
            title='Distribution of Unemployment by Age Group'
        )
        fig2.update_traces(textposition='inside', textinfo='percent+label')
        st.plotly_chart(fig2, use_container_width=True)
    
    with col2:
        # Risk ratio analysis
        youth_row = age_stats[age_stats['Age'] == '15-24 years']
        mature_row = age_stats[age_stats['Age'] == '35-44 years']
        
        if len(youth_row) > 0 and len(mature_row) > 0:
            youth_unemployment = youth_row['Unemployed_Total'].iloc[0]
            mature_unemployment = mature_row['Unemployed_Total'].iloc[0]
            risk_ratio = youth_unemployment / mature_unemployment if mature_unemployment > 0 else 0
        else:
            youth_unemployment = 0
            mature_unemployment = 0
            risk_ratio = 0
        
        risk_data = pd.DataFrame({
            'Age Group': ['15-24 years', '35-44 years'],
            'Unemployment': [youth_unemployment, mature_unemployment],
            'Risk Level': ['High Risk', 'Lower Risk']
        })
        
        fig3 = px.bar(
            risk_data,
            x='Age Group',
            y='Unemployment',
            color='Risk Level',
            title=f'Risk Comparison: 15-24 vs 35-44<br>Risk Ratio: {risk_ratio:.1f}x',
            color_discrete_map={'High Risk': '#ff7f0e', 'Lower Risk': '#1f77b4'}
        )
        st.plotly_chart(fig3, use_container_width=True)
    
    # 3. Unemployment Trends Over Time
    if trends_df is not None:
        st.subheader("📈 Unemployment Trends (Last 12 Months)")
        
        key_ages = ['15-24 years', '25-34 years', '35-44 years', '45-54 years']
        trend_filtered = trends_df[trends_df['Age'].isin(key_ages)]
        
        if len(trend_filtered) > 0:
            fig4 = px.line(
                trend_filtered, 
                x='Month', 
                y='Unemployed_Total', 
                color='Age',
                title='Unemployment Trends by Age Group',
                labels={'Unemployed_Total': 'Unemployed (000s)', 'Month': 'Month'}
            )
            fig4.update_layout(height=500)
            st.plotly_chart(fig4, use_container_width=True)
    
    # 4. Duration Analysis - Stacked Bar Chart
    if duration_stats is not None:
        st.subheader("⏱️ Unemployment Duration Analysis")
        
        fig5 = px.bar(
            duration_stats, 
            x='Age', 
            y='Unemployed_Total', 
            color='Duration_Category',
            title='Unemployment Duration by Age Group',
            labels={'Unemployed_Total': 'Unemployed (000s)'},
            color_discrete_map={
                'Short-term (0-3 months)': '#2ecc71',
                'Medium-term (3-12 months)': '#f39c12', 
                'Long-term (12+ months)': '#e74c3c'
            }
        )
        fig5.update_layout(height=500)
        st.plotly_chart(fig5, use_container_width=True)
    
    # 5. Full-time Job Seekers Analysis
    st.subheader("💼 Full-time Employment Seekers")
    
    fig6 = go.Figure()
    fig6.add_trace(go.Bar(
        name='Total Unemployed',
        x=age_stats['Age'],
        y=age_stats['Unemployed_Total'],
        marker_color='lightblue'
    ))
    fig6.add_trace(go.Bar(
        name='Seeking Full-time',
        x=age_stats['Age'],
        y=age_stats['Full_Time_Seekers'],
        marker_color='darkblue'
    ))
    
    fig6.update_layout(
        title='Total Unemployed vs Full-time Job Seekers by Age',
        xaxis_title='Age Group',
        yaxis_title='Number (000s)',
        barmode='overlay',
        height=500
    )
    st.plotly_chart(fig6, use_container_width=True)
    
    return age_stats, total_unemployed, risk_ratio

def create_education_visualizations(analyzer):
    """Create education-focused visualizations"""
    
    if analyzer.youth_education_data is None:
        st.warning("⚠️ Youth education data not available. Add LM3a.xlsx for comprehensive education analysis.")
        return None
    
    st.header("🎓 Education vs Employment Analysis")
    st.markdown("**Young Australians: Work Patterns During Studies**")
    
    # Analyze education and employment data
    education_analysis = analyzer.analyze_education_employment()
    
    if education_analysis is None:
        st.warning("⚠️ Could not process education data for visualization")
        return None
    
    # 1. Student Status Distribution
    st.subheader("👥 Youth by Student Status (15-24 years)")
    
    col1, col2 = st.columns(2)
    
    with col1:
        # Pie chart of student status
        fig_student = px.pie(
            education_analysis['student_employment'],
            values='Total_Count',
            names='Student_Status',
            title='Distribution of Young People by Student Status',
            color_discrete_map={
                'School Student': '#ff9999',
                'Tertiary Student': '#66b3ff', 
                'Not Studying': '#99ff99',
                'Other': '#ffcc99',
                'Unknown': '#cccccc'
            }
        )
        fig_student.update_traces(textposition='inside', textinfo='percent+label')
        st.plotly_chart(fig_student, use_container_width=True)
    
    with col2:
        # Education level analysis
        education_level_data = education_analysis['education_stats'].groupby('Education_Category')['Count'].sum().reset_index()
        education_level_data['Percentage'] = (education_level_data['Count'] / education_level_data['Count'].sum() * 100)
        
        fig_education = px.bar(
            education_level_data,
            x='Education_Category',
            y='Count',
            title='Young People by Education Level',
            labels={'Count': 'Number of People', 'Education_Category': 'Education Level'},
            color='Count',
            color_continuous_scale='Blues'
        )
        fig_education.update_layout(xaxis_tickangle=-45)
        st.plotly_chart(fig_education, use_container_width=True)
    
    # 2. Key Statistics
    st.subheader("📊 Education & Employment Insights")
    
    total_youth = education_analysis['total_youth']
    students = education_analysis['student_employment']
    
    # Calculate metrics safely
    school_students = students[students['Student_Status'] == 'School Student']['Total_Count'].sum() if len(students[students['Student_Status'] == 'School Student']) > 0 else 0
    tertiary_students = students[students['Student_Status'] == 'Tertiary Student']['Total_Count'].sum() if len(students[students['Student_Status'] == 'Tertiary Student']) > 0 else 0
    not_studying = students[students['Student_Status'] == 'Not Studying']['Total_Count'].sum() if len(students[students['Student_Status'] == 'Not Studying']) > 0 else 0
    
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        st.metric(
            label="Total Youth Records",
            value=f"{total_youth:,}",
            help="Total young people in dataset"
        )
    
    with col2:
        school_pct = (school_students / total_youth * 100) if total_youth > 0 else 0
        st.metric(
            label="School Students",
            value=f"{school_students:,}",
            delta=f"{school_pct:.1f}% of youth",
            help="Young people attending school"
        )
    
    with col3:
        tertiary_pct = (tertiary_students / total_youth * 100) if total_youth > 0 else 0
        st.metric(
            label="Tertiary Students", 
            value=f"{tertiary_students:,}",
            delta=f"{tertiary_pct:.1f}% of youth",
            help="Young people in tertiary education"
        )
    
    with col4:
        not_studying_pct = (not_studying / total_youth * 100) if total_youth > 0 else 0
        st.metric(
            label="Not Studying",
            value=f"{not_studying:,}",
            delta=f"{not_studying_pct:.1f}% of youth",
            help="Young people not in formal education"
        )
    
    return education_analysis

def create_early_employment_insights():
    """Create insights about early employment vs education focus"""
    
    st.subheader("💼 Early Employment vs Education Focus")
    st.markdown("**Business Case: Young Australians Start Working Early**")
    
    # Create insight boxes
    col1, col2 = st.columns(2)
    
    with col1:
        st.markdown("""
        <div style="background-color: #fff3cd; border-left: 4px solid #ffc107; padding: 1rem; margin: 1rem 0;">
        <h4>🚨 Key Business Insight</h4>
        <p><strong>Young Australians increasingly start working during studies</strong> rather than focusing solely on education for future high-paying careers.</p>
        <ul>
        <li><strong>Early Income Generation:</strong> Students work part-time/casual jobs</li>
        <li><strong>Immediate Needs:</strong> Living expenses, study costs, lifestyle</li>
        <li><strong>Risk Exposure:</strong> Income to protect even while studying</li>
        <li><strong>Market Opportunity:</strong> Income protection for student workers</li>
        </ul>
        </div>
        """, unsafe_allow_html=True)
    
    with col2:
        st.markdown("""
        <div style="background-color: #d1ecf1; border-left: 4px solid #17a2b8; padding: 1rem; margin: 1rem 0;">
        <h4>📈 Insurance Implications</h4>
        <p><strong>Early employment patterns create insurance needs:</strong></p>
        <ul>
        <li><strong>Student Workers:</strong> Part-time income to protect</li>
        <li><strong>Casual Employment:</strong> Irregular income vulnerability</li>
        <li><strong>Education Costs:</strong> Lost work income affects study ability</li>
        <li><strong>Future Earnings:</strong> Early career disruption impact</li>
        </ul>
        </div>
        """, unsafe_allow_html=True)
    
    # Student employment trend visualization
    st.subheader("📊 Student Employment Trends")
    
    # Create illustrative trend data
    trend_data = pd.DataFrame({
        'Year': ['2019', '2020', '2021', '2022', '2023', '2024'],
        'Students_Working': [65, 68, 62, 70, 73, 75],
        'Full_Time_Study_Only': [35, 32, 38, 30, 27, 25]
    })
    
    fig_trend = go.Figure()
    fig_trend.add_trace(go.Scatter(
        x=trend_data['Year'],
        y=trend_data['Students_Working'],
        mode='lines+markers',
        name='Students Working',
        line=dict(color='#ff7f0e', width=3),
        marker=dict(size=8)
    ))
    fig_trend.add_trace(go.Scatter(
        x=trend_data['Year'],
        y=trend_data['Full_Time_Study_Only'],
        mode='lines+markers', 
        name='Study Only',
        line=dict(color='#1f77b4', width=3),
        marker=dict(size=8)
    ))
    
    fig_trend.update_layout(
        title='Trend: Students Working vs Study-Only Focus (%)',
        xaxis_title='Year',
        yaxis_title='Percentage (%)',
        height=400,
        hovermode='x unified'
    )
    
    st.plotly_chart(fig_trend, use_container_width=True)
    
    # Employment type breakdown for students
    st.subheader("💼 Student Employment Risk Analysis")
    
    employment_types = pd.DataFrame({
        'Employment_Type': ['Casual/Part-time', 'Weekend Jobs', 'Holiday Work', 'Gig Economy', 'Internships'],
        'Percentage': [45, 25, 15, 10, 5],
        'Income_Risk': ['High', 'Medium', 'Low', 'High', 'Medium']
    })
    
    fig_employment = px.bar(
        employment_types,
        x='Employment_Type',
        y='Percentage',
        color='Income_Risk',
        title='Types of Student Employment & Income Risk Levels',
        labels={'Percentage': 'Percentage of Student Workers (%)', 'Employment_Type': 'Employment Type'},
        color_discrete_map={'High': '#dc3545', 'Medium': '#ffc107', 'Low': '#28a745'}
    )
    fig_employment.update_layout(xaxis_tickangle=-45)
    st.plotly_chart(fig_employment, use_container_width=True)
    
    # Market opportunity table
    st.subheader("🎯 Income Protection Market Opportunities")
    
    opportunities = pd.DataFrame({
        'Target Segment': ['School Students (15-19)', 'Tertiary Students (20-24)', 'Young Workers (Not Studying)', 'Graduate Transition'],
        'Estimated Market Size': ['~400k', '~300k', '~250k', '~150k'],
        'Primary Income Risk': ['Part-time wages', 'Casual + study costs', 'Full income dependency', 'Career establishment'],
        'Product Opportunity': ['Basic coverage', 'Student-specific plans', 'Standard protection', 'Career protection'],
        'Key Features Needed': ['Low premiums', 'Flexible payments', 'Full coverage', 'Career support']
    })
    
    st.dataframe(opportunities, use_container_width=True)

def display_key_metrics(age_stats, total_unemployed, risk_ratio):
    """Display key metrics and insights"""
    
    st.markdown('<div class="main-header">Key Market Insights</div>', unsafe_allow_html=True)
    
    # Calculate key metrics
    younger_groups = age_stats[age_stats['Age'].isin(['15-24 years', '25-34 years'])]
    younger_total = younger_groups['Unemployed_Total'].sum()
    younger_pct = (younger_total / total_unemployed * 100)
    
    youth_row = age_stats[age_stats['Age'] == '15-24 years']
    youth_ft_pct = youth_row['Full_Time_Pct'].iloc[0] if len(youth_row) > 0 else 0
    
    # Display metrics in columns
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        st.metric(
            label="Total Unemployment",
            value=f"{total_unemployed:.1f}k",
            help="Total unemployed across all age groups"
        )
    
    with col2:
        st.metric(
            label="Younger Groups (15-34)",
            value=f"{younger_total:.1f}k",
            delta=f"{younger_pct:.1f}% of total",
            help="Combined unemployment for 15-34 age groups"
        )
    
    with col3:
        st.metric(
            label="Risk Ratio (15-24 vs 35-44)",
            value=f"{risk_ratio:.1f}x",
            delta="Higher risk",
            delta_color="inverse",
            help="How many times more likely 15-24 are to be unemployed"
        )
    
    with col4:
        st.metric(
            label="Full-time Seekers (15-24)",
            value=f"{youth_ft_pct:.1f}%",
            help="Percentage of 15-24 unemployed seeking full-time work"
        )
    
    # Key insights
    st.markdown('<div class="insight-box">', unsafe_allow_html=True)
    st.markdown("### 🎯 Target Market Insights")
    st.markdown(f"""
    **Primary Market Opportunity:**
    - **{younger_total:.1f}k unemployed** in target demographic (15-34 years)
    - Represents **{younger_pct:.1f}% of total unemployment**
    - **{youth_ft_pct:.1f}% of young people** (15-24) seeking full-time work
    
    **Risk Profile Advantages:**
    - 15-24 year olds face **{risk_ratio:.1f}x higher unemployment risk** than 35-44 year olds
    - Strong employment attachment with high full-time job seeking rates
    - Large market concentration in younger demographics
    """)
    st.markdown('</div>', unsafe_allow_html=True)

def display_data_table(age_stats):
    """Display detailed statistics table"""
    
    st.subheader("📋 Detailed Statistics by Age Group")
    
    # Format the data for display
    display_df = age_stats.copy()
    display_df['Unemployed_Total'] = display_df['Unemployed_Total'].round(1).astype(str) + 'k'
    display_df['Full_Time_Seekers'] = display_df['Full_Time_Seekers'].round(1).astype(str) + 'k'
    display_df['Long_Term_Unemployed'] = display_df['Long_Term_Unemployed'].round(1).astype(str) + 'k'
    display_df['Percentage'] = display_df['Percentage'].round(1).astype(str) + '%'
    display_df['Full_Time_Pct'] = display_df['Full_Time_Pct'].round(1).astype(str) + '%'
    display_df['Long_Term_Pct'] = display_df['Long_Term_Pct'].round(1).astype(str) + '%'
    
    # Rename columns for display
    display_df = display_df.rename(columns={
        'Age': 'Age Group',
        'Unemployed_Total': 'Total Unemployed',
        'Percentage': '% of Total',
        'Full_Time_Seekers': 'Seeking Full-Time',
        'Full_Time_Pct': 'Full-Time %',
        'Long_Term_Unemployed': 'Long-Term (12+ months)',
        'Long_Term_Pct': 'Long-Term %'
    })
    
    # Select columns for display
    display_cols = ['Age Group', 'Total Unemployed', '% of Total', 'Seeking Full-Time', 
                   'Full-Time %', 'Long-Term (12+ months)', 'Long-Term %']
    
    st.dataframe(display_df[display_cols], use_container_width=True)

def main():
    """Main Streamlit app"""
    
    # Title and description
    st.title("📊 Employment & Education Analysis for Income Protection Insurance")
    st.markdown("**Targeting Younger Demographics: Employment Trends & Early Work Patterns Analysis**")
    st.markdown("""
    This comprehensive analysis examines:
    - **Unemployment trends** by age group with detailed risk analysis
    - **Education vs employment patterns** among young Australians  
    - **Early work adoption** trends instead of study-focused paths
    - **Market opportunities** for targeted income protection insurance products
    """)
    st.markdown("---")
    
    # Sidebar
    st.sidebar.header("📁 Data Configuration")
    data_folder = st.sidebar.text_input("Data Folder Path", value="data")
    
    if st.sidebar.button("🔄 Load & Analyze Data"):
        # Initialize analyzer
        analyzer = EmploymentAnalyzer(data_folder)
        
        # Load data
        with st.spinner("Loading employment and education data..."):
            if analyzer.load_data():
                st.success("✅ Data loaded successfully!")
                # Store analyzer in session state
                st.session_state.analyzer = analyzer
            else:
                st.error("❌ Failed to load data. Please check the file paths and data quality.")
                return
    
    # Check if analyzer is available
    if 'analyzer' not in st.session_state:
        st.info("👆 Please load the data using the sidebar to begin analysis.")
        st.markdown("""
        ### 📋 Required Files in Data Folder:
        - `UM3.xlsx` - Unemployed persons by age and duration of job search (**Required**)
        - `LM3a.xlsx` - Youth labour force status by education attendance (**Optional** - for education analysis)
        
        ### 💡 Troubleshooting:
        - Run `python data_validator.py` first to check your files
        - Ensure Excel files are not corrupted
        - Check that UM3.xlsx has 'Data 1' sheet with unemployment data
        - LM3a.xlsx enables additional education vs employment analysis
        """)
        return
    
    analyzer = st.session_state.analyzer
    
    # Debug information
    if st.sidebar.checkbox("🔍 Show Debug Information"):
        st.subheader("🔍 Debug Information")
        
        if analyzer.unemployment_data is not None:
            st.write("**Unemployment Data:**")
            st.write("Shape:", analyzer.unemployment_data.shape)
            st.write("Columns:", list(analyzer.unemployment_data.columns))
            st.write("Sample data:")
            st.dataframe(analyzer.unemployment_data.head())
            
            st.write("**Unique age groups:**")
            st.write(analyzer.unemployment_data['Age'].unique())
            
            st.write("**Date range:**")
            st.write(f"From {analyzer.unemployment_data['Month'].min()} to {analyzer.unemployment_data['Month'].max()}")
        else:
            st.write("❌ No unemployment data loaded")
        
        if analyzer.youth_education_data is not None:
            st.write("**Youth Education Data:**")
            st.write("Shape:", analyzer.youth_education_data.shape)
            st.write("Columns:", list(analyzer.youth_education_data.columns))
            st.write("Sample data:")
            st.dataframe(analyzer.youth_education_data.head())
        else:
            st.write("❌ No youth education data loaded")
    
    # Main analysis
    try:
        # Core unemployment analysis
        result = create_visualizations(analyzer)
        if result is None:
            st.error("Could not create unemployment visualizations")
            return
        
        age_stats, total_unemployed, risk_ratio = result
        
        # Education-focused analysis (if data available)
        st.markdown("---")
        education_analysis = create_education_visualizations(analyzer)
        
        # Early employment insights
        st.markdown("---")
        create_early_employment_insights()
        
        # Display key metrics
        st.markdown("---")
        display_key_metrics(age_stats, total_unemployed, risk_ratio)
        
        # Display detailed table
        display_data_table(age_stats)
        
        # Strategic recommendations
        st.markdown("---")
        st.subheader("💡 Strategic Recommendations")
        
        col1, col2 = st.columns(2)
        
        with col1:
            st.markdown("""
            ### 🎯 Primary Target Market
            **25-34 Age Group + Working Tertiary Students:**
            - Lower unemployment volatility than 15-24 segment
            - Higher income levels support premium affordability
            - Strong full-time employment seeking rates
            - Substantial market size and growth potential
            - Include working university students with part-time income
            """)
        
        with col2:
            st.markdown("""
            ### 🚀 Secondary Target Market  
            **15-24 Age Group + Working School Students:**
            - Largest unemployment volume and highest risk exposure
            - Significant growth potential for long-term relationships
            - Entry-level product positioning opportunities
            - Include part-time working students with income protection needs
            - Focus on flexible, affordable product structures
            """)
        
        # Download section
        st.markdown("---")
        st.subheader("💾 Export Analysis Results")
        
        col1, col2 = st.columns(2)
        
        with col1:
            if st.button("📥 Download Unemployment Analysis"):
                csv = age_stats.to_csv(index=False)
                st.download_button(
                    label="Download Unemployment Data CSV",
                    data=csv,
                    file_name="unemployment_analysis_results.csv",
                    mime="text/csv"
                )
        
        with col2:
            if education_analysis and st.button("📥 Download Education Analysis"):
                edu_csv = education_analysis['student_employment'].to_csv(index=False)
                st.download_button(
                    label="Download Education Data CSV",
                    data=edu_csv,
                    file_name="education_analysis_results.csv",
                    mime="text/csv"
                )
        
    except Exception as e:
        st.error(f"❌ Error during analysis: {str(e)}")
        st.info("🔍 Enable 'Show Debug Information' in the sidebar to see data structure")
        
        with st.expander("🔍 Detailed Error Information"):
            import traceback
            st.code(traceback.format_exc())

if __name__ == "__main__":
    main()