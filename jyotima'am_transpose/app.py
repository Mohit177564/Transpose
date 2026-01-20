#!/usr/bin/env python3
"""
Streamlit UI for Bank and Aging Automation
Combines Part A (Bank Statement Processing) and Part B (Aging Data Processing)
Beautiful and functional design with animations and better UX
"""

import streamlit as st
import os
import tempfile
import shutil
from datetime import datetime, date
import pandas as pd
import time
from PIL import Image
import io
import base64

# Import automation modules
from bank_automation import process_master_file, parse_umpqua_checking_pdf, parse_umpqua_investment_pdf, parse_us_bank_pdf, parse_1st_security_pdf, parse_jp_morgan_pdf
from aging_automation import process_aging_files, AGING_TO_WORKSHEET_MAP

# Page configuration
st.set_page_config(
    page_title="AP Automation Tool",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS for beautiful design
st.markdown("""
<style>
    /* Main styles */
    .main-header {
        font-size: 3rem;
        font-weight: bold;
        color: #000000;
        text-align: center;
        margin-bottom: 2rem;
        animation: fadeIn 1s ease-in;
    }
    
    .section-header {
        font-size: 1.8rem;
        font-weight: bold;
        color: #1a1a2e;
        border-bottom: 3px solid transparent;
        border-image: linear-gradient(90deg, #667eea, #764ba2, #f093fb) 1;
        padding-bottom: 0.5rem;
        margin-top: 2rem;
        margin-bottom: 1.5rem;
        animation: slideIn 0.5s ease-out;
        position: relative;
    }
    
    .section-header::after {
        content: '';
        position: absolute;
        bottom: -3px;
        left: 0;
        right: 0;
        height: 3px;
        background: linear-gradient(90deg, #667eea, #764ba2, #f093fb);
        border-radius: 2px;
    }
    
    /* Card styles */
    .card {
        background: linear-gradient(135deg, #ffffff 0%, #f8f9fa 100%);
        border-radius: 20px;
        padding: 2rem;
        box-shadow: 0 10px 30px rgba(0, 0, 0, 0.1);
        margin: 1.5rem 0;
        transition: all 0.3s ease;
        border: 1px solid rgba(102, 126, 234, 0.1);
        position: relative;
        overflow: hidden;
    }
    
    .card::before {
        content: '';
        position: absolute;
        top: 0;
        left: 0;
        right: 0;
        height: 4px;
        background: linear-gradient(90deg, #667eea, #764ba2, #f093fb);
        opacity: 0;
        transition: opacity 0.3s ease;
    }
    
    .card:hover {
        transform: translateY(-8px);
        box-shadow: 0 20px 40px rgba(102, 126, 234, 0.2);
        border-color: rgba(102, 126, 234, 0.3);
    }
    
    .card:hover::before {
        opacity: 1;
    }
    
    /* Success box */
    .success-box {
        background: linear-gradient(135deg, #56ab2f 0%, #a8e063 100%);
        color: white;
        border-radius: 20px;
        padding: 2rem;
        margin: 1.5rem 0;
        animation: slideIn 0.5s ease-out;
        box-shadow: 0 10px 30px rgba(86, 171, 47, 0.3);
        position: relative;
        overflow: hidden;
    }
    
    .success-box::before {
        content: '';
        position: absolute;
        top: -50%;
        left: -50%;
        width: 200%;
        height: 200%;
        background: linear-gradient(45deg, transparent, rgba(255, 255, 255, 0.1), transparent);
        animation: shimmer 2s infinite;
    }
    
    @keyframes shimmer {
        0% { transform: translateX(-100%) translateY(-100%) rotate(45deg); }
        100% { transform: translateX(100%) translateY(100%) rotate(45deg); }
    }
    
    /* Warning box */
    .warning-box {
        background: linear-gradient(135deg, #ff6b6b 0%, #feca57 100%);
        color: white;
        border-radius: 20px;
        padding: 2rem;
        margin: 1.5rem 0;
        animation: slideIn 0.5s ease-out;
        box-shadow: 0 10px 30px rgba(255, 107, 107, 0.3);
    }
    
    /* Info box */
    .info-box {
        background: linear-gradient(135deg, #4834d4 0%, #686de0 100%);
        color: white;
        border-radius: 20px;
        padding: 2rem;
        margin: 1.5rem 0;
        animation: slideIn 0.5s ease-out;
        box-shadow: 0 10px 30px rgba(72, 52, 212, 0.3);
    }
    
    /* Upload area */
    .upload-area {
        border: 2px dashed #667eea;
        border-radius: 20px;
        padding: 2.5rem;
        text-align: center;
        background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%);
        transition: all 0.3s ease;
        position: relative;
        overflow: hidden;
    }
    
    .upload-area::before {
        content: '';
        position: absolute;
        top: 0;
        left: 0;
        right: 0;
        bottom: 0;
        background: linear-gradient(135deg, rgba(102, 126, 234, 0.05) 0%, rgba(118, 75, 162, 0.05) 100%);
        opacity: 0;
        transition: opacity 0.3s ease;
    }
    
    .upload-area:hover {
        border-color: #764ba2;
        background: linear-gradient(135deg, #fff5f5 0%, #ffe0e0 100%);
        transform: scale(1.02);
    }
    
    .upload-area:hover::before {
        opacity: 1;
    }
    
    /* Metric cards */
    .metric-card {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        color: white;
        border-radius: 20px;
        padding: 2rem;
        text-align: center;
        box-shadow: 0 15px 35px rgba(102, 126, 234, 0.4);
        transition: all 0.3s ease;
        position: relative;
        overflow: hidden;
    }
    
    .metric-card::before {
        content: '';
        position: absolute;
        top: -50%;
        left: -50%;
        width: 200%;
        height: 200%;
        background: linear-gradient(45deg, transparent, rgba(255, 255, 255, 0.1), transparent);
        animation: shimmer 3s infinite;
    }
    
    .metric-card:hover {
        transform: scale(1.08) translateY(-5px);
        box-shadow: 0 20px 40px rgba(102, 126, 234, 0.5);
    }
    
    /* Button styles */
    .stButton > button {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 50%, #f093fb 100%);
        color: white !important;
        border: none;
        border-radius: 15px;
        padding: 1rem 2.5rem;
        font-weight: bold;
        font-size: 1.1rem;
        transition: all 0.3s ease;
        box-shadow: 0 5px 15px rgba(102, 126, 234, 0.3);
        position: relative;
        overflow: hidden;
    }
    
    .stButton > button p {
        color: white !important;
    }
    
    .stButton > button::before {
        content: '';
        position: absolute;
        top: 0;
        left: -100%;
        width: 100%;
        height: 100%;
        background: linear-gradient(90deg, transparent, rgba(255, 255, 255, 0.2), transparent);
        transition: left 0.5s ease;
    }
    
    .stButton > button:hover {
        transform: translateY(-3px);
        box-shadow: 0 10px 25px rgba(102, 126, 234, 0.4);
    }
    
    .stButton > button:hover::before {
        left: 100%;
    }
    
    /* Tab styles */
    .stTabs [data-baseweb="tab-list"] {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 50%, #f093fb 100%);
        border-radius: 20px;
        padding: 0.75rem;
        box-shadow: 0 10px 30px rgba(102, 126, 234, 0.3);
    }
    
    .stTabs [data-baseweb="tab"] {
        color: white;
        border-radius: 15px;
        padding: 1rem 2rem;
        font-weight: bold;
        transition: all 0.3s ease;
        background: rgba(255, 255, 255, 0.1);
        backdrop-filter: blur(10px);
    }
    
    .stTabs [data-baseweb="tab"]:hover {
        background: rgba(255, 255, 255, 0.2);
        transform: translateY(-2px);
    }
    
    /* Animations */
    @keyframes fadeIn {
        from { opacity: 0; transform: translateY(30px); }
        to { opacity: 1; transform: translateY(0); }
    }
    
    @keyframes slideIn {
        from { opacity: 0; transform: translateX(-30px); }
        to { opacity: 1; transform: translateX(0); }
    }
    
    /* Sidebar styles */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #1a1a2e 0%, #16213e 50%, #0f3460 100%);
        box-shadow: 5px 0 20px rgba(0, 0, 0, 0.3);
    }
    
    [data-testid="stSidebar"] * {
        color: white !important;
    }
    
    [data-testid="stSidebar"] .stButton > button {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        color: white !important;
        width: 100%;
        margin: 0.5rem 0;
    }
    
    [data-testid="stSidebar"] .stButton > button:hover {
        background: linear-gradient(135deg, #764ba2 0%, #f093fb 100%);
        transform: translateX(5px);
    }
    
    [data-testid="stSidebar"] h1, 
    [data-testid="stSidebar"] h2, 
    [data-testid="stSidebar"] h3 {
        color: white !important;
    }
    
    [data-testid="stSidebar"] .element-container {
        color: white !important;
    }
    
    /* Progress bar */
    .stProgress > div > div > div > div {
        background: linear-gradient(90deg, #667eea, #764ba2, #f093fb);
        box-shadow: 0 2px 10px rgba(102, 126, 234, 0.3);
    }
    
    /* File uploader */
    .stFileUploader {
        background: linear-gradient(135deg, #ffffff 0%, #f8f9fa 100%);
        border-radius: 20px;
        padding: 1.5rem;
        border: 2px solid rgba(102, 126, 234, 0.1);
        transition: all 0.3s ease;
    }
    
    .stFileUploader:hover {
        border-color: rgba(102, 126, 234, 0.3);
        box-shadow: 0 5px 15px rgba(102, 126, 234, 0.1);
    }
    
    /* Date picker */
    .stDateInput > div > div {
        background: white;
        border-radius: 15px;
        border: 2px solid rgba(102, 126, 234, 0.1);
        transition: all 0.3s ease;
    }
    
    .stDateInput > div > div:hover {
        border-color: rgba(102, 126, 234, 0.3);
        box-shadow: 0 5px 15px rgba(102, 126, 234, 0.1);
    }
    
    /* Expander */
    .streamlit-expanderHeader {
        background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
        color: white;
        border-radius: 15px;
        font-weight: bold;
        transition: all 0.3s ease;
    }
    
    .streamlit-expanderHeader:hover {
        transform: translateX(5px);
        box-shadow: 0 5px 15px rgba(102, 126, 234, 0.3);
    }
    
    /* Dataframe */
    .stDataFrame {
        border-radius: 20px;
        overflow: hidden;
        box-shadow: 0 10px 30px rgba(0, 0, 0, 0.1);
        border: 1px solid rgba(102, 126, 234, 0.1);
    }
    
    /* Selectbox */
    .stSelectbox > div > div {
        background: white;
        border-radius: 15px;
        border: 2px solid rgba(102, 126, 234, 0.1);
        transition: all 0.3s ease;
    }
    
    .stSelectbox > div > div:hover {
        border-color: rgba(102, 126, 234, 0.3);
        box-shadow: 0 5px 15px rgba(102, 126, 234, 0.1);
    }
    
    /* Text input */
    .stTextInput > div > div > input {
        border-radius: 15px;
        border: 2px solid rgba(102, 126, 234, 0.1);
        transition: all 0.3s ease;
    }
    
    .stTextInput > div > div > input:focus {
        border-color: #667eea;
        box-shadow: 0 5px 15px rgba(102, 126, 234, 0.2);
    }
    
    /* Number input */
    .stNumberInput > div > div > input {
        border-radius: 15px;
        border: 2px solid rgba(102, 126, 234, 0.1);
        transition: all 0.3s ease;
    }
    
    .stNumberInput > div > div > input:focus {
        border-color: #667eea;
        box-shadow: 0 5px 15px rgba(102, 126, 234, 0.2);
    }
    
    /* Checkbox */
    .stCheckbox > div {
        color: #1a1a2e;
        font-weight: 500;
    }
    
    /* Radio buttons */
    .stRadio > div {
        color: #1a1a2e;
        font-weight: 500;
    }
    
    /* Slider */
    .stSlider > div > div > div {
        background: linear-gradient(90deg, #667eea, #764ba2);
    }
    
    /* Error message */
    .stException {
        background: linear-gradient(135deg, #ff6b6b 0%, #feca57 100%);
        color: white;
        border-radius: 15px;
        padding: 1.5rem;
        margin: 1rem 0;
    }
    
    /* Success message */
    .stSuccess {
        background: linear-gradient(135deg, #56ab2f 0%, #a8e063 100%);
        color: white;
        border-radius: 15px;
        padding: 1.5rem;
        margin: 1rem 0;
    }
    
    /* Warning message */
    .stWarning {
        background: linear-gradient(135deg, #ff6b6b 0%, #feca57 100%);
        color: white;
        border-radius: 15px;
        padding: 1.5rem;
        margin: 1rem 0;
    }
    
    /* Info message */
    .stInfo {
        background: linear-gradient(135deg, #4834d4 0%, #686de0 100%);
        color: white;
        border-radius: 15px;
        padding: 1.5rem;
        margin: 1rem 0;
    }
    
    /* Spinner */
    .stSpinner > div {
        border-top-color: #667eea;
        border-right-color: #764ba2;
    }
</style>
""", unsafe_allow_html=True)

# Session state initialization
if 'bank_processed' not in st.session_state:
    st.session_state.bank_processed = False
if 'aging_processed' not in st.session_state:
    st.session_state.aging_processed = False
if 'current_tab' not in st.session_state:
    st.session_state.current_tab = 0

# Sidebar
with st.sidebar:
    st.markdown("""
    <div style="text-align: center; padding: 2rem 0;">
        <h1 style="color: white; font-size: 2rem;">📊</h1>
        <h2 style="color: white;">AP Automation</h2>
        <p style="color: rgba(255,255,255,0.8);">Streamline your financial processing</p>
    </div>
    """, unsafe_allow_html=True)
    
    st.markdown("---")
    
    # Navigation
    st.markdown("### 🧭 Navigation")
    if st.button("🏦 Bank Processing", key="nav_bank", use_container_width=True):
        st.session_state.current_tab = 0
    if st.button("📋 Aging Processing", key="nav_aging", use_container_width=True):
        st.session_state.current_tab = 1
    
    st.markdown("---")
    
    # Status indicators
    st.markdown("### 📊 Status")
    if st.session_state.bank_processed:
        st.success("✅ Bank Processing Complete")
    else:
        st.info("⏳ Bank Processing Pending")
    
    if st.session_state.aging_processed:
        st.success("✅ Aging Processing Complete")
    else:
        st.info("⏳ Aging Processing Pending")
    
    st.markdown("---")
    
    # Quick info
    st.markdown("### ℹ️ Quick Info")
    with st.expander("About This Tool"):
        st.markdown("""
        **Part A - Bank Processing:**
        - Processes bank statements
        - Updates master file
        - Creates reports
        
        **Part B - Aging Processing:**
        - Processes aging files
        - Transposes data
        - Highlights columns
        """)

# Main title with animation
st.markdown('<div class="main-header">📊 AP Automation Tool</div>', unsafe_allow_html=True)

# Add a subtle animation
st.markdown("""
<div style="text-align: center; margin-bottom: 2rem;">
    <p style="color: #666; font-style: italic;">Automating your financial workflows with precision and style</p>
</div>
""", unsafe_allow_html=True)

# Tabs with custom styling
tab1, tab2 = st.tabs(["🏦 Part A: Bank Statement Processing", "📋 Part B: Aging Data Processing"])

# Set active tab based on session state
if st.session_state.current_tab == 0:
    tab1.markdown("##", unsafe_allow_html=True)  # Activate tab 1
else:
    tab2.markdown("##", unsafe_allow_html=True)  # Activate tab 2

# ============================================================================
# PART A: Bank Statement Processing
# ============================================================================
with tab1:
    st.markdown('<div class="section-header">🏦 Bank Statement Processing</div>', unsafe_allow_html=True)
    
    # Overview card
    with st.container():
        st.markdown("""
        <div class="card">
            <h3>📋 Overview</h3>
            <p>This tool automates the processing of bank statements and updates your Master Bank List in Excel.</p>
            <ul>
                <li>📤 Archives existing amounts from Column D to a new column with today's date</li>
                <li>🔍 Extracts account balances from PDF bank statements</li>
                <li>✏️ Updates Column D with new balances (in bold)</li>
                <li>📊 Creates a "Missing Accounts Report" sheet</li>
            </ul>
        </div>
        """, unsafe_allow_html=True)
    
    # File upload section
    col1, col2 = st.columns([3, 2])
    
    with col1:
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown("### 📁 Upload Files")
        
        # Master file upload with custom styling
        master_file = st.file_uploader(
            "📊 Master Excel File (AP Approval)",
            type=['xlsx'],
            key="bank_master",
            help="Upload your main AP Approval Excel file"
        )
        
        # PDF uploads with icons
        st.markdown("#### 📄 Bank Statement PDFs")
        
        umpqua_checking = st.file_uploader(
            "🏦 Umpqua Bank - Checking",
            type=['pdf'],
            key="umpqua_checking",
            help="Umpqua Bank checking account statements"
        )
        
        umpqua_investment = st.file_uploader(
            "💼 Umpqua Bank - Investment",
            type=['pdf'],
            key="umpqua_investment",
            help="Umpqua Bank investment account statements"
        )
        
        other_banks = st.file_uploader(
            "🏛️ US Bank / 1st Security / JP Morgan",
            type=['pdf'],
            key="other_banks",
            help="Combined PDF for US Bank, 1st Security, and JP Morgan"
        )
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    with col2:
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown("### ℹ️ Supported Banks")
        
        # Bank list with icons
        banks = [
            ("🏦 Umpqua Bank", "Checking accounts"),
            ("💼 Umpqua Bank", "Investment accounts"),
            ("🏛️ US Bank", "Business accounts"),
            ("🏢 1st Security Bank", "Business accounts"),
            ("💎 JP Morgan Chase", "Business accounts"),
            ("🌉 Umpqua - Columbia", "Business accounts")
        ]
        
        for bank, description in banks:
            st.markdown(f"**{bank}**<br><small>{description}</small>", unsafe_allow_html=True)
        
        st.markdown("---")
        st.markdown("""
        <div class="warning-box">
            ⚠️ **Note:** Heritage Bank is excluded from processing as requested.
        </div>
        """, unsafe_allow_html=True)
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    # Process section
    st.markdown('<div class="card">', unsafe_allow_html=True)
    
    # Check if all required files are uploaded
    files_ready = master_file is not None and (umpqua_checking or umpqua_investment or other_banks)
    
    if not files_ready:
        st.warning("⚠️ Please upload the Master Excel file and at least one PDF file.")
    
    # Process button with animation
    if st.button("🚀 Process Bank Statements", type="primary", key="process_bank", disabled=not files_ready):
        with st.spinner("🔄 Processing bank statements... This may take a few minutes."):
            try:
                # Create temp directory
                with tempfile.TemporaryDirectory() as temp_dir:
                    # Save uploaded files
                    master_path = os.path.join(temp_dir, "master.xlsx")
                    with open(master_path, 'wb') as f:
                        f.write(master_file.getvalue())
                    
                    # Save PDFs
                    umpqua_checking_path = None
                    if umpqua_checking:
                        umpqua_checking_path = os.path.join(temp_dir, "umpqua_checking.pdf")
                        with open(umpqua_checking_path, 'wb') as f:
                            f.write(umpqua_checking.getvalue())
                    
                    umpqua_investment_path = None
                    if umpqua_investment:
                        umpqua_investment_path = os.path.join(temp_dir, "umpqua_investment.pdf")
                        with open(umpqua_investment_path, 'wb') as f:
                            f.write(umpqua_investment.getvalue())
                    
                    other_banks_path = None
                    if other_banks:
                        other_banks_path = os.path.join(temp_dir, "other_banks.pdf")
                        with open(other_banks_path, 'wb') as f:
                            f.write(other_banks.getvalue())
                    
                    # Output path
                    output_path = os.path.join(temp_dir, "output.xlsx")
                    
                    # Process
                    result = process_master_file(
                        master_path,
                        umpqua_checking_path,
                        umpqua_investment_path,
                        other_banks_path,
                        output_path
                    )
                    
                    # Update session state
                    st.session_state.bank_processed = True
                    
                    # Success animation
                    st.success("✅ Processing complete!")
                    time.sleep(0.5)
                    
                    # Results with metrics
                    col1, col2, col3 = st.columns(3)
                    with col1:
                        st.markdown(f"""
                        <div class="metric-card">
                            <h3>{result['updated_count']}</h3>
                            <p>Accounts Updated</p>
                        </div>
                        """, unsafe_allow_html=True)
                    with col2:
                        st.markdown(f"""
                        <div class="metric-card">
                            <h3>{len(result['not_found'])}</h3>
                            <p>Accounts Not Found</p>
                        </div>
                        """, unsafe_allow_html=True)
                    with col3:
                        st.markdown("""
                        <div class="metric-card">
                            <h3>✅</h3>
                            <p>Backup Created</p>
                        </div>
                        """, unsafe_allow_html=True)
                    
                    # Show not found accounts
                    if result['not_found']:
                        with st.expander(f"📋 Missing Accounts ({len(result['not_found'])})"):
                            df = pd.DataFrame(result['not_found'], columns=['Bank', 'Row', 'Account'])
                            st.dataframe(df, use_container_width=True)
                    
                    # Download button
                    with open(output_path, 'rb') as f:
                        st.download_button(
                            label="📥 Download Updated Excel File",
                            data=f.read(),
                            file_name=f"AP_Approval_Updated_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
            
            except Exception as e:
                st.error(f"❌ Error processing files: {str(e)}")
                st.exception(e)
    
    st.markdown('</div>', unsafe_allow_html=True)


# ============================================================================
# PART B: Aging Data Processing
# ============================================================================
with tab2:
    st.markdown('<div class="section-header">📋 Aging Data Processing</div>', unsafe_allow_html=True)
    
    # Overview card
    with st.container():
        st.markdown("""
        <div class="card">
            <h3>📋 Overview</h3>
            <p>This tool processes aging Excel files and transposes the data into your master file worksheets.</p>
            <ul>
                <li>🔍 Filters for AP Account 30020</li>
                <li>📊 Groups transactions by Account Number</li>
                <li>➕ Aggregates amounts by Vendor + Document Number</li>
                <li>📝 Creates formulas like <code>=30+10</code> in the master file</li>
                <li>🎨 Highlights the updated date column in light green</li>
            </ul>
        </div>
        """, unsafe_allow_html=True)
    
    # Settings and uploads
    col1, col2 = st.columns([3, 2])
    
    with col1:
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown("### 📁 Upload Files")
        
        # Master file
        aging_master_file = st.file_uploader(
            "📊 Master Excel File (AP Approval)",
            type=['xlsx'],
            key="aging_master",
            help="Upload your main AP Approval Excel file"
        )
        
        st.markdown("---")
        st.markdown("#### 📋 Aging Files")
        
        # Individual aging file uploads
        aging_files_uploaded = {}
        
        # Create two columns for better layout
        aging_cols = st.columns(2)
        
        with aging_cols[0]:
            acg_holding = st.file_uploader("🏢 ACG Holding", type=['xlsx'], key="acg_holding")
            if acg_holding:
                aging_files_uploaded['ACG Holding'] = acg_holding
            
            ahb = st.file_uploader("🏗️ AHB", type=['xlsx'], key="ahb")
            if ahb:
                aging_files_uploaded['AHB'] = ahb
            
            acg_design = st.file_uploader("🎨 ACG Design", type=['xlsx'], key="acg_design")
            if acg_design:
                aging_files_uploaded['ACG Design'] = acg_design
            
            ach = st.file_uploader("🏛️ ACH", type=['xlsx'], key="ach")
            if ach:
                aging_files_uploaded['ACH'] = ach
        
        with aging_cols[1]:
            acg_development = st.file_uploader("🏗️ ACG Development", type=['xlsx'], key="acg_development")
            if acg_development:
                aging_files_uploaded['ACG Development'] = acg_development
            
            acg_financial = st.file_uploader("💰 ACG Financial", type=['xlsx'], key="acg_financial")
            if acg_financial:
                aging_files_uploaded['ACG Financial'] = acg_financial
            
            apm = st.file_uploader("📊 APM", type=['xlsx'], key="apm")
            if apm:
                aging_files_uploaded['APM'] = apm
        
        # Show uploaded files count
        if aging_files_uploaded:
            st.info(f"📂 {len(aging_files_uploaded)} aging file(s) uploaded: {', '.join(aging_files_uploaded.keys())}")
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    with col2:
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown("### ⚙️ Settings")
        
        # Date picker with custom styling
        target_date = st.date_input(
            "📅 Target Date",
            value=date(2026, 1, 23),
            help="Select the date column where data should be pasted"
        )
        
        st.markdown("---")
        st.markdown("### 📊 File Mapping")
        
        # File mapping table
        mapping_data = [
            ("ACG Holding", "ACG HOLDING 010926"),
            ("AHB", "AHB 010926"),
            ("ACG Design", "ACG Design 010926"),
            ("ACG Development", "ACG Development 010926"),
            ("ACG Financial", "ACG Financial 010926"),
            ("APM", "APM 010926"),
            ("ACH", "ACH 010926")
        ]
        
        df_mapping = pd.DataFrame(mapping_data, columns=['Aging File', 'Worksheet'])
        st.dataframe(df_mapping, use_container_width=True, hide_index=True)
        
        st.markdown('</div>', unsafe_allow_html=True)
    
    # Process section
    st.markdown('<div class="card">', unsafe_allow_html=True)
    
    # Check if files are ready
    aging_files_ready = aging_master_file is not None and aging_files_uploaded
    
    if not aging_files_ready:
        st.warning("⚠️ Please upload the Master Excel file and at least one aging file.")
    
    # Process button
    if st.button("🚀 Process Aging Data", type="primary", key="process_aging", disabled=not aging_files_ready):
        with st.spinner("🔄 Processing aging data... This may take a few minutes."):
            try:
                # Create temp directory
                with tempfile.TemporaryDirectory() as temp_dir:
                    # Save master file
                    master_path = os.path.join(temp_dir, "master.xlsx")
                    with open(master_path, 'wb') as f:
                        f.write(aging_master_file.getvalue())
                    
                    # Save aging files
                    aging_files_dict = {}
                    for aging_type, uploaded_file in aging_files_uploaded.items():
                        file_path = os.path.join(temp_dir, f"{aging_type}.xlsx")
                        with open(file_path, 'wb') as f:
                            f.write(uploaded_file.getvalue())
                        aging_files_dict[file_path] = aging_type
                    
                    # Output path
                    output_path = os.path.join(temp_dir, "output.xlsx")
                    
                    # Convert date to datetime
                    target_datetime = datetime.combine(target_date, datetime.min.time())
                    
                    # Process
                    result = process_aging_files(
                        master_path,
                        aging_files_dict,
                        target_datetime,
                        output_path
                    )
                    
                    # Update session state
                    st.session_state.aging_processed = True
                    
                    # Success animation
                    st.success("✅ Processing complete!")
                    time.sleep(0.5)
                    
                    # Results with metrics
                    col1, col2 = st.columns(2)
                    with col1:
                        st.markdown(f"""
                        <div class="metric-card">
                            <h3>{result['total_updated']}</h3>
                            <p>Total Cells Updated</p>
                        </div>
                        """, unsafe_allow_html=True)
                    with col2:
                        st.markdown(f"""
                        <div class="metric-card">
                            <h3>{len(result['files_processed'])}</h3>
                            <p>Files Processed</p>
                        </div>
                        """, unsafe_allow_html=True)
                    
                    # Show details per file
                    with st.expander("📊 Processing Details"):
                        for file_info in result['files_processed']:
                            st.markdown(f"""
                            <div class="card">
                                <h4>📄 {file_info['file']} → {file_info['worksheet']}</h4>
                                <ul>
                                    <li>Accounts extracted: {file_info['accounts_extracted']}</li>
                                    <li>Accounts updated: {file_info['accounts_updated']}</li>
                                </ul>
                            </div>
                            """, unsafe_allow_html=True)
                    
                    # Show not found accounts
                    if result['not_found_accounts']:
                        with st.expander(f"⚠️ Accounts Not Found ({len(result['not_found_accounts'])})"):
                            df = pd.DataFrame(result['not_found_accounts'], columns=['File Type', 'Account'])
                            st.dataframe(df, use_container_width=True)
                    
                    # Download button
                    with open(output_path, 'rb') as f:
                        st.download_button(
                            label="📥 Download Updated Excel File",
                            data=f.read(),
                            file_name=f"AP_Approval_Aging_Updated_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
            
            except Exception as e:
                st.error(f"❌ Error processing files: {str(e)}")
                st.exception(e)
    
    st.markdown('</div>', unsafe_allow_html=True)

# Footer
st.markdown("---")
st.markdown("""
<div style="text-align: center; padding: 2rem 0;">
    <p style="color: #666;">📊 AP Automation Tool v2.0 | Built with ❤️ using Streamlit</p>
    <p style="color: #999; font-size: 0.9rem;">Automating your financial workflows with precision and style</p>
</div>
""", unsafe_allow_html=True)
