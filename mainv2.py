import streamlit as st
import pandas as pd
import appv18
import cibilv6
from datetime import datetime
import plotly.express as px
import plotly.graph_objects as go

# ✅ Set page config as the FIRST Streamlit call
st.set_page_config(
    page_title="Union Bank Loan Dashboard", 
    layout="wide", 
    initial_sidebar_state="expanded",
    page_icon="🏦"
)

def load_css():
    st.markdown("""
    <style>
    /* Import Google Fonts */
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap');
    
    /* Global Styles */
    .main {
        font-family: 'Inter', sans-serif;
    }
    
    /* Login Page Styles */
    .login-container {
        max-width: 400px;
        margin: 2rem auto;
        padding: 2rem;
        background: white;
        border-radius: 12px;
        box-shadow: 0 4px 20px rgba(0, 0, 0, 0.1);
        border: 1px solid #e1e5e9;
    }
    
    .login-header {
        text-align: center;
        margin-bottom: 2rem;
    }
    
    .login-title {
        color: #1e293b;
        font-size: 1.8rem;
        font-weight: 600;
        margin-bottom: 0.5rem;
    }
    
    .login-subtitle {
        color: #64748b;
        font-size: 0.9rem;
    }
    
    /* Dashboard Header */
    .dashboard-header {
        background: linear-gradient(135deg, #1e40af 0%, #3b82f6 100%);
        padding: 1.5rem;
        border-radius: 12px;
        margin-bottom: 2rem;
        color: white;
    }
    
    .dashboard-title {
        font-size: 2rem;
        font-weight: 700;
        margin: 0;
        text-align: center;
    }
    
    .dashboard-subtitle {
        text-align: center;
        opacity: 0.9;
        margin-top: 0.5rem;
    }
    
    /* Navigation Cards */
    .nav-card {
        background: white;
        border-radius: 12px;
        padding: 1.5rem;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.1);
        border: 1px solid #e1e5e9;
        transition: all 0.3s ease;
        cursor: pointer;
        text-align: center;
        height: 200px;
        display: flex;
        flex-direction: column;
        justify-content: center;
    }
    
    .nav-card:hover {
        transform: translateY(-4px);
        box-shadow: 0 8px 24px rgba(0, 0, 0, 0.15);
    }
    
    .nav-card-icon {
        font-size: 3rem;
        margin-bottom: 1rem;
    }
    
    .nav-card-title {
        font-size: 1.2rem;
        font-weight: 600;
        color: #1e293b;
        margin-bottom: 0.5rem;
    }
    
    .nav-card-desc {
        color: #64748b;
        font-size: 0.9rem;
    }
    
    /* Sidebar Styles */
    .sidebar .sidebar-content {
        background: #f8fafc;
    }
    
    /* Profile Section */
    .profile-header {
        background: linear-gradient(135deg, #059669 0%, #10b981 100%);
        padding: 1.5rem;
        border-radius: 12px;
        color: white;
        text-align: center;
        margin-bottom: 2rem;
    }
    
    .profile-avatar {
        width: 80px;
        height: 80px;
        border-radius: 50%;
        background: rgba(255, 255, 255, 0.2);
        display: flex;
        align-items: center;
        justify-content: center;
        margin: 0 auto 1rem;
        font-size: 2rem;
    }
    
    /* Stats Cards */
    .stats-card {
        background: white;
        border-radius: 12px;
        padding: 1.5rem;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.1);
        border-left: 4px solid #3b82f6;
    }
    
    .stats-number {
        font-size: 2rem;
        font-weight: 700;
        color: #1e293b;
    }
    
    .stats-label {
        color: #64748b;
        font-size: 0.9rem;
        margin-top: 0.5rem;
    }
    
    /* Under Construction Styles */
    .construction-container {
        text-align: center;
        padding: 3rem 1rem;
        background: linear-gradient(135deg, #f8fafc 0%, #e2e8f0 100%);
        border-radius: 12px;
        margin: 2rem 0;
    }
    
    .construction-icon {
        font-size: 5rem;
        margin-bottom: 1rem;
        color: #f59e0b;
    }
    
    .construction-title {
        font-size: 2rem;
        font-weight: 600;
        color: #1e293b;
        margin-bottom: 1rem;
    }
    
    .construction-text {
        font-size: 1.1rem;
        color: #64748b;
        margin-bottom: 2rem;
    }
    
    /* Remove Streamlit branding */
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {visibility: hidden;}
    
    </style>
    """, unsafe_allow_html=True)

# ✅ Authentication function
def authenticate(user_id, password):
    try:
        df = pd.read_csv("users.csv")
        for _, row in df.iterrows():
            if row["user_id"] == user_id and row["password"] == password:
                return True, row
        return False, None
    except:
        return False, None

# ✅ Load user profile
def load_user_profile(user_id):
    try:
        df = pd.read_csv("users.csv")
        user_data = df[df["user_id"] == user_id].iloc[0].to_dict()
        
        # Handle NaN values
        for key, value in user_data.items():
            if pd.isna(value):
                user_data[key] = ""
        
        # Set defaults for missing fields
        defaults = {
            "name": "User",
            "email": f"{user_id}@unionbank.com",
            "department": "Loans",
            "role": "Officer",
            "phone": "",
            "gender": "Not specified"
        }
        
        for key, default_value in defaults.items():
            if key not in user_data or user_data[key] == "":
                user_data[key] = default_value
                
        return user_data
    except:
        return {
            "user_id": user_id,
            "name": "User",
            "email": f"{user_id}@unionbank.com",
            "department": "Loans",
            "role": "Officer",
            "phone": "",
            "gender": "Not specified"
        }

# ✅ Update user profile
def update_user_profile(user_id, profile_data):
    try:
        df = pd.read_csv("users.csv")
        for col in profile_data:
            if col in df.columns:
                df.loc[df["user_id"] == user_id, col] = profile_data[col]
            else:
                # Add new column if it doesn't exist
                df[col] = ""
                df.loc[df["user_id"] == user_id, col] = profile_data[col]
        df.to_csv("users.csv", index=False)
        return True
    except Exception as e:
        print(f"Error updating profile: {e}")
        return False

# ✅ Home Dashboard - Simplified version
def show_home_dashboard():
    st.markdown("""
    <div class="dashboard-header">
        <h1 class="dashboard-title">Welcome to Union Bank Digital Loan Dashboard</h1>
        <p class="dashboard-subtitle">Streamlined loan processing and CIBIL analysis platform</p>
    </div>
    """, unsafe_allow_html=True)
    
    # Welcome message and instructions
    st.markdown("""
    ### 🎯 Getting Started
    
    Welcome to your comprehensive loan management platform. Use the navigation menu on the left to access different modules:
    
    - **🏠 Retail Loan Module**: Process individual loan applications
    - **📊 CIBIL Analysis**: Analyze credit scores and reports
    - **🏭 MSME Loan**: Handle micro, small and medium enterprise loans
    - **🌾 Agriculture Loan**: Manage agricultural financing
    - **👤 Profile Settings**: Update your account information
    
    Select any module from the sidebar to begin processing loan applications.
    """)

# ✅ Under Construction Page
def show_under_construction(module_name):
    st.markdown(f"""
    <div class="construction-container">
        <div class="construction-icon">🚧</div>
        <h2 class="construction-title">{module_name} Module</h2>
        <p class="construction-text">This module is currently under construction and will be available soon.</p>
    </div>
    """, unsafe_allow_html=True)

# ✅ Profile Management
def show_profile_page():
    st.markdown("""
    <div class="profile-header">
        <div class="profile-avatar">👤</div>
        <h2>User Profile</h2>
        <p>Manage your account information</p>
    </div>
    """, unsafe_allow_html=True)
    
    user_profile = load_user_profile(st.session_state.user_id)
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("📝 Personal Information")
        with st.form("profile_form"):
            name = st.text_input("Full Name", value=user_profile.get("name", ""))
            email = st.text_input("Email", value=user_profile.get("email", ""))
            phone = st.text_input("Phone Number", value=user_profile.get("phone", ""))
            
            # Handle gender selection with proper error handling
            gender_options = ["Male", "Female", "Other", "Not specified"]
            current_gender = user_profile.get("gender", "Not specified")
            
            # Ensure current_gender is in the options list
            if current_gender not in gender_options:
                current_gender = "Not specified"
            
            gender_index = gender_options.index(current_gender)
            gender = st.selectbox("Gender", 
                                options=gender_options,
                                index=gender_index)
            
            # Submit button for the form
            submitted = st.form_submit_button("Update Profile", type="primary")
            
            if submitted:
                profile_data = {
                    "name": name,
                    "email": email,
                    "phone": phone,
                    "gender": gender
                }
                if update_user_profile(st.session_state.user_id, profile_data):
                    st.success("✅ Profile updated successfully!")
                    st.rerun()
                else:
                    st.error("❌ Failed to update profile")
    
    with col2:
        st.subheader("🏢 Work Information")
        st.info(f"**User ID:** {user_profile.get('user_id', 'N/A')}")
        st.info(f"**Department:** {user_profile.get('department', 'Loans')}")
        st.info(f"**Role:** {user_profile.get('role', 'Officer')}")
        st.info(f"**Last Login:** {datetime.now().strftime('%Y-%m-%d %H:%M')}")
        
        st.subheader("🔐 Security")
        with st.form("password_form"):
            st.text_input("Current Password", type="password", placeholder="Enter current password")
            st.text_input("New Password", type="password", placeholder="Enter new password")
            st.text_input("Confirm Password", type="password", placeholder="Confirm new password")
            
            change_password = st.form_submit_button("Change Password")
            
            if change_password:
                st.info("Password change functionality will be implemented soon.")

# ✅ Initialize session state
if 'authenticated' not in st.session_state:
    st.session_state.authenticated = False
if 'current_page' not in st.session_state:
    st.session_state.current_page = "Home"

# ✅ Load CSS
load_css()

# ✅ Login Page
if not st.session_state.authenticated:
    # Center logo
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        try:
            st.image("C:\\Users\\User\\Desktop\\Divyanshu\\code\\ubilogo.png", width=1000)
        except:
            st.markdown("### 🏦 Union Bank of India")
    
    # Login form
    st.markdown("""
    <div class="login-container">
        <div class="login-header">
            <h2 class="login-title">Employee Login</h2>
            <p class="login-subtitle">Access your loan dashboard</p>
        </div>
    </div>
    """, unsafe_allow_html=True)
    
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        with st.form("login_form"):
            user_id = st.text_input("👤 User ID", placeholder="Enter your user ID")
            password = st.text_input("🔒 Password", type="password", placeholder="Enter your password")
            
            col_btn1, col_btn2, col_btn3 = st.columns([1, 2, 1])
            with col_btn2:
                submitted = st.form_submit_button("Login", type="primary", use_container_width=True)
            
            if submitted:
                if user_id and password:
                    is_valid, user_data = authenticate(user_id, password)
                    if is_valid:
                        st.session_state.authenticated = True
                        st.session_state.user_id = user_id
                        st.session_state.user_data = user_data
                        st.success("✅ Login successful!")
                        st.rerun()
                    else:
                        st.error("❌ Invalid credentials. Please try again.")
                else:
                    st.warning("⚠️ Please enter both User ID and Password")

# ✅ Main Dashboard
else:
    # Header with logo and user info
    header_col1, header_col2, header_col3 = st.columns([2, 3, 1])
    
    with header_col1:
        try:
            st.image("C:\\Users\\User\\Desktop\\Divyanshu\\code\\ubilogo.png", width=1000)
        except:
            st.markdown("### 🏦 UBI")
    
    with header_col2:
        st.markdown("<h1 style='text-align: center; color: #1e293b; margin-top: 20px;'>Digital Loan Dashboard</h1>", unsafe_allow_html=True)
    
    with header_col3:
        user_profile = load_user_profile(st.session_state.user_id)
        st.markdown(f"<div style='text-align: right; margin-top: 20px;'><strong>👤 {user_profile.get('name', st.session_state.user_id)}</strong><br><small>{user_profile.get('role', 'Officer')}</small></div>", unsafe_allow_html=True)
        if st.button("🚪 Logout", type="secondary"):
            st.session_state.authenticated = False
            st.session_state.current_page = "Home"
            st.rerun()
    
    st.markdown("---")
    
    # Sidebar Navigation
    with st.sidebar:
        st.markdown("### 🧭 Navigation")
        
        # Navigation buttons
        if st.button("🏠 Home Dashboard", use_container_width=True, 
                    type="primary" if st.session_state.current_page == "Home" else "secondary"):
            st.session_state.current_page = "Home"
            st.rerun()
        
        if st.button("🏠 Retail Loan Module", use_container_width=True,
                    type="primary" if st.session_state.current_page == "Retail Loan" else "secondary"):
            st.session_state.current_page = "Retail Loan"
            st.rerun()
        
        if st.button("📊 CIBIL Analysis", use_container_width=True,
                    type="primary" if st.session_state.current_page == "CIBIL Analysis" else "secondary"):
            st.session_state.current_page = "CIBIL Analysis"
            st.rerun()
        
        if st.button("🏭 MSME Loan", use_container_width=True,
                    type="primary" if st.session_state.current_page == "MSME Loan" else "secondary"):
            st.session_state.current_page = "MSME Loan"
            st.rerun()
        
        if st.button("🌾 Agriculture Loan", use_container_width=True,
                    type="primary" if st.session_state.current_page == "Agriculture Loan" else "secondary"):
            st.session_state.current_page = "Agriculture Loan"
            st.rerun()
        
        if st.button("👤 Profile Settings", use_container_width=True,
                    type="primary" if st.session_state.current_page == "Profile" else "secondary"):
            st.session_state.current_page = "Profile"
            st.rerun()
    
    # Main Content Area
    if st.session_state.current_page == "Home":
        show_home_dashboard()
    
    # Replace the Retail Loan section in your main.py file with this code:

    elif st.session_state.current_page == "Retail Loan":
        st.markdown("### 🏠 Retail Loan Module")
        try:
            df = pd.read_csv("C:\\Users\\User\\Downloads\\combined_data.csv")
            df.dropna(subset=["APPNO"], inplace=True)  # Ensure key field exists
            df["APPNO"] = df["APPNO"].astype(str)  # Normalize APPNO for matching

            # Dropdown to select application number
            appnos = df["APPNO"].tolist()
            selected_app = st.selectbox("Select Application No", options=["-- Select --"] + appnos)

            if selected_app != "-- Select --":
                # Filter and safely extract data
                applicant_row_df = df[df["APPNO"] == selected_app]
                if applicant_row_df.empty:
                    st.error("⚠️ Application number not found.")
                else:
                    applicant_row = applicant_row_df.iloc[0].to_dict()

                    # Import dynamically to avoid circular import
                    from appv18 import create_applicant_details_table_part2

                    # Display Applicant Summary Table
                    st.markdown("### 📋 Applicant Summary")
                    details = create_applicant_details_table_part2(applicant_row)
                    st.table(pd.DataFrame(details))

                    # Expandable: full raw data table
                    with st.expander("📊 View Full Application Data"):
                        display_data = []
                        for key, value in applicant_row.items():
                            display_data.append([key, "N/A" if pd.isna(value) else str(value)])
                        st.dataframe(pd.DataFrame(display_data, columns=["Field", "Value"]), use_container_width=True)

                    # Store to session state for access later if needed
                    st.session_state.selected_applicant = applicant_row

                # Select model
                selected_model = st.selectbox("Choose AI Model", ["llama3.1:8b", "phi4", "llama3.2", "mistral", "gemma3", "deepseek-r1:8b"])

                # Generate profile button
                if st.button("🚀 Generate Loan Profile"):
                    from datetime import datetime
                    import pandas as pd
                    from appv18 import (
                        generate_background_prompt, run_ollama, generate_request_prompt,
                        generate_cibil_analysis, create_applicant_details_table,
                        calculate_eligible_loan_data, show_eligible_loan_table,
                        generate_delegation_eligibility_note, generate_observation_table_data,
                        get_terms_and_conditions_numbered, create_word_document
                    )

                    customer_data = applicant_row
                    with st.spinner("Generating background profile using LLM..."):
                        background_prompt = generate_background_prompt(customer_data)
                        background_text = run_ollama(background_prompt, selected_model)

                        request_prompt = generate_request_prompt(customer_data)
                        present_request_text = run_ollama(request_prompt, selected_model)

                        cibil_prompt = generate_cibil_analysis(customer_data)
                        cibil_text = run_ollama(cibil_prompt, selected_model)

                    eligible_loan_data1 = calculate_eligible_loan_data(customer_data)
                    st.markdown("### Applicant Details")
                    applicant_details = create_applicant_details_table(customer_data, eligible_loan_data1['eligible_loan'])
                    st.table(pd.DataFrame(applicant_details))

                    st.subheader("1) Brief Background of the Applicant")
                    st.markdown(background_text)

                    st.markdown("### 2) Present Request")
                    st.markdown(present_request_text)

                    st.markdown("### 3) CIBIL Analysis")
                    st.markdown(cibil_text)

                    st.markdown("### 4) Rate of Interest")
                    current_date = datetime.now()
                    current_year = current_date.year
                    fc_year_range = f"{current_year}-{current_year + 1}"
                    formatted_date = current_date.strftime("%d.%m.%Y")

                    loan_roi = float(customer_data.get("LOAN_INTRATE", 8.5))
                    eblr_rate = loan_roi - 1.0
                    roi_display = f"EBLR + 1 = {loan_roi} \n as per FC {fc_year_range} dated {formatted_date}"

                    roi_data = {
                        "Scheme": [customer_data.get("LOAN_SCHEME", "N/A")],
                        "Applicable ROI": [roi_display]
                    }
                    st.table(pd.DataFrame(roi_data))
                    st.markdown(f"EBLR as on date is {eblr_rate} % p.a.")

                    st.markdown("### 5) Details of Cost components of the vehicle")
                    def format_amount(value):
                        try:
                            return f"{float(value):,.2f}"
                        except:
                            return "N/A"

                    cost_data = {
                        "Particulars": [
                            "Ex Showroom Price", "Corporate Offer Discount", "Net Ex Showroom",
                            "Insurance Zero Dep", "Registration", "RST", "Fastag",
                            "TCS(1%)", "Total Price with TCS and Cess",
                            "Total Price considered as cost of vehicle while calculating eligible loan amount"
                        ],
                        "Amount(in Rs.)": [
                            format_amount(customer_data.get("AUTO_EXPRICE", "N/A")),
                            format_amount(customer_data.get("AUTO_DISCOUNT", "N/A")),
                            format_amount(customer_data.get("AUTO_EXPRICE", "N/A")),
                            format_amount(customer_data.get("AUTO_INSURANCE", "N/A")),
                            format_amount(customer_data.get("AUTO_REGISTRATION", "N/A")),
                            format_amount(customer_data.get("AUTO_TAX", "N/A")),
                            format_amount(customer_data.get("AUTO_CHARGES", "N/A")),
                            format_amount(customer_data.get("AUTO_TCSTOTALAMU", "N/A")),
                            format_amount(customer_data.get("AUTO_COST", "N/A")),
                            format_amount(customer_data.get("AUTO_COSTLESSMARGIN", "N/A"))
                        ]
}
                    st.table(pd.DataFrame(cost_data))

                    st.markdown("### 6) Margin")
                    margin_amt = int(customer_data.get("AUTO_COST", 0)) - int(customer_data.get("AUTO_COSTLESSMARGIN", 0)) if customer_data.get("AUTO_COST") != "N/A" and customer_data.get("AUTO_COSTLESSMARGIN") != "N/A" else "N/A"
                    st.markdown(f"""
                    - Accepted on road price: Rs {customer_data.get("AUTO_COST", "N/A")}
                    - Eligible loan amount: Rs {customer_data.get("AUTO_COSTLESSMARGIN", "N/A")}
                    - Loan Amount requested by borrower: Rs {customer_data.get("LOAN_AMTREQD", "N/A")}
                    - Loan Amount recommended: Rs {customer_data.get("LOAN_RECMDAMT", "N/A")}
                    - Minimum Margin required: Rs {margin_amt}
                    - Margin Offered: {customer_data.get("OFFEREDMARGIN", "N/A")} %
                    """)

                    eligible_loan_data = show_eligible_loan_table(customer_data)

                    st.markdown("### 8) Delegation & Eligibility Calculation")
                    delegation_note = generate_delegation_eligibility_note(customer_data, eligible_loan_data)
                    st.markdown(delegation_note)

                    st.markdown("### 9) Observations:")
                    obs_data = generate_observation_table_data(customer_data, eligible_loan_data)
                    obs_df = pd.DataFrame(obs_data, columns=["Parameter", "Details"])
                    st.table(obs_df)

                    st.markdown("### 10) Terms & Conditions")
                    t_and_c_list = get_terms_and_conditions_numbered()
                    df_terms = pd.DataFrame({"S.No": list(range(1, len(t_and_c_list) + 1)), "Terms & Conditions": t_and_c_list})
                    st.table(df_terms)

                    today = datetime.today().strftime("%d/%m/%Y")
                    vehicle = customer_data.get("AUTO_MODEL", "N/A")
                    loan_amt = customer_data.get("LOAN_AMTREQD", "N/A")
                    scheme = customer_data.get("LOAN_SCHEME", "N/A")
                    term = customer_data.get("LOAN_TERM", "N/A")
                    rate = customer_data.get("LOAN_INTRATE", "N/A")
                    cust = customer_data.get("FNAME", "N/A")

                    st.markdown("---")
                    st.markdown("### Final Recommendation & Approval")

                    st.markdown(f"""Based upon the documents collected, submitted, due diligence and pre sanction inspection, along with the various other reports as stated above we have presented the above facts and the below mentioned terms and conditions to be complied by branch/Marketing Officer. We hereby recommend sanctioning the proposal of 4-wheeler loan of Rs. {loan_amt}/- under {scheme}, with repayment period of {term} months and ROI as {rate}% to Mr. {cust}, for Purchase of Brand New 4-wheeler, **{vehicle}**.""")

                    st.markdown("<p style='text-align:center'><strong>Processing officer</strong></p>", unsafe_allow_html=True)
                    st.markdown("<p style='text-align:center'><strong>Manager- Ms. Tiger Roy</strong></p>", unsafe_allow_html=True)
                    st.markdown(f"""With a view of above and eligibility Union Miles loan for Rs. {loan_amt} to Mr. {cust} for purchase of Brand New 4-wheeler, **{vehicle}** for personal use is sanctioned, subject to terms & conditions mentioned in our process note vide <strong>RLP Vashi/878788/2024 dated {today}</strong>.""", unsafe_allow_html=True)
                    st.markdown("<p style='text-align:center'><strong>Sanction/Reject</strong></p>", unsafe_allow_html=True)
                    st.markdown("<p style='text-align:center'><strong>Assistant General Manager – Mr. Prakash</strong></p>", unsafe_allow_html=True)
                    st.markdown("<p style='text-align:center'><strong>RLP Head</strong></p>", unsafe_allow_html=True)

                    margin_text = f"""Accepted on road price: Rs {customer_data.get('AUTO_COST', 'N/A')}
                    Eligible loan amount: Rs {customer_data.get('AUTO_COSTLESSMARGIN', 'N/A')}
                    Loan Amount requested: Rs {customer_data.get('LOAN_AMTREQD', 'N/A')}
                    Loan Recommended: Rs {customer_data.get('LOAN_RECMDAMT', 'N/A')}
                    Minimum Margin: Rs {margin_amt}
                    Margin Offered: {customer_data.get('OFFEREDMARGIN', 'N/A')} %
                    """

                    roi_table = {
                        "Scheme": customer_data.get("LOAN_SCHEME", "N/A"),
                        "Applicable ROI": f"EBLR + 1 = {loan_roi} as per FC {fc_year_range} dated {formatted_date}",
                        "EBLR Note": f"EBLR as on date is {eblr_rate} % p.a."
                    }

                    word_buffer = create_word_document(
                        customer_data, background_text, present_request_text, cibil_text,
                        roi_table, cost_data, margin_text, eligible_loan_data, t_and_c_list,
                        delegation_note, obs_data, loan_amt, scheme, term, rate, cust, vehicle, today
                    )

                    st.download_button(
                        label="📥 Download Word Document",
                        data=word_buffer,
                        file_name=f"{selected_app}_Loan_Proposal.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
                    # Debug sections
                    with st.expander("🔍 View Prompt (Background)"):
                        st.text_area("Prompt Sent to Model", background_prompt, height=400, key="bg_prompt")

                    with st.expander("🔍 View Prompt (Present Request)"):
                        st.text_area("Prompt Sent to Model", request_prompt, height=200, key="req_prompt")

                    with st.expander("📄 Raw Customer Data"):
                        st.json(customer_data, expanded=False)

        except Exception as e:
            st.error(f"❌ Error loading application data: {str(e)}")

    elif st.session_state.current_page == "CIBIL Analysis":
        cibilv6.main()

    elif st.session_state.current_page == "MSME Loan":
        show_under_construction("MSME Loan")

    elif st.session_state.current_page == "Agriculture Loan":
        show_under_construction("Agriculture Loan")
    
    elif st.session_state.current_page == "Profile":
        show_profile_page()