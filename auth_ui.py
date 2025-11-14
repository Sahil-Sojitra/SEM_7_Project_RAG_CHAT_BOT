import streamlit as st
from auth import (
    init_auth_state, register_user, login_user, user_exists, get_user_info
)

def show_auth_css():
    """Display CSS styling for authentication pages."""
    st.markdown("""
        <style>
    :root {
        /* Professional Blue Theme */
        --primary-blue: #1e3a8a;
        --primary-blue-light: #3b82f6;
        --primary-blue-lighter: #60a5fa;
        --accent-purple: #7c3aed;
        --accent-purple-light: #a855f7;
        --success-green: #059669;
        --warning-orange: #ea580c;
        --neutral-dark: #1f2937;
        --neutral-medium: #6b7280;
        --neutral-light: #f3f4f6;
        --white: #ffffff;
        
        --primary-color: var(--primary-blue);
        --secondary-color: var(--accent-purple);
        --sidebar-bg: linear-gradient(135deg, var(--primary-blue) 0%, var(--accent-purple) 100%);
        --app-bg: linear-gradient(135deg, #f8fafc 0%, #e2e8f0 100%);
        
        --shadow-light: 0 1px 3px rgba(30, 58, 138, 0.1), 0 1px 2px rgba(30, 58, 138, 0.06);
        --shadow-medium: 0 4px 6px rgba(30, 58, 138, 0.1), 0 2px 4px rgba(30, 58, 138, 0.06);
        --shadow-heavy: 0 10px 25px rgba(30, 58, 138, 0.15), 0 4px 10px rgba(30, 58, 138, 0.08);
        --shadow-xl: 0 20px 40px rgba(30, 58, 138, 0.2), 0 8px 16px rgba(30, 58, 138, 0.1);
    }

    @media (prefers-color-scheme: dark) {
        :root {
            --neutral-light: #374151;
            --app-bg: linear-gradient(135deg, #0f172a 0%, #1e293b 100%);
        }
    }

    * {
        transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
    }

    .stApp {
        background: var(--app-bg);
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
        min-height: 100vh;
        height: 100vh;
    }
    
    .main .block-container {
        padding-top: 2rem;
        padding-bottom: 0rem;
        max-width: 100%;
        display: flex;
        flex-direction: column;
        justify-content: center;
        min-height: 100vh;
    }



    @media (prefers-color-scheme: dark) {
        .auth-card {
            background: #1f2937;
            color: #f9fafb;
        }
    }

    .auth-header {
        text-align: center;
        margin-bottom: 2.5rem;
    }

    .auth-header h1 {
        color: var(--primary-blue);
        font-size: 2.5rem;
        font-weight: 800;
        margin-bottom: 0.5rem;
        letter-spacing: -0.02em;
    }

    .auth-header p {
        color: var(--neutral-medium);
        font-size: 1.1rem;
        margin: 0;
        font-weight: 400;
    }

    @media (prefers-color-scheme: dark) {
        .auth-header p {
            color: rgba(255, 255, 255, 0.7);
        }
    }

    .form-group {
        margin-bottom: 1.5rem;
    }

    .form-group label {
        display: block;
        color: var(--neutral-dark);
        font-weight: 600;
        margin-bottom: 0.75rem;
        font-size: 0.95rem;
    }

    @media (prefers-color-scheme: dark) {
        .form-group label {
            color: #f9fafb;
        }
    }

    .stTextInput > div > div > input,
    .stTextInput > div > div > textarea {
        border-radius: 12px;
        padding: 14px 16px;
        border: 2px solid #e5e7eb;
        background: var(--white);
        color: var(--neutral-dark);
        font-size: 16px;
        font-weight: 500;
        transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
        box-shadow: var(--shadow-light);
    }

    @media (prefers-color-scheme: dark) {
        .stTextInput > div > div > input {
            background: #374151;
            color: #f9fafb;
            border-color: #4b5563;
        }
    }

    .stTextInput > div > div > input:focus {
        outline: none;
        border-color: var(--primary-blue);
        box-shadow: 0 0 0 3px rgba(30, 58, 138, 0.1), var(--shadow-medium);
        transform: translateY(-2px);
    }

    .stTextInput > div > div > input::placeholder {
        color: var(--neutral-medium);
        font-weight: 400;
    }

    .stButton > button {
        background: var(--sidebar-bg);
        color: var(--white);
        border: none;
        border-radius: 12px;
        padding: 14px 24px;
        font-weight: 600;
        font-size: 1rem;
        width: 100%;
        transition: all 0.4s cubic-bezier(0.4, 0, 0.2, 1);
        box-shadow: var(--shadow-light);
        position: relative;
        overflow: hidden;
        margin-top: 1rem;
    }

    .stButton > button::before {
        content: '';
        position: absolute;
        top: 0;
        left: -100%;
        width: 100%;
        height: 100%;
        background: linear-gradient(90deg, transparent, rgba(255,255,255,0.2), transparent);
        transition: left 0.5s ease;
    }

    .stButton > button:hover::before {
        left: 100%;
    }

    .stButton > button:hover {
        transform: translateY(-4px) scale(1.02);
        box-shadow: var(--shadow-heavy);
        filter: brightness(1.1);
    }

    .stButton > button:active {
        transform: translateY(-1px) scale(1.01);
    }

    .auth-link {
        text-align: center;
        margin-top: 1.5rem;
        color: var(--neutral-medium);
        font-size: 0.95rem;
    }

    .auth-link a {
        color: var(--primary-blue);
        font-weight: 600;
        text-decoration: none;
        cursor: pointer;
    }

    .auth-link a:hover {
        text-decoration: underline;
        color: var(--primary-blue-light);
    }

    .divider {
        display: flex;
        align-items: center;
        margin: 2rem 0;
        gap: 1rem;
    }

    .divider::before,
    .divider::after {
        content: '';
        flex: 1;
        height: 1px;
        background: #e5e7eb;
    }

    .divider-text {
        color: var(--neutral-medium);
        font-size: 0.9rem;
        font-weight: 500;
    }

    .error-box {
        background: linear-gradient(135deg, rgba(234, 88, 12, 0.1) 0%, rgba(249, 115, 22, 0.05) 100%);
        border-left: 4px solid var(--warning-orange);
        color: var(--warning-orange);
        padding: 14px 16px;
        border-radius: 12px;
        margin-bottom: 1.5rem;
        animation: slideInFromTop 0.4s ease-out;
        font-weight: 500;
    }

    .success-box {
        background: linear-gradient(135deg, rgba(5, 150, 105, 0.1) 0%, rgba(16, 185, 129, 0.05) 100%);
        border-left: 4px solid var(--success-green);
        color: var(--success-green);
        padding: 14px 16px;
        border-radius: 12px;
        margin-bottom: 1.5rem;
        animation: slideInFromTop 0.4s ease-out;
        font-weight: 500;
    }

    .logo-area {
        text-align: center;
        margin-bottom: 1.5rem;
    }

    .logo-emoji {
        font-size: 4rem;
        margin-bottom: 1rem;
        animation: float 3s ease-in-out infinite;
    }

    @keyframes slideInFromBottom {
        from {
            opacity: 0;
            transform: translateY(50px) scale(0.95);
        }
        to {
            opacity: 1;
            transform: translateY(0) scale(1);
        }
    }

    @keyframes slideInFromTop {
        from {
            opacity: 0;
            transform: translateY(-20px);
        }
        to {
            opacity: 1;
            transform: translateY(0);
        }
    }

    @keyframes fadeIn {
        from { opacity: 0; }
        to { opacity: 1; }
    }

    @keyframes float {
        0%, 100% { transform: translateY(0); }
        50% { transform: translateY(-10px); }
    }
    </style>
    """, unsafe_allow_html=True)

def show_login_page():
    """Display the login page."""
    col1, col2, col3 = st.columns([1, 2, 1])
    
    with col2:
        # Page heading
        st.markdown("""
            <div class="auth-header">
                <div class="logo-emoji">🔐</div>
                <h1>Welcome Back</h1>
                <p>Sign in to continue to AskDocs AI</p>
            </div>
        """, unsafe_allow_html=True)
        
        # Login form
        with st.form(key="login_form", clear_on_submit=True):
            username = st.text_input(
                "Username",
                placeholder="Enter your username",
                key="login_username"
            )
            password = st.text_input(
                "Password",
                type="password",
                placeholder="Enter your password",
                key="login_password"
            )
            
            submit_button = st.form_submit_button("🔓 Sign In", use_container_width=True)
            
            if submit_button:
                if username and password:
                    success, message = login_user(username, password)
                    
                    if success:
                        st.session_state.authenticated = True
                        st.session_state.current_user = username
                        st.success(message)
                        st.rerun()
                    else:
                        st.error(message)
                else:
                    st.error("Please fill in all fields.")
        
        # Toggle to register page
        st.markdown("""
            <div class="auth-link">
                Don't have an account? <a onclick="location.href='#'">Create one now</a>
            </div>
        """, unsafe_allow_html=True)
        
        if st.button("📝 Create New Account", use_container_width=True, key="go_to_register_login"):
            st.session_state.auth_page = "register"
            st.rerun()

def show_register_page():
    """Display the registration page."""
    col1, col2, col3 = st.columns([1, 2, 1])
    
    with col2:
        # Page heading
        st.markdown("""
            <div class="auth-header">
                <div class="logo-emoji">✨</div>
                <h1>Join AskDocs AI</h1>
                <p>Create your account to get started</p>
            </div>
        """, unsafe_allow_html=True)
        
        # Registration form
        with st.form(key="register_form", clear_on_submit=True):
            username = st.text_input(
                "Username",
                placeholder="Choose a unique username (min 3 characters)",
                key="register_username"
            )
            email = st.text_input(
                "Email",
                placeholder="Enter your email address",
                key="register_email"
            )
            password = st.text_input(
                "Password",
                type="password",
                placeholder="Create a strong password (min 6 characters)",
                key="register_password"
            )
            confirm_password = st.text_input(
                "Confirm Password",
                type="password",
                placeholder="Re-enter your password",
                key="register_confirm_password"
            )
            
            submit_button = st.form_submit_button("✅ Create Account", use_container_width=True)
            
            if submit_button:
                if not (username and email and password and confirm_password):
                    st.error("Please fill in all fields.")
                elif password != confirm_password:
                    st.error("Passwords do not match.")
                else:
                    success, message = register_user(username, email, password)
                    
                    if success:
                        st.success(message)
                        st.info("Redirecting to login page...")
                        st.session_state.auth_page = "login"
                        st.rerun()
                    else:
                        st.error(message)
        
        # Toggle to login page
        st.markdown("""
            <div class="auth-link">
                Already have an account? <a onclick="location.href='#'">Sign in here</a>
            </div>
        """, unsafe_allow_html=True)
        
        if st.button("🔐 Back to Login", use_container_width=True, key="go_to_login_register"):
            st.session_state.auth_page = "login"
            st.rerun()

def show_auth_page():
    """Show authentication pages (login or register)."""
    st.set_page_config(
        page_title="AskDocs AI - Authentication",
        page_icon="✨",
        layout="centered"
    )
    
    show_auth_css()
    
    init_auth_state()
    
    if st.session_state.auth_page == "login":
        show_login_page()
    elif st.session_state.auth_page == "register":
        show_register_page()

def logout():
    """Logout the current user."""
    st.session_state.authenticated = False
    st.session_state.current_user = None
    st.session_state.auth_page = "login"
    st.rerun()
