import streamlit as st
import json
import os
from pathlib import Path
import hashlib
from datetime import datetime

# Database file for storing users (in production, use a real database)
USERS_DB_FILE = Path("users.json")

def hash_password(password: str) -> str:
    """Hash a password using SHA-256."""
    return hashlib.sha256(password.encode()).hexdigest()

def load_users() -> dict:
    """Load users from the JSON database."""
    if USERS_DB_FILE.exists():
        try:
            with open(USERS_DB_FILE, "r") as f:
                return json.load(f)
        except (json.JSONDecodeError, IOError):
            return {}
    return {}

def save_users(users: dict):
    """Save users to the JSON database."""
    with open(USERS_DB_FILE, "w") as f:
        json.dump(users, f, indent=2)

def user_exists(username: str) -> bool:
    """Check if a user already exists."""
    users = load_users()
    return username.lower() in users

def register_user(username: str, email: str, password: str) -> tuple[bool, str]:
    """
    Register a new user.
    Returns: (success: bool, message: str)
    """
    # Validate inputs
    if not username or not email or not password:
        return False, "All fields are required."
    
    if len(username) < 3:
        return False, "Username must be at least 3 characters long."
    
    if len(password) < 6:
        return False, "Password must be at least 6 characters long."
    
    if "@" not in email:
        return False, "Please enter a valid email address."
    
    # Check if user already exists
    if user_exists(username):
        return False, "Username already exists. Please choose a different one."
    
    users = load_users()
    
    # Check if email is already registered
    for user_data in users.values():
        if user_data["email"].lower() == email.lower():
            return False, "Email already registered. Please use a different email."
    
    # Create new user
    hashed_password = hash_password(password)
    users[username.lower()] = {
        "username": username,
        "email": email,
        "password": hashed_password,
        "created_at": datetime.now().isoformat()
    }
    
    save_users(users)
    return True, "Registration successful! You can now log in."

def login_user(username: str, password: str) -> tuple[bool, str]:
    """
    Authenticate a user.
    Returns: (success: bool, message: str)
    """
    if not username or not password:
        return False, "Username and password are required."
    
    users = load_users()
    username_lower = username.lower()
    
    if username_lower not in users:
        return False, "Username not found. Please register first."
    
    user = users[username_lower]
    hashed_password = hash_password(password)
    
    if user["password"] != hashed_password:
        return False, "Incorrect password. Please try again."
    
    return True, "Login successful!"

def get_user_info(username: str) -> dict:
    """Get user information."""
    users = load_users()
    username_lower = username.lower()
    
    if username_lower in users:
        user = users[username_lower].copy()
        user.pop("password", None)  # Don't return password
        return user
    return None

def init_auth_state():
    """Initialize authentication session state."""
    if "authenticated" not in st.session_state:
        st.session_state.authenticated = False
    if "current_user" not in st.session_state:
        st.session_state.current_user = None
    if "auth_page" not in st.session_state:
        st.session_state.auth_page = "login"  # "login" or "register"
