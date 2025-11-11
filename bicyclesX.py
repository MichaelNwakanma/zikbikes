import streamlit as st
import pandas as pd
import bcrypt
import datetime
import folium
from streamlit_folium import folium_static, st_folium
from geopy.distance import geodesic
import requests
from PIL import Image
import os
import random
import time
import plotly.express as px
import plotly.graph_objects as go
from io import BytesIO
import base64
import openpyxl
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import hashlib

# Configuration
DATA_FILE = "bicycle_rental_data.xlsx"
DEEPSEEK_API_KEY = os.getenv("DEEPSEEK_API_KEY")

# Campus coordinates and background images
CAMPUS_COORDINATES = {
    "main_gate": (6.2206, 7.0724),
    "library": (6.2215, 7.0710),
    "admin_block": (6.2220, 7.0705),
    "engineering_block": (6.2230, 7.0695),
    "science_block": (6.2210, 7.0690),
    "student_hostels": (6.2195, 7.0730),
    "sports_complex": (6.2180, 7.0715)
}

BACKGROUND_IMAGES = [
    
    #"https://images.unsplash.com/photo-1488646953014-85cb44e25828",
    #"https://images.unsplash.com/photo-1523050854058-8df90110c9f1",
    "https://images.unsplash.com/photo-1541339907198-e08756dedf3f"
]

# Initialize session state
def init_session_state():
    session_defaults = {
        'authenticated': False,
        'user': {},
        'chat_history': [],
        'bg_image_index': 0,
        'data_loaded': False,
        'dataframes': {
            'users': pd.DataFrame(),
            'bicycles': pd.DataFrame(),
            'rentals': pd.DataFrame(),
            'gps_tracking': pd.DataFrame(),
            'chat_history': pd.DataFrame(),
            'campus_locations': pd.DataFrame()
        }
    }
    
    for key, value in session_defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value

# Background image slideshow
def set_background(image_url):
    try:
        response = requests.get(image_url)
        img = Image.open(BytesIO(response.content))
        
        buffered = BytesIO()
        img.save(buffered, format="JPEG")
        img_str = base64.b64encode(buffered.getvalue()).decode()
        
        st.markdown(
            f"""
            <style>
            .stApp {{
                background-image: url("data:image/jpg;base64,{img_str}");
                background-size: cover;
                background-position: center;
                background-repeat: no-repeat;
                background-attachment: fixed;
                opacity: 0.92;
            }}
            .main {{
                background-color: rgba(255, 255, 255, 0.95);
                padding: 2rem;
                border-radius: 1rem;
                box-shadow: 0 4px 8px rgba(0,0,0,0.1);
            }}
            .card {{
                background-color: rgba(255, 255, 255, 0.85);
                border-radius: 0.5rem;
                padding: 1rem;
                margin-bottom: 1rem;
                box-shadow: 0 2px 4px rgba(0,0,0,0.05);
            }}
            </style>
            """,
            unsafe_allow_html=True
        )
        return True
    except:
        return False

# Excel Data Management
def init_data_file():
    if not os.path.exists(DATA_FILE):
        wb = Workbook()
        
        # Create sheets with headers
        sheets = {
            'users': ['id', 'username', 'password', 'role', 'full_name', 'email', 
                     'phone', 'department', 'reg_number', 'is_active', 'last_login', 'created_at'],
            'bicycles': ['id', 'name', 'model', 'status', 'location', 'latitude', 
                        'longitude', 'daily_rate', 'mileage_km', 'image_path', 'added_at'],
            'rentals': ['id', 'user_id', 'bicycle_id', 'start_date', 'end_date', 'status',
                       'amount_paid', 'payment_status', 'start_latitude', 'start_longitude',
                       'end_latitude', 'end_longitude', 'distance_km', 'created_at'],
            'gps_tracking': ['id', 'bicycle_id', 'rental_id', 'latitude', 'longitude', 'timestamp'],
            'chat_history': ['id', 'user_id', 'message', 'is_user', 'timestamp'],
            'campus_locations': ['id', 'name', 'latitude', 'longitude', 'description', 'category', 'image_path']
        }
        
        for sheet_name, headers in sheets.items():
            ws = wb.create_sheet(sheet_name)
            ws.append(headers)
        
        # Remove default sheet
        if 'Sheet' in wb.sheetnames:
            del wb['Sheet']
        
        # Add default admin
        ws = wb['users']
        hashed_password = bcrypt.hashpw("admin123".encode(), bcrypt.gensalt()).decode()
        ws.append([
            1, 'admin', hashed_password, 'admin', 'Admin User', 
            'admin@unizik.edu.ng', '', '', '', 1, None, datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        ])
        
        # Add campus locations
        ws = wb['campus_locations']
        for i, (name, coords) in enumerate(CAMPUS_COORDINATES.items(), start=1):
            ws.append([
                i, name, coords[0], coords[1], 
                f"{name.replace('_', ' ').title()} at UNIZIK", "landmark", None
            ])
        
        # Add sample bicycles
        ws = wb['bicycles']
        locations = list(CAMPUS_COORDINATES.keys())
        for i in range(1, 21):
            loc = locations[i % len(locations)]
            lat, lon = CAMPUS_COORDINATES[loc]
            lat += random.uniform(-0.0005, 0.0005)
            lon += random.uniform(-0.0005, 0.0005)
            ws.append([
                i, f'Bike {i}', 'Model X', 'available', loc, lat, lon,
                random.randint(300, 700), 0, None, datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            ])
        
        wb.save(DATA_FILE)
        return True
    return False

def load_data():
    if not st.session_state.data_loaded:
        if not os.path.exists(DATA_FILE):
            init_data_file()
        
        with pd.ExcelFile(DATA_FILE) as xls:
            for sheet in xls.sheet_names:
                st.session_state.dataframes[sheet] = pd.read_excel(xls, sheet_name=sheet)
        
        st.session_state.data_loaded = True

def save_data():
    with pd.ExcelWriter(DATA_FILE, engine='openpyxl') as writer:
        for sheet_name, df in st.session_state.dataframes.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)

# Security functions
def hash_password(password):
    return bcrypt.hashpw(password.encode(), bcrypt.gensalt()).decode()

def verify_password(plain_password, hashed_password):
    return bcrypt.checkpw(plain_password.encode(), hashed_password.encode())

# DeepSeek AI Chatbot
def deepseek_chat(user_input, chat_history=None):
    if not DEEPSEEK_API_KEY:
        return "AI service is currently unavailable. Please try again later."
    
    headers = {
        "Authorization": f"Bearer {DEEPSEEK_API_KEY}",
        "Content-Type": "application/json"
    }
    
    messages = [{"role": "system", "content": "You are a helpful assistant for UNIZIK Campus Bicycle Rental. Provide concise and accurate information about bicycle rentals, pricing, availability, and campus locations."}]
    
    if chat_history:
        for msg in chat_history:
            role = "user" if msg['is_user'] else "assistant"
            messages.append({"role": role, "content": msg['message']})
    
    messages.append({"role": "user", "content": user_input})
    
    try:
        response = requests.post(
            "https://api.deepseek.ai/v1/chat/completions",
            headers=headers,
            json={
                "model": "deepseek-chat",
                "messages": messages,
                "temperature": 0.7,
                "max_tokens": 250
            },
            timeout=10
        )
        response.raise_for_status()
        return response.json()['choices'][0]['message']['content']
    except Exception as e:
        print(f"DeepSeek API error: {e}")
        return "I'm having trouble connecting to the AI service. Please try again later."

# GPS and Mapping Functions
def create_map(center, zoom=16, markers=None, lines=None):
    m = folium.Map(location=center, zoom_start=zoom, tiles='cartodbpositron')
    
    if markers:
        for marker in markers:
            folium.Marker(
                location=marker['location'],
                popup=marker.get('popup', ''),
                tooltip=marker.get('tooltip', ''),
                icon=folium.Icon(color=marker.get('color', 'blue'))
            ).add_to(m)
    
    if lines:
        for line in lines:
            folium.PolyLine(
                line['points'],
                color=line.get('color', 'blue'),
                weight=line.get('weight', 3),
                opacity=line.get('opacity', 0.7)
            ).add_to(m)
    
    return m

def get_bicycle_locations():
    df = st.session_state.dataframes['bicycles']
    return df[['id', 'name', 'status', 'latitude', 'longitude']].dropna()

def simulate_movement(bicycle_id, rental_id, destination):
    df_bikes = st.session_state.dataframes['bicycles']
    df_locations = st.session_state.dataframes['campus_locations']
    
    bike = df_bikes[df_bikes['id'] == bicycle_id].iloc[0]
    dest_loc = df_locations[df_locations['name'] == destination]
    
    if dest_loc.empty:
        dest_coords = (6.2215, 7.0710)  # Default to library
    else:
        dest_coords = (dest_loc.iloc[0]['latitude'], dest_loc.iloc[0]['longitude'])
    
    current_loc = (bike['latitude'], bike['longitude'])
    
    # Generate route points
    route = []
    steps = 8
    for i in range(steps + 1):
        fraction = i / steps
        lat = current_loc[0] + (dest_coords[0] - current_loc[0]) * fraction
        lon = current_loc[1] + (dest_coords[1] - current_loc[1]) * fraction
        lat += random.uniform(-0.0002, 0.0002)
        lon += random.uniform(-0.0002, 0.0002)
        route.append((lat, lon))
    
    # Record each point
    gps_data = []
    for point in route:
        gps_data.append({
            'bicycle_id': bicycle_id,
            'rental_id': rental_id,
            'latitude': point[0],
            'longitude': point[1],
            'timestamp': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        })
        
        # Update bicycle location
        df_bikes.loc[df_bikes['id'] == bicycle_id, ['latitude', 'longitude']] = point
    
    # Add GPS tracking records
    new_gps = pd.DataFrame(gps_data)
    st.session_state.dataframes['gps_tracking'] = pd.concat([
        st.session_state.dataframes['gps_tracking'],
        new_gps
    ], ignore_index=True)
    
    st.session_state.dataframes['bicycles'] = df_bikes
    save_data()

# Authentication Pages
def login_page():
    st.title("🚴 UNIZIK Bicycle Rental")
    st.subheader("Login to Your Account")

    set_bg_image("Zikbikes - 5.png")
    
    with st.form("login_form", clear_on_submit=True):
        username = st.text_input("Username", key="login_username")
        password = st.text_input("Password", type="password", key="login_password")
        login_button = st.form_submit_button("Login")
        
        if login_button:
            users = st.session_state.dataframes['users']
            user = users[(users['username'] == username) & (users['is_active'] == 1)]
            
            if not user.empty and verify_password(password, user.iloc[0]['password']):
                st.session_state.authenticated = True
                st.session_state.user = {
                    'id': user.iloc[0]['id'],
                    'username': user.iloc[0]['username'],
                    'role': user.iloc[0]['role'],
                    'name': user.iloc[0]['full_name'],
                    'email': user.iloc[0]['email']
                }
                
                # Update last login
                users.loc[users['username'] == username, 'last_login'] = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                st.session_state.dataframes['users'] = users
                save_data()
                
                st.success("Login successful!")
                time.sleep(0.5)
                st.rerun()
            else:
                st.error("Invalid credentials or inactive account")

def register_page():
    st.title("🚴 UNIZIK Bicycle Rental")
    st.subheader("Create a New Account")

    set_bg_image("Zikbikes - 3.jpg")
    
    with st.form("register_form", clear_on_submit=True):
        username = st.text_input("Username", key="reg_username")
        password = st.text_input("Password", type="password", key="reg_password")
        confirm_password = st.text_input("Confirm Password", type="password", key="reg_confirm")
        full_name = st.text_input("Full Name", key="reg_name")
        email = st.text_input("Email", key="reg_email")
        phone = st.text_input("Phone Number", key="reg_phone")
        department = st.text_input("Department", key="reg_dept")
        reg_number = st.text_input("Registration Number", key="reg_number")
        
        register_button = st.form_submit_button("Register")
        
        if register_button:
            users = st.session_state.dataframes['users']
            
            if password != confirm_password:
                st.error("Passwords do not match")
            elif not all([username, password, full_name, email, reg_number]):
                st.error("Please fill all required fields")
            elif username in users['username'].values:
                st.error("Username already exists")
            elif email in users['email'].values:
                st.error("Email already registered")
            elif reg_number in users['reg_number'].values:
                st.error("Registration number already exists")
            else:
                try:
                    new_user = {
                        'id': users['id'].max() + 1 if not users.empty else 1,
                        'username': username,
                        'password': hash_password(password),
                        'role': 'student',
                        'full_name': full_name,
                        'email': email,
                        'phone': phone,
                        'department': department,
                        'reg_number': reg_number,
                        'is_active': 1,
                        'last_login': None,
                        'created_at': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                    }
                    
                    st.session_state.dataframes['users'] = pd.concat([
                        users,
                        pd.DataFrame([new_user])
                    ], ignore_index=True)
                    save_data()
                    
                    st.success("Registration successful! Please login.")
                    time.sleep(1.5)
                    st.session_state.bg_image_index = 0
                    st.rerun()
                except Exception as e:
                    st.error(f"Registration failed: {str(e)}")

# Main Application Pages
def admin_dashboard():
    st.title("📊 Admin Dashboard")
    set_bg_image("Zikbikes - 6.jpg")
    # Bicycle status metrics
    st.subheader("Bicycle Status Metrics")
    df_bikes = st.session_state.dataframes['bicycles']
    status_counts = df_bikes['status'].value_counts().reset_index()
    status_counts.columns = ['Status', 'Count']
    
    if not status_counts.empty:
        cols = st.columns(len(status_counts))
        color_map = {
            'available': 'green',
            'rented': 'orange',
            'maintenance': 'blue',
            'retired': 'gray'
        }
        
        for i, row in status_counts.iterrows():
            status = row['Status']
            color = color_map.get(status, 'purple')
            cols[i].markdown(
                f"<div style='background-color:{color}; color:white; padding:20px; border-radius:10px;'>"
                f"<h3>{status.capitalize()}</h3>"
                f"<h1>{row['Count']}</h1>"
                "</div>", 
                unsafe_allow_html=True
            )
        
        # Status distribution pie chart
        fig1 = px.pie(status_counts, values='Count', names='Status', 
                     title='Bicycle Status Distribution',
                     color='Status',
                     color_discrete_map=color_map,
                     hole=0.3)
        st.plotly_chart(fig1, use_container_width=True)
    
    # Rental metrics
    st.subheader("Rental Analytics")
    df_rentals = st.session_state.dataframes['rentals']
    
    if not df_rentals.empty:
        df_rentals['month'] = pd.to_datetime(df_rentals['created_at']).dt.to_period('M').astype(str)
        monthly_data = df_rentals.groupby('month').agg(
            rentals=('id', 'count'),
            revenue=('amount_paid', 'sum')
        ).reset_index()
        
        col1, col2 = st.columns(2)
        col1.metric("Total Rentals", monthly_data['rentals'].sum())
        col2.metric("Total Revenue", f"₦{monthly_data['revenue'].sum():,.2f}")
        
        fig2 = px.bar(monthly_data, x='month', y='rentals', title="Monthly Rentals")
        st.plotly_chart(fig2, use_container_width=True)
        
        fig3 = px.line(monthly_data, x='month', y='revenue', title="Monthly Revenue", markers=True)
        st.plotly_chart(fig3, use_container_width=True)
    
    # Bicycle locations map
    st.subheader("Bicycle Locations")
    bicycles = get_bicycle_locations()
    if not bicycles.empty:
        center = (bicycles['latitude'].mean(), bicycles['longitude'].mean())
        markers = [{
            'location': (row['latitude'], row['longitude']),
            'popup': f"{row['name']} ({row['status']})",
            'tooltip': row['name'],
            'color': 'green' if row['status'] == 'available' else 'orange'
        } for _, row in bicycles.iterrows()]
        
        with st.expander("View Campus Map"):
            folium_static(create_map(center, markers=markers), height=500)
    else:
        st.warning("No bicycles available")

def manage_bicycles():
    st.title("🚲 Manage Bicycles")
    set_bg_image("Zikbikes - 6.jpg")
    tab1, tab2, tab3 = st.tabs(["Add Bicycle", "View/Edit Bicycles", "Search Bicycles"])
    
    with tab1:
        st.subheader("Add New Bicycle")
        with st.form("add_bicycle_form", clear_on_submit=True):
            name = st.text_input("Bicycle Name")
            model = st.text_input("Model")
            status = st.selectbox("Status", ["available", "maintenance"])
            location = st.selectbox("Location", st.session_state.dataframes['campus_locations']['name'].tolist())
            daily_rate = st.number_input("Daily Rate (₦)", min_value=0)
            image = st.file_uploader("Upload Image", type=["jpg", "png"])
            
            submit = st.form_submit_button("Add Bicycle")
            
            if submit:
                if not all([name, model, location, daily_rate]):
                    st.error("Please fill all required fields")
                else:
                    loc_data = st.session_state.dataframes['campus_locations']
                    coords = loc_data[loc_data['name'] == location].iloc[0]
                    
                    new_bike = {
                        'id': st.session_state.dataframes['bicycles']['id'].max() + 1,
                        'name': name,
                        'model': model,
                        'status': status,
                        'location': location,
                        'latitude': coords['latitude'],
                        'longitude': coords['longitude'],
                        'daily_rate': daily_rate,
                        'mileage_km': 0,
                        'image_path': None,
                        'added_at': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                    }
                    
                    if image:
                        os.makedirs("bicycle_images", exist_ok=True)
                        image_path = f"bicycle_images/{name}_{model}_{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}.jpg"
                        Image.open(image).save(image_path)
                        new_bike['image_path'] = image_path
                    
                    st.session_state.dataframes['bicycles'] = pd.concat([
                        st.session_state.dataframes['bicycles'],
                        pd.DataFrame([new_bike])
                    ], ignore_index=True)
                    save_data()
                    
                    st.success("Bicycle added successfully!")
    
    with tab2:
        st.subheader("Current Bicycles")
        if not st.session_state.dataframes['bicycles'].empty:
            st.dataframe(st.session_state.dataframes['bicycles'], use_container_width=True)
        else:
            st.info("No bicycles in system")
    
    with tab3:
        st.subheader("Search Bicycles")
        col1, col2 = st.columns(2)
        search_term = col1.text_input("Search by name or model")
        status_filter = col2.selectbox("Filter by status", ["All", "available", "rented", "maintenance"])
        
        df = st.session_state.dataframes['bicycles'].copy()
        
        if search_term:
            df = df[df['name'].str.contains(search_term, case=False) | 
                   df['model'].str.contains(search_term, case=False)]
        
        if status_filter != "All":
            df = df[df['status'] == status_filter]
        
        if not df.empty:
            st.dataframe(df, use_container_width=True)
            
            # Show distribution of search results
            st.subheader("Search Results Distribution")
            status_counts = df['status'].value_counts().reset_index()
            status_counts.columns = ['Status', 'Count']
            
            fig = px.bar(status_counts, x='Status', y='Count', 
                        color='Status',
                        color_discrete_map={
                            'available': 'green',
                            'rented': 'orange',
                            'maintenance': 'blue'
                        })
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("No bicycles match your search criteria")

# Add this function to your admin dashboard section
def data_dashboard():
    st.title("📊 Data Visualization & Export")
    
    # Load data from Excel
    df_bikes = st.session_state.dataframes['bicycles']
    df_rentals = st.session_state.dataframes['rentals']
    df_users = st.session_state.dataframes['users']
    
    # Section 1: Key Metrics
    st.subheader("Key Performance Indicators")
    col1, col2, col3, col4 = st.columns(4)
    
    # Calculate metrics
    total_bikes = len(df_bikes)
    available_bikes = len(df_bikes[df_bikes['status'] == 'available'])
    active_rentals = len(df_rentals[df_rentals['status'] == 'active'])
    total_revenue = df_rentals['amount_paid'].sum()
    
    # Display metrics
    col1.metric("Total Bicycles", total_bikes)
    col2.metric("Available Bikes", available_bikes)
    col3.metric("Active Rentals", active_rentals)
    col4.metric("Total Revenue", f"₦{total_revenue:,.2f}")
    
    # Section 2: Bicycle Status Distribution
    st.subheader("Bicycle Status Analysis")
    tab1, tab2, tab3 = st.tabs(["Status Distribution", "Daily Rate Analysis", "Mileage Analysis"])
    
    with tab1:
        # Pie chart of bicycle status
        status_counts = df_bikes['status'].value_counts().reset_index()
        status_counts.columns = ['Status', 'Count']
        
        fig1 = px.pie(status_counts, 
                     values='Count', 
                     names='Status',
                     title='Bicycle Status Distribution',
                     color='Status',
                     color_discrete_map={
                         'available': 'green',
                         'rented': 'orange',
                         'maintenance': 'blue',
                         'retired': 'gray'
                     })
        st.plotly_chart(fig1, use_container_width=True)
        
        # Status by location
        status_by_loc = df_bikes.pivot_table(index='location', 
                                           columns='status', 
                                           values='id', 
                                           aggfunc='count', 
                                           fill_value=0).reset_index()
        
        fig2 = px.bar(status_by_loc, 
                     x='location', 
                     y= ['id', 'name', 'latitude', 'longitude', 'description', 'category', 'image_path'],
                     title='Bicycle Status by Location',
                     labels={'value': 'Count', 'location': 'Campus Location'},
                     barmode='group')
        st.plotly_chart(fig2, use_container_width=True)
    
    with tab2:
        # Daily rate distribution
        fig3 = px.histogram(df_bikes, 
                           x='daily_rate',
                           nbins=20,
                           title='Daily Rate Distribution',
                           labels={'daily_rate': 'Daily Rate (₦)'})
        st.plotly_chart(fig3, use_container_width=True)
        
        # Daily rate vs status
        fig4 = px.box(df_bikes,
                     x='status',
                     y='daily_rate',
                     title='Daily Rate by Status',
                     color='status',
                     labels={'daily_rate': 'Daily Rate (₦)', 'status': 'Bicycle Status'})
        st.plotly_chart(fig4, use_container_width=True)
    
    with tab3:
        # Mileage distribution
        fig5 = px.histogram(df_bikes,
                           x='mileage_km',
                           nbins=20,
                           title='Mileage Distribution',
                           labels={'mileage_km': 'Mileage (km)'})
        st.plotly_chart(fig5, use_container_width=True)
        
        # Mileage vs daily rate
        fig6 = px.scatter(df_bikes,
                         x='mileage_km',
                         y='daily_rate',
                         color='status',
                         title='Mileage vs Daily Rate',
                         trendline='ols',
                         labels={'mileage_km': 'Mileage (km)', 'daily_rate': 'Daily Rate (₦)'})
        st.plotly_chart(fig6, use_container_width=True)
    
    # Section 3: Rental Analytics
    st.subheader("Rental Performance")
    tab4, tab5, tab6 = st.tabs(["Trends", "User Analysis", "Bicycle Utilization"])
    
    with tab4:
        # Convert dates if they're strings
        if df_rentals['created_at'].dtype == 'object':
            df_rentals['created_at'] = pd.to_datetime(df_rentals['created_at'])
        
        # Monthly rentals
        monthly_rentals = df_rentals.resample('M', on='created_at').agg({
            'id': 'count',
            'amount_paid': 'sum'
        }).reset_index()
        monthly_rentals.columns = ['Month', 'Rentals', 'Revenue']
        
        col1, col2 = st.columns(2)
        with col1:
            fig7 = px.line(monthly_rentals,
                          x='Month',
                          y='Rentals',
                          title='Monthly Rentals',
                          markers=True)
            st.plotly_chart(fig7, use_container_width=True)
        
        with col2:
            fig8 = px.line(monthly_rentals,
                          x='Month',
                          y='Revenue',
                          title='Monthly Revenue',
                          markers=True)
            st.plotly_chart(fig8, use_container_width=True)
    
    with tab5:
        # Top users by rentals
        user_rentals = df_rentals.merge(df_users, left_on='user_id', right_on='id')
        top_users = user_rentals.groupby(['user_id', 'full_name']).agg(
            rentals=('id_x', 'count'),
            total_spent=('amount_paid', 'sum')
        ).reset_index().sort_values('rentals', ascending=False).head(10)
        
        fig9 = px.bar(top_users,
                     x='full_name',
                     y='rentals',
                     title='Top Users by Number of Rentals',
                     labels={'full_name': 'User', 'rentals': 'Number of Rentals'})
        st.plotly_chart(fig9, use_container_width=True)
        
        # Revenue by user
        fig10 = px.bar(top_users,
                      x='full_name',
                      y='total_spent',
                      title='Top Users by Revenue Generated',
                      labels={'full_name': 'User', 'total_spent': 'Revenue (₦)'})
        st.plotly_chart(fig10, use_container_width=True)
    
    with tab6:
        # Bicycle utilization
        bike_util = df_rentals.groupby('bicycle_id').agg(
            rentals=('id', 'count'),
            total_revenue=('amount_paid', 'sum'),
            avg_duration=('distance_km', 'mean')
        ).reset_index().merge(df_bikes, left_on='bicycle_id', right_on='id')
        
        fig11 = px.scatter(bike_util,
                          x='rentals',
                          y='total_revenue',
                          size='avg_duration',
                          color='status',
                          hover_name='name',
                          title='Bicycle Utilization Analysis',
                          labels={
                              'rentals': 'Number of Rentals',
                              'total_revenue': 'Total Revenue (₦)',
                              'avg_duration': 'Avg Distance (km)'
                          })
        st.plotly_chart(fig11, use_container_width=True)
    
    # Section 4: Data Export
    st.subheader("Data Export")
    
    if st.button("Export Current Data to Excel"):
        with pd.ExcelWriter(DATA_FILE, engine='openpyxl') as writer:
            for sheet_name, df in st.session_state.dataframes.items():
                df.to_excel(writer, sheet_name=sheet_name, index=False)
        
        with open(DATA_FILE, "rb") as f:
            st.download_button(
                label="Download Excel File",
                data=f,
                file_name=DATA_FILE,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        st.success("Data exported successfully!")

def student_rental():
    st.title("🚴 Rent a Bicycle")
    set_bg_image("Zikbikes - 7.jpg")
    # Search functionality
    st.subheader("Find Available Bicycles")
    col1, col2 = st.columns(2)
    search_term = col1.text_input("Search by name or model")
    location_filter = col2.selectbox("Filter by location", 
                                    ["All"] + st.session_state.dataframes['campus_locations']['name'].tolist())
    
    # Get available bicycles
    df_bikes = st.session_state.dataframes['bicycles']
    available_bikes = df_bikes[df_bikes['status'] == 'available']
    
    if available_bikes.empty:
        st.info("No bicycles available for rent")
        return
    
    # Apply filters
    if search_term:
        available_bikes = available_bikes[
            available_bikes['name'].str.contains(search_term, case=False) |
            available_bikes['model'].str.contains(search_term, case=False)
        ]
    
    if location_filter != "All":
        available_bikes = available_bikes[available_bikes['location'] == location_filter]
    
    if available_bikes.empty:
        st.warning("No bicycles match your search criteria")
        return
    
    # Display results
    st.subheader(f"Found {len(available_bikes)} Available Bicycles")
    
    for _, bike in available_bikes.iterrows():
        with st.expander(f"{bike['name']} {bike['model']} - ₦{bike['daily_rate']}/day", expanded=False):
            col1, col2 = st.columns([1, 2])
            
            col1.write(f"**Location:** {bike['location']}")
            col1.write(f"**Daily Rate:** ₦{bike['daily_rate']}")
            
            # Show mini map
            if not pd.isna(bike['latitude']) and not pd.isna(bike['longitude']):
                folium_static(create_map(
                    center=(bike['latitude'], bike['longitude']),
                    zoom=17,
                    markers=[{
                        'location': (bike['latitude'], bike['longitude']),
                        'tooltip': bike['name'],
                        'color': 'green'
                    }]
                ), height=250)
            
            # Rental form
            with st.form(f"rent_form_{bike['id']}"):
                today = datetime.date.today()
                start_date = st.date_input("Start Date", today)
                end_date = st.date_input("End Date", today + datetime.timedelta(days=1))
                destination = st.selectbox("Destination", 
                                         st.session_state.dataframes['campus_locations']['name'].tolist())
                
                submit = st.form_submit_button("Rent Now")
                
                if submit:
                    if end_date <= start_date:
                        st.error("End date must be after start date")
                    else:
                        days = (end_date - start_date).days
                        amount = days * bike['daily_rate']
                        
                        # Create rental record
                        new_rental = {
                            'id': st.session_state.dataframes['rentals']['id'].max() + 1,
                            'user_id': st.session_state.user['id'],
                            'bicycle_id': bike['id'],
                            'start_date': start_date.strftime('%Y-%m-%d'),
                            'end_date': end_date.strftime('%Y-%m-%d'),
                            'status': 'active',
                            'amount_paid': amount,
                            'payment_status': 'pending',
                            'start_latitude': bike['latitude'],
                            'start_longitude': bike['longitude'],
                            'end_latitude': None,
                            'end_longitude': None,
                            'distance_km': 0,
                            'created_at': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                        }
                        
                        st.session_state.dataframes['rentals'] = pd.concat([
                            st.session_state.dataframes['rentals'],
                            pd.DataFrame([new_rental])
                        ], ignore_index=True)
                        
                        # Update bicycle status
                        df_bikes.loc[df_bikes['id'] == bike['id'], 'status'] = 'rented'
                        st.session_state.dataframes['bicycles'] = df_bikes
                        
                        # Simulate movement to destination
                        simulate_movement(bike['id'], new_rental['id'], destination)
                        
                        # Update rental with end location
                        dest_loc = st.session_state.dataframes['campus_locations']
                        dest_loc = dest_loc[dest_loc['name'] == destination].iloc[0]
                        distance = geodesic(
                            (bike['latitude'], bike['longitude']),
                            (dest_loc['latitude'], dest_loc['longitude'])
                        ).km
                        
                        st.session_state.dataframes['rentals'].loc[
                            st.session_state.dataframes['rentals']['id'] == new_rental['id'],
                            ['end_latitude', 'end_longitude', 'distance_km']
                        ] = [dest_loc['latitude'], dest_loc['longitude'], distance]
                        
                        save_data()
                        
                        st.success(f"Bicycle rented successfully! Rental ID: {new_rental['id']}")
                        st.balloons()
                        time.sleep(2)
                        st.rerun()

def ai_assistant():
    st.title("🤖 Bicycle Rental Assistant")
    set_bg_image("Zikbikes - 4.png")
    # Load chat history from dataframe
    df_chat = st.session_state.dataframes['chat_history']
    chat_history = df_chat[df_chat['user_id'] == st.session_state.user['id']].sort_values('timestamp')
    
    # Display chat history
    for _, msg in chat_history.iterrows():
        if msg['is_user']:
            with st.chat_message("user"):
                st.write(msg['message'])
        else:
            with st.chat_message("assistant"):
                st.write(msg['message'])
    
    # User input
    if prompt := st.chat_input("Ask about bicycle rentals..."):
        # Add user message to chat history
        new_chat = {
            'id': df_chat['id'].max() + 1,
            'user_id': st.session_state.user['id'],
            'message': prompt,
            'is_user': True,
            'timestamp': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        }
        
        st.session_state.dataframes['chat_history'] = pd.concat([
            df_chat,
            pd.DataFrame([new_chat])
        ], ignore_index=True)
        
        # Get AI response
        history = [{'message': row['message'], 'is_user': row['is_user']} 
                  for _, row in chat_history.iterrows()]
        response = deepseek_chat(prompt, history)
        
        # Add AI response to chat history
        new_chat = {
            'id': st.session_state.dataframes['chat_history']['id'].max() + 1,
            'user_id': st.session_state.user['id'],
            'message': response,
            'is_user': False,
            'timestamp': datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        }
        
        st.session_state.dataframes['chat_history'] = pd.concat([
            st.session_state.dataframes['chat_history'],
            pd.DataFrame([new_chat])
        ], ignore_index=True)
        
        save_data()
        st.rerun()

# Background Image setup
def set_bg_image(image_path):
    with open(image_path, "rb") as image_file:
        encoded_string = base64.b64encode(image_file.read()).decode()

    bg_css = f'''
    <style>
    .stApp{{
        background-image: url(data:image/jpg;base64,{encoded_string});
        background-size: cover;
        background-position: center;
        background-repeat: no-repeat;
        background-attachment: fixed;
    
    }}
    </style>

    
    '''
    st.markdown(bg_css, unsafe_allow_html=True)


# Main App Layout
def main():
    st.set_page_config(
        page_title="UNIZIK Bicycle Rental",
        page_icon="🚲",
        layout="wide",
        initial_sidebar_state="expanded"
    )
    
    # Initialize session and data
    init_session_state()
    load_data()
    
    # Set background image
    bg_success = set_background(BACKGROUND_IMAGES[st.session_state.bg_image_index % len(BACKGROUND_IMAGES)])
    
    # Rotate background every 30 seconds
    if time.time() % 30 < 1:
        st.session_state.bg_image_index += 1
        st.rerun()
    
    # Sidebar navigation https://www.unizik.edu.ng/wp-content/uploads/2020/06/cropped-unizik-logo.png
    st.sidebar.title("UNIZIK Bicycle Rental")
    st.sidebar.image("Zikbikes - 1.1.png", width=200)
    
    # Authentication check
    if not st.session_state.authenticated:
        st.sidebar.subheader("Account Access")
        page = st.sidebar.radio("Navigation", ["Login", "Register"])
        if page == "Login":
            login_page()
        else:
            register_page()
        return
    
    # Logged in UI
    st.sidebar.subheader(f"Welcome, {st.session_state.user['name']}")
    st.sidebar.write(f"Role: {st.session_state.user['role'].capitalize()}")
    
    if st.sidebar.button("Logout"):
        st.session_state.authenticated = False
        st.session_state.user = {}
        st.rerun()
    
    # Navigation based on user role
    if st.session_state.user['role'] in ['admin', 'manager']:
        pages = {
            "Dashboard": admin_dashboard,
            "Manage Bicycles": manage_bicycles,
            "Data Analytics": data_dashboard,
            "AI Assistant": ai_assistant
        }
    else:
        pages = {
            "Rent a Bicycle": student_rental,
            "AI Assistant": ai_assistant
        }
    
    # Show selected page
    page = st.sidebar.radio("Menu", list(pages.keys()))
    with st.container():
        st.markdown('<div class="main">', unsafe_allow_html=True)
        pages[page]()
        st.markdown('</div>', unsafe_allow_html=True)

if __name__ == "__main__":
    main()