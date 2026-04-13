import streamlit as st
import streamlit.components.v1 as components 
import geopandas as gpd
from shapely.geometry import Point, Polygon
from shapely import wkt
from shapely.ops import nearest_points
import os
import sqlite3
import pandas as pd
from datetime import datetime
import io 
import tempfile
import folium
import hashlib 
import zipfile 
import secrets
import string
import base64
import uuid

import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.image import MIMEImage

import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
import numpy as np
import arabic_reshaper
from bidi.algorithm import get_display

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT

import fiona
try:
    fiona.drvsupport.supported_drivers['KML'] = 'rw'
    fiona.drvsupport.supported_drivers['LIBKML'] = 'rw'
except: pass

# ==========================================
# 📧 SECURE EMAIL SYSTEM CONFIGURATION 
# ==========================================
# Uses st.secrets in Cloud, falls back to placeholders safely so it doesn't crash!
try:
    APP_SENDER_EMAIL = st.secrets.get("EMAIL_SENDER", "your_email@gmail.com")
    APP_SENDER_PASSWORD = st.secrets.get("EMAIL_PASSWORD", "your_password")
except:
    APP_SENDER_EMAIL = "your_email@gmail.com"
    APP_SENDER_PASSWORD = "your_password"

def send_email_notification(receiver_emails_list, subject, text_body, image_path=None):
    if APP_SENDER_EMAIL == "your_email@gmail.com": return False, "لم يتم إعداد البريد الإلكتروني."
    if not receiver_emails_list: return False, "لا يوجد مستلمون."
    try:
        server = smtplib.SMTP('smtp.gmail.com', 587); server.starttls(); server.login(APP_SENDER_EMAIL, APP_SENDER_PASSWORD)
        for email in receiver_emails_list:
            msg = MIMEMultipart(); msg['From'] = APP_SENDER_EMAIL; msg['To'] = email; msg['Subject'] = subject
            msg.attach(MIMEText(text_body, 'plain', 'utf-8'))
            if image_path and os.path.exists(image_path):
                with open(image_path, 'rb') as f: img_data = f.read()
                image = MIMEImage(img_data, name=os.path.basename(image_path))
                msg.attach(image)
            server.send_message(msg)
        server.quit()
        return True, "تم إرسال الإشعار."
    except Exception as e: return False, str(e)

# ==========================================
# 📥 CUSTOM CRASH-PROOF DOWNLOAD BUTTON
# ==========================================
def custom_download_button(label, data, file_name, mime_type="application/octet-stream"):
    if hasattr(data, 'getvalue'): data = data.getvalue()
    elif hasattr(data, 'read'): data = data.read()
    elif isinstance(data, str): data = data.encode()
    b64 = base64.b64encode(data).decode()
    button_uuid = str(uuid.uuid4()).replace("-", "")
    custom_css = f"""
        <style>
            .dl-btn-{button_uuid} {{
                display: inline-flex; align-items: center; justify-content: center;
                background-color: #2E8B57; color: white !important; padding: 0.5rem 1rem;
                border-radius: 0.5rem; text-decoration: none; font-weight: 600; font-size: 16px;
                width: 100%; border: 1px solid #2E8B57; box-sizing: border-box; text-align: center;
                transition: background-color 0.3s; margin-bottom: 10px;
            }}
            .dl-btn-{button_uuid}:hover {{ background-color: #246B43; }}
        </style>
        <a class="dl-btn-{button_uuid}" href="data:{mime_type};base64,{b64}" download="{file_name}">{label}</a>
    """
    st.markdown(custom_css, unsafe_allow_html=True)

# --- 1. PAGE CONFIGURATION ---
st.set_page_config(page_title="نظام الإدارة الغابوية", page_icon="🌲", layout="wide")

st.markdown("""
    <style>
        .css-1d391kg, .css-1y4p8pa { direction: rtl; text-align: right; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; }
        p, h1, h2, h3, h4, h5, h6, label, .stMarkdown { direction: rtl; text-align: right; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; }
        .stButton>button { width: 100%; font-weight: bold; font-size: 16px;}
        .btn-green>button { background-color: #2E8B57; color: white; }
        .btn-red>button { background-color: #DC143C; color: white; }
        .btn-blue>button { background-color: #1E90FF; color: white; }
        .chat-container { display: flex; flex-direction: column; gap: 15px; margin-bottom: 20px; max-height: 500px; overflow-y: auto; padding-right: 10px;}
        .chat-row { display: flex; width: 100%; margin-bottom: 15px; }
        .chat-bubble { max-width: 70%; padding: 12px 18px; border-radius: 15px; font-size: 15px; line-height: 1.5; box-shadow: 0 1px 2px rgba(0,0,0,0.15); position: relative;}
        .row-me { justify-content: flex-end; } 
        .bubble-me { background-color: #dcf8c6; border-top-left-radius: 0; border: 1px solid #b2d89b; margin-right: auto; margin-left: 0; color: black; }
        .row-other { justify-content: flex-start; }
        .bubble-other { background-color: #ffffff; border-top-right-radius: 0; border: 1px solid #e0e0e0; margin-left: auto; margin-right: 0; color: black; }
        .chat-time { font-size: 11px; color: #777; margin-top: 5px; text-align: left; }
        .chat-sender { font-weight: bold; font-size: 13px; margin-bottom: 4px; }
        .sender-me { color: #128C7E; }
        .sender-other { color: #34B7F1; }
    </style>
""", unsafe_allow_html=True)

os.makedirs("uploads/scans", exist_ok=True); os.makedirs("uploads/messages", exist_ok=True)

# --- 2. DATABASE SETUP ---
DB_FILE = "forestry_database.db"
def hash_password(password): return hashlib.sha256(password.encode()).hexdigest()
def generate_safe_password(): return ''.join(secrets.choice(string.ascii_letters + string.digits + "!@#$%&*") for _ in range(10))

def init_db():
    conn = sqlite3.connect(DB_FILE); c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS users (id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT UNIQUE, password TEXT, role TEXT, full_name TEXT, email TEXT, plain_password TEXT)''')
    try: c.execute("ALTER TABLE users ADD COLUMN plain_password TEXT")
    except: pass
    c.execute("SELECT * FROM users WHERE username='admin'")
    if not c.fetchone(): c.execute("INSERT INTO users (username, password, role, full_name, email, plain_password) VALUES (?, ?, 'chef', 'Chef de CPF (Admin)', ?, ?)", ('admin', hash_password('admin123'), 'admin@foret.ma', 'admin123'))
    c.execute("UPDATE users SET plain_password='***' WHERE plain_password IS NULL")

    c.execute('''CREATE TABLE IF NOT EXISTS records (id INTEGER PRIMARY KEY AUTOINCREMENT, requisition TEXT, nom_immeuble TEXT, bulletin_officiel TEXT, nom_demandeur TEXT, type_bornage TEXT, date_operation TEXT, superficie TEXT, x REAL, y REAL, num_correspondance INTEGER, date_correspondance TEXT, ref_reponse INTEGER, date_reponse TEXT, distance TEXT, type TEXT, created_by TEXT, scanned_fiche TEXT, geom_wkt TEXT, source_file BLOB, source_file_name TEXT)''')
    for col in['created_by', 'scanned_fiche', 'geom_wkt', 'source_file', 'source_file_name']:
        try: c.execute(f"ALTER TABLE records ADD COLUMN {col} TEXT" if 'file' not in col else f"ALTER TABLE records ADD COLUMN {col} BLOB")
        except: pass

    c.execute('''CREATE TABLE IF NOT EXISTS fiche_technique (id INTEGER PRIMARY KEY AUTOINCREMENT, record_id INTEGER, redacteurs TEXT, commune TEXT, cercle TEXT, caidat TEXT, foret TEXT, lieu_dit TEXT, carte TEXT, echelle TEXT, superficie_dec TEXT, stade_delimitation TEXT, passage_commission TEXT, borne_proche TEXT, chevauchement TEXT, description TEXT, reboisement TEXT, equipement TEXT, exploitation TEXT, pv_dresses TEXT, actes_propriete TEXT, empietement TEXT, date_doc TEXT, FOREIGN KEY(record_id) REFERENCES records(id))''')
    c.execute('''CREATE TABLE IF NOT EXISTS messages (id INTEGER PRIMARY KEY AUTOINCREMENT, requisition TEXT, sender_user TEXT, receiver_user TEXT, message TEXT, image_path TEXT, timestamp TEXT, is_read INTEGER DEFAULT 0)''')
    try: c.execute("ALTER TABLE messages ADD COLUMN is_read INTEGER DEFAULT 0")
    except: pass
    conn.commit(); conn.close()

init_db()

# --- 3. SESSION STATE & AUTH ---
if "logged_in" not in st.session_state: st.session_state.logged_in = False
if "username" not in st.session_state: st.session_state.username = ""
if "role" not in st.session_state: st.session_state.role = ""
if "full_name" not in st.session_state: st.session_state.full_name = ""

if not st.session_state.logged_in:
    st.title("🌲 نظام الإدارة الغابوية - تسجيل الدخول")
    with st.form("login_form"):
        username = st.text_input("اسم المستخدم")
        password = st.text_input("كلمة المرور", type="password")
        submit = st.form_submit_button("تسجيل الدخول")
        if submit:
            conn = sqlite3.connect(DB_FILE); c = conn.cursor()
            c.execute("SELECT password, role, full_name FROM users WHERE username=?", (username,))
            user = c.fetchone(); conn.close()
            if user and user[0] == hash_password(password):
                st.session_state.logged_in, st.session_state.username, st.session_state.role, st.session_state.full_name = True, username, user[1], user[2]
                st.rerun()
            else: st.error("اسم المستخدم أو كلمة المرور غير صحيحة.")
    st.stop()

# --- HEADER & LIVE NOTIFICATIONS ---
@st.fragment(run_every=5)
def render_notifications():
    conn = sqlite3.connect(DB_FILE); c = conn.cursor()
    if st.session_state.role in['chef', 'dpanef']:
        c.execute("SELECT sender_user, requisition, timestamp FROM messages WHERE receiver_user='admin' AND is_read=0")
    else:
        c.execute("SELECT sender_user, requisition, timestamp FROM messages WHERE receiver_user=? AND is_read=0", (st.session_state.username,))
    unread_msgs = c.fetchall(); conn.close()
    
    unread_count = len(unread_msgs)
    if "last_unread" not in st.session_state: st.session_state.last_unread = unread_count
    if unread_count > st.session_state.last_unread:
        st.toast("رسالة جديدة!", icon="🔔")
        st.components.v1.html("""<audio autoplay><source src="https://actions.google.com/sounds/v1/alarms/beep_short.ogg" type="audio/ogg"></audio>""", height=0, width=0)
        st.session_state.last_unread = unread_count
    elif unread_count < st.session_state.last_unread: st.session_state.last_unread = unread_count

    if unread_count > 0:
        with st.popover(f"🔔 الإشعارات ({unread_count})"):
            st.write("**الرسائل غير المقروءة:**")
            for msg in unread_msgs: st.info(f"📩 **{msg[0]}** أرسل رسالة حول المطلب **{msg[1]}**\n\n🕒 {msg[2]}")
    else: st.write("🔕 لا توجد إشعارات جديدة")

col_title, col_notif = st.columns([4, 1])
with col_title: st.title("🌲 نظام الإدارة الغابوية")
with col_notif: render_notifications()

# --- SIDEBAR ---
st.sidebar.write(f"**المستخدم:** {st.session_state.full_name}")
role_display = "عنصر فرقة (Element BM)"
if st.session_state.role == 'chef': role_display = "رئيس المركز (Chef de CPF)"
elif st.session_state.role == 'dpanef': role_display = "المديرية الإقليمية (DPANEF)"
st.sidebar.write(f"**الصفة:** {role_display}")
st.sidebar.markdown("---")

if st.session_state.role != 'dpanef':
    with st.sidebar.expander("🔐 تغيير كلمة المرور الخاصة بي"):
        with st.form("change_my_pass"):
            new_pass = st.text_input("كلمة المرور الجديدة", type="password")
            if st.form_submit_button("تحديث كلمة المرور"):
                if new_pass:
                    conn = sqlite3.connect(DB_FILE); c = conn.cursor()
                    c.execute("UPDATE users SET password=?, plain_password=? WHERE username=?", (hash_password(new_pass), new_pass, st.session_state.username))
                    conn.commit(); conn.close(); st.success("تم التحديث بنجاح!")
                else: st.error("أدخل كلمة مرور.")

if st.sidebar.button("تسجيل الخروج", use_container_width=True): st.session_state.logged_in = False; st.rerun()

# --- HELPER FUNCTIONS ---
if "verification_result" not in st.session_state:
    st.session_state.verification_result = None; st.session_state.current_geom = None
    st.session_state.closest_canton_name = ""; st.session_state.gdf = None
    st.session_state.src_bytes = None; st.session_state.src_filename = None
if "redacteurs_list" not in st.session_state: st.session_state.redacteurs_list =[]
if "last_selected_record" not in st.session_state: st.session_state.last_selected_record = None

def create_printable_map(gdf, user_geom, canton_name, requisition=""):
    fig, ax = plt.subplots(figsize=(11, 9), facecolor='white')
    for spine in ax.spines.values(): spine.set_linewidth(2)
    gdf['dist'] = gdf.geometry.distance(user_geom)
    closest_canton = gdf.loc[gdf['dist'].idxmin()]
    closest_canton_geom = closest_canton.geometry
    dist = closest_canton['dist']
    p_user, p_canton = nearest_points(user_geom, closest_canton_geom)
    
    margin = max(400, dist * 0.5) 
    c_x, c_y = user_geom.centroid.x, user_geom.centroid.y
    min_x, max_x = min(c_x, p_canton.x) - margin, max(c_x, p_canton.x) + margin
    min_y, max_y = min(c_y, p_canton.y) - margin, max(c_y, p_canton.y) + margin
    width, height = max_x - min_x, max_y - min_y
    max_dim = max(width, height)
    center_x, center_y = (min_x + max_x) / 2, (min_y + max_y) / 2
    ax.set_xlim(center_x - max_dim/2, center_x + max_dim/2)
    ax.set_ylim(center_y - max_dim/2, center_y + max_dim/2)
    
    gpd.GeoSeries([closest_canton_geom]).plot(ax=ax, color='#2E8B57', alpha=0.2) 
    gpd.GeoSeries([closest_canton_geom]).boundary.plot(ax=ax, color='#1E5631', linewidth=2.5) 
    
    view_size = ax.get_xlim()[1] - ax.get_xlim()[0]
    if view_size <= 1000: grid_step = 200
    elif view_size <= 3000: grid_step = 500
    elif view_size <= 6000: grid_step = 1000
    else: grid_step = 2000
    
    xticks = np.arange(ax.get_xlim()[0] - grid_step, ax.get_xlim()[1] + grid_step, grid_step)
    yticks = np.arange(ax.get_ylim()[0] - grid_step, ax.get_ylim()[1] + grid_step, grid_step)
    xv, yv = np.meshgrid(xticks, yticks)
    ax.plot(xv, yv, marker='+', color='gray', linestyle='none', markersize=8, alpha=0.4)
    ax.xaxis.set_ticks_position('both'); ax.yaxis.set_ticks_position('both')
    ax.tick_params(labeltop=True, labelright=True, labelsize=9, pad=6, colors='black')
    ax.xaxis.set_major_formatter(ticker.StrMethodFormatter('{x:,.0f}'))
    ax.yaxis.set_major_formatter(ticker.StrMethodFormatter('{x:,.0f}'))
    ax.tick_params(axis='y', labelrotation=90); ax.tick_params(axis='x', labelrotation=0)
    
    text_box_style = dict(boxstyle="round,pad=0.4", facecolor="white", edgecolor="#DDDDDD", alpha=0.9)
    req_text = requisition if requisition else "_____"
    
    if user_geom.geom_type in ['Polygon', 'MultiPolygon']:
        gpd.GeoSeries([user_geom]).plot(ax=ax, facecolor='none', edgecolor='blue', linewidth=2.5, zorder=5)
        ax.plot(c_x, c_y, marker='+', color='blue', markersize=8, zorder=5) 
        intersection = closest_canton_geom.intersection(user_geom)
        if intersection.area > 0 and dist == 0:
            gpd.GeoSeries([intersection]).plot(ax=ax, facecolor='none', edgecolor='red', hatch='////', linewidth=1.5, zorder=6)
            area_m2 = intersection.area
            ha, a, ca = int(area_m2 // 10000), int((area_m2 % 10000) // 100), round(area_m2 % 100, 2)
            area_text = f"Superposition:\n{ha} Ha, {a} a, {ca} ca"
            ix, iy = intersection.centroid.x, intersection.centroid.y
            ax.annotate(area_text, xy=(ix, iy), xytext=(ix, iy - (view_size * 0.08)), arrowprops=dict(facecolor='darkred', shrink=0.05, width=1, headwidth=6), color='darkred', fontsize=11, fontweight='bold', ha='center', va='top', bbox=dict(boxstyle="round,pad=0.3", facecolor="white", edgecolor="red", alpha=0.9), zorder=7)
    else:
        ax.plot(c_x, c_y, marker='v', color='black', markersize=10, zorder=5) 
        ax.plot(c_x, c_y-15, marker='o', color='red', markersize=5, zorder=5) 

    ax.text(c_x, c_y + (view_size * 0.05), f"Req: {req_text}", color='black', fontsize=11, fontweight='bold', ha='center', va='bottom', bbox=text_box_style, zorder=6)
    
    if dist > 0:
        ax.annotate('', xy=(p_canton.x, p_canton.y), xytext=(p_user.x, p_user.y), arrowprops=dict(arrowstyle='->,head_width=0.4,head_length=0.6', color='red', lw=2), zorder=4)
        dx, dy = p_canton.x - p_user.x, p_canton.y - p_user.y
        angle = np.degrees(np.arctan2(dy, dx))
        if angle > 90: angle -= 180
        elif angle < -90: angle += 180
        ax.text((p_user.x + p_canton.x) / 2, (p_user.y + p_canton.y) / 2, f"{dist:.2f} m", color='red', fontsize=12, fontweight='bold', ha='center', va='center', rotation=angle, bbox=dict(boxstyle="round,pad=0.2", facecolor="white", edgecolor="none", alpha=0.8), zorder=6)
        length = np.hypot(dx, dy)
        in_x, in_y = p_canton.x + (dx / length) * (view_size * 0.15), p_canton.y + (dy / length) * (view_size * 0.15)
    else:
        in_x, in_y = c_x, c_y + (view_size * 0.15)
        
    display_canton = get_display(arabic_reshaper.reshape(canton_name))
    ax.text(in_x, in_y, f"Domaine Forestier\nCanton {display_canton}", color='#1E5631', fontsize=13, fontweight='bold', ha='center', va='center', bbox=text_box_style, zorder=6)
    ax.set_title(f"Situation de la réquisition N° {req_text} par rapport au domaine forestier", fontsize=16, pad=30, fontweight='bold', color='#222222')
    ax.annotate('N', xy=(0.95, 0.95), xytext=(0.95, 0.88), arrowprops=dict(facecolor='black', edgecolor='none', width=6, headwidth=18), ha='center', va='center', fontsize=16, fontweight='bold', xycoords='axes fraction', zorder=10)
    scale_x, scale_y = ax.get_xlim()[0] + (view_size * 0.05), ax.get_ylim()[0] + (view_size * 0.05)
    ax.text(scale_x + (grid_step/2), scale_y, " ", bbox=dict(boxstyle="square,pad=1.2", facecolor="white", edgecolor="gray", alpha=0.8), zorder=8)
    ax.plot([scale_x, scale_x + grid_step],[scale_y, scale_y], color='black', lw=6, zorder=9)
    ax.plot([scale_x + (grid_step/2), scale_x + grid_step], [scale_y, scale_y], color='white', lw=4, zorder=10) 
    ax.text(scale_x, scale_y + (view_size*0.015), '0', ha='center', fontsize=10, fontweight='bold', zorder=11)
    ax.text(scale_x + (grid_step/2), scale_y + (view_size*0.015), str(int(grid_step/2)), ha='center', fontsize=10, fontweight='bold', zorder=11)
    ax.text(scale_x + grid_step, scale_y + (view_size*0.015), f'{grid_step} m', ha='center', fontsize=10, fontweight='bold', zorder=11)
    
    plt.tight_layout(); buf = io.BytesIO(); plt.savefig(buf, format='png', bbox_inches='tight', dpi=300); buf.seek(0); plt.close(fig)
    return buf

def verify_forest_coordinates(user_geom, map_file_path: str):
    try:
        gdf = gpd.read_file(map_file_path)
        if "Canton" not in gdf.columns: return "خطأ", None, None
        if gdf.crs is None: gdf.set_crs(epsg=26191, inplace=True)
        elif gdf.crs != "EPSG:26191": gdf = gdf.to_crs(epsg=26191)
        
        gdf['dist'] = gdf.geometry.distance(user_geom)
        closest_canton = gdf.loc[gdf['dist'].idxmin()]
        canton_name_str = str(closest_canton['Canton'])
        dist = closest_canton['dist']
        
        if gdf.geometry.contains(user_geom).any(): text_result = f"داخل الملك الغابوي كلياً (Totalement) - كانتون: {canton_name_str}"
        elif gdf.geometry.intersects(user_geom).any(): text_result = f"تداخل جزئي مع الملك الغابوي (Partiellement) - كانتون: {canton_name_str}"
        else: text_result = f"خارج الملك الغابوي (يبعد {dist:.2f}م عن {canton_name_str})"
        return text_result, canton_name_str, gdf
    except Exception as e: return f"خطأ: {str(e)}", None, None


# --- FIX: THE ULTIMATE SAFE HTML MAP GENERATOR (WITH LAYERS) ---
def create_interactive_map(gdf, user_geom=None, custom_zoom=11, all_records_df=None, focus_req_val=None):
    """Generates a base64 HTML iframe. Guarantees LayerControl works and prevents WebSocket crashes."""
    
    # 1. Heavily simplify the map so the browser doesn't choke on 50MB files!
    gdf_simplified = gdf.copy()
    gdf_simplified['geometry'] = gdf_simplified.geometry.simplify(tolerance=5, preserve_topology=True)
    gdf_gps = gdf_simplified.to_crs(epsg=4326)
    
    start_loc =[35.68, -5.32] 
    
    # 2. Calculate proper GPS Centroid from Merchich Nord
    if user_geom:
        c_gps = gpd.GeoSeries([user_geom.centroid], crs="EPSG:26191").to_crs(epsg=4326).iloc[0]
        start_loc =[c_gps.y, c_gps.x]
    elif not gdf_simplified.empty:
        c_gps = gpd.GeoSeries([gdf_simplified.geometry.centroid.iloc[0]], crs="EPSG:26191").to_crs(epsg=4326).iloc[0]
        start_loc =[c_gps.y, c_gps.x]

    # 3. Create the Map
    m = folium.Map(location=start_loc, zoom_start=custom_zoom, control_scale=True)
    
    # Base Tiles
    folium.TileLayer('OpenStreetMap', name='OpenStreetMap').add_to(m)
    folium.TileLayer(tiles='https://mt1.google.com/vt/lyrs=s&x={x}&y={y}&z={z}', attr='Google', name='Google Satellite', overlay=False).add_to(m)
    folium.TileLayer(tiles='https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}', attr='Esri', name='Esri World Imagery', overlay=False).add_to(m)

    # 4. Add Domain Forestier (With Popups)
    available_fields = [col for col in['Canton', 'Superficie', 'Stade', 'Area'] if col in gdf_simplified.columns]
    folium.GeoJson(
        gdf_gps, 
        name="Domaine Forestier",
        style_function=lambda feature: {'fillColor': '#2E8B57', 'color': 'black', 'weight': 2, 'fillOpacity': 0.3},
        popup=folium.GeoJsonPopup(fields=available_fields) if available_fields else None
    ).add_to(m)
    
    # 5. Add ALL Requisitions Layer (For Global Map)
    if all_records_df is not None and not all_records_df.empty:
        req_layer = folium.FeatureGroup(name="Réquisitions مسجلة")
        for idx, row in all_records_df.iterrows():
            req = str(row['requisition'])
            if focus_req_val and req == focus_req_val: continue 
            wkt_str = row.get('geom_wkt')
            try:
                if wkt_str and pd.notna(wkt_str): geom = wkt.loads(wkt_str)
                else: geom = Point(row['x'], row['y'])
                geom_gps = gpd.GeoDataFrame(geometry=[geom], crs="EPSG:26191").to_crs(epsg=4326)
                if geom.geom_type == 'Point':
                    folium.Marker([geom_gps.geometry.iloc[0].y, geom_gps.geometry.iloc[0].x], tooltip=f"Req: {req}", icon=folium.Icon(color="blue", icon="info-sign")).add_to(req_layer)
                else:
                    folium.GeoJson(geom_gps, tooltip=f"Req: {req}", style_function=lambda x: {'fillColor': 'blue', 'color': 'blue', 'weight': 2, 'fillOpacity': 0.5}).add_to(req_layer)
            except: pass
        req_layer.add_to(m)

    # 6. Add User Search Target
    if user_geom:
        user_gdf_gps = gpd.GeoDataFrame(geometry=[user_geom], crs="EPSG:26191").to_crs(epsg=4326)
        if user_geom.geom_type == 'Point': 
            folium.Marker([c_gps.y, c_gps.x], tooltip="موقع البحث", icon=folium.Icon(color="red")).add_to(m)
        else: 
            folium.GeoJson(user_gdf_gps, name="موقع البحث", tooltip="موقع البحث", style_function=lambda x: {'fillColor': 'red', 'color': 'red', 'weight': 2, 'fillOpacity': 0.5}).add_to(m)
    
    # 7. ADD LAYER CONTROL AT THE VERY END (CRITICAL FIX)
    folium.LayerControl(position='topright').add_to(m)
    
    # Render to crash-proof Base64 Iframe
    html_data = m.get_root().render()
    b64 = base64.b64encode(html_data.encode('utf-8')).decode('utf-8')
    return f'<iframe src="data:text/html;base64,{b64}" width="100%" height="750px" style="border:none; border-radius: 10px;" allowfullscreen></iframe>'


def generate_fiche_technique(data, map_image_buffer):
    doc = Document()
    for section in doc.sections:
        section.orientation = WD_ORIENT.LANDSCAPE; section.page_width, section.page_height = Inches(11.69), Inches(8.27) 
        section.top_margin, section.bottom_margin = Inches(0.25), Inches(0.25)
        section.left_margin, section.right_margin = Inches(0.4), Inches(0.4)
    style = doc.styles['Normal']; style.font.name, style.font.size = 'Garamond', Pt(10)
    style.paragraph_format.space_after = Pt(2) 
    table = doc.add_table(rows=1, cols=2)
    table.autofit = False; table.columns[0].width, table.columns[1].width = Inches(6.0), Inches(4.5) 
    cell_left, cell_right = table.cell(0, 0), table.cell(0, 1)
    def add_p(cell, text="", bold=False, underline=False, align=None, font_size=10):
        p = cell.add_paragraph(); p.paragraph_format.space_after, p.paragraph_format.space_before = Pt(2), Pt(0)
        if align: p.alignment = align
        if text: run = p.add_run(text); run.font.name, run.font.size = 'Garamond', Pt(font_size); run.bold, run.underline = bold, underline
        return p

    add_p(cell_left, "DRANEF : TTA\nDPANEF : Tétouan\nCPF : Mdiq-Fnideq\nBM : Mdiq-Fnideq", bold=True)
    add_p(cell_left, f"N°..................... ,\t\t\t\t\t\tLe : {data.get('date_now')}")
    add_p(cell_left, "- RÉQUISITION DE LA DÉLIMITATION OU D’IMMATRICULATION -", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_p(cell_left, "- FICHE DE RECONNAISSANCE -", bold=True, underline=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_p(cell_left, f"L’immeuble foncier dit : {data.get('nom_immeuble')}")
    p = add_p(cell_left, "Objet de la réquisition N° : "); p.add_run(data.get('requisition')).bold = True
    p = add_p(cell_left, "Bulletin officiel N° : "); p.add_run(data.get('bulletin_officiel')).bold = True
    p = add_p(cell_left, "A la demande de : "); p.add_run(data.get('nom_demandeur')).bold = True
    add_p(cell_left, "Visité par la commission de bornage : \nPrésente les caractéristiques suivantes :")
    add_p(cell_left, "1°) TYPE : -", underline=True)
    add_p(cell_left, "2°) SITUATION ADMINISTRATIVE ET FORESTIÈRE :", underline=True)
    add_p(cell_left, f"    - Commune Rurale de : {data.get('commune')}   Cercle de : {data.get('cercle')}   Caïdat de : {data.get('caidat')}")
    add_p(cell_left, f"    - Forêt : {data.get('foret')}, BM : M’diq-Fnideq, Canton {data.get('canton')}")
    add_p(cell_left, f"      Périmètre de : {data.get('perimetre')} , Lieu dit : {data.get('lieu_dit')}")
    add_p(cell_left, f"      Coordonnées Lambert X : {data.get('x')}; Y : {data.get('y')} sur carte {data.get('carte')} au {data.get('echelle')}")
    add_p(cell_left, f"      Superficie déclarée : {data.get('superficie_dec')} , Superficie bornée : {data.get('superficie')}")
    add_p(cell_left, f"      Stade de délimitation de la foret la plus proche : {data.get('stade_delimitation')}")
    add_p(cell_left, f"      Passage de la commission de délimitation définitive : {data.get('passage_commission')}")
    p = add_p(cell_left, "      N° de la borne la plus proche : "); p.add_run(data.get('borne_proche')).bold = True
    add_p(cell_left, "3°) DESCRIPTION DE L’IMMEUBLE :", underline=True)
    add_p(cell_left, f"    - Distance par rapport à la forêt : Chevauche {data.get('chevauchement')} avec le Canton {data.get('canton')} , Forêt {data.get('foret')}")
    add_p(cell_left, f"    - Description : {data.get('description')}")
    add_p(cell_left, "4°) INTERVENTION FORESTIERE :", underline=True)
    add_p(cell_left, f"    - Reboisement (superficie et date de réalisation) : {data.get('reboisement')}")
    add_p(cell_left, f"    - Equipement (piste, tranchée pare-feu, etc.) : {data.get('equipement')}")
    add_p(cell_left, f"    - Exploitation (superficie et dates) : {data.get('exploitation')}")
    add_p(cell_left, f"    - P.V. dressés : {data.get('pv_dresses')}")
    add_p(cell_left, "5°) ACTES DE PROPRIÉTÉ EN PRÉSENCE :", underline=True)
    add_p(cell_left, f"    - Présenté par le requérant : {data.get('actes_propriete')}")
    add_p(cell_left, "6°) EMPIÈTEMENT DE LA RÉQUISITION :", underline=True)
    emp = data.get('empietement')
    cb_tot, cb_par, cb_hor = ("☑" if emp == "Totalement" else "☐", "☑" if emp == "Partiellement" else "☐", "☑" if emp == "Hors Domaine" else "☐")
    add_p(cell_left, f"      {cb_tot} Totalement        {cb_par} Partiellement        {cb_hor} Hors Domaine")
    add_p(cell_left, "\nPlan de situation :")
    if map_image_buffer:
        p_img = cell_right.add_paragraph(); p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.add_run().add_picture(map_image_buffer, width=Inches(4.2)) 
    add_p(cell_right, "\n7°) CONCLUSION ET ÉLÉMENT DIVERS :", underline=True)
    add_p(cell_right, f"    - Établie par : L’element de brigade mobile : {data.get('redacteurs')}")
    add_p(cell_right, f"\nEn date du : {data.get('date_now')}", bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT)
    add_p(cell_right, "_" * 50, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_p(cell_right, "N°             /CPF/MF                                        M’diq, Le ", bold=True)
    p = add_p(cell_right, "\nCopie conforme transmise à\n", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    p.runs[0].italic, p.add_run("Mr le Directeur Provincial de l’ANEF de TETOUAN").bold = True, True
    p.runs[1].underline = True
    add_p(cell_right, "\n« Pour information, en ayant l’honneur de vous informer que Ce Centre émet un avis .................... ».", align=WD_ALIGN_PARAGRAPH.CENTER, font_size=9)
    doc_io = io.BytesIO(); doc.save(doc_io); doc_io.seek(0)
    return doc_io

MY_MAP_FILE = "forest_limits/M'diq.shp"

# --- 5. TABS ---
# FIX: EQUAL TABS FOR EVERYONE TO PREVENT DOM CRASHES
tab_titles =["🌍 الخريطة الشاملة", "🔍 التحقق والإضافة", "🗄️ قاعدة البيانات والأرشيف", "💬 المراسلات", "📊 الإحصائيات (Dashboard)", "⚙️ إدارة النظام (Admin)"]
tabs = st.tabs(tab_titles)
tab1, tab2, tab3, tab4, tab5, tab6 = tabs[0], tabs[1], tabs[2], tabs[3], tabs[4], tabs[5]

# ==========================================
# TAB 1: GLOBAL MAP
# ==========================================
with tab1:
    st.subheader("🌍 الخريطة الشاملة للمطالب (Carte Globale)")
    conn = sqlite3.connect(DB_FILE)
    if st.session_state.role in ['chef', 'dpanef']: df_global = pd.read_sql_query("SELECT requisition, geom_wkt, x, y FROM records", conn)
    else: df_global = pd.read_sql_query(f"SELECT requisition, geom_wkt, x, y FROM records WHERE created_by='{st.session_state.username}'", conn)
    conn.close()

    col_search1, col_search2 = st.columns(2)
    with col_search1:
        with st.container(border=True):
            st.write("**🔍 بحث وتكبير نحو مطلب مسجل:**")
            req_list = df_global['requisition'].dropna().unique().tolist()
            search_req_map = st.selectbox("اختر المطلب (Dossier):",["-- الكل (Vue Globale) --"] + req_list)
            btn_req_search = st.button("📍 عرض المطلب على الخريطة")
        
    with col_search2:
        with st.container(border=True):
            st.write("**🔍 بحث سريع بإحداثيات جديدة (بدون حفظ):**")
            cx, cy = st.columns(2)
            with cx: search_x = st.number_input("X (Merchich Nord)", value=350000.0, key="sx")
            with cy: search_y = st.number_input("Y (Merchich Nord)", value=400000.0, key="sy")
            btn_xy_search = st.button("📍 عرض الإحداثيات على الخريطة")

    if "map_focus" not in st.session_state: st.session_state.map_focus = None
    if btn_req_search and search_req_map != "-- الكل (Vue Globale) --":
        st.session_state.map_focus = {'type': 'req', 'val': search_req_map}
    elif btn_req_search: st.session_state.map_focus = None
    if btn_xy_search: st.session_state.map_focus = {'type': 'xy', 'x': search_x, 'y': search_y}

    try:
        gdf_forest = gpd.read_file(MY_MAP_FILE)
        if gdf_forest.crs and gdf_forest.crs != "EPSG:26191": gdf_forest = gdf_forest.to_crs(epsg=26191)
        
        focus_geom = None
        zoom_level = 11
        focus_req_val = None
        
        if st.session_state.map_focus:
            if st.session_state.map_focus['type'] == 'req':
                focus_req_val = st.session_state.map_focus['val']
                target_row = df_global[df_global['requisition'] == focus_req_val].iloc[0]
                if target_row['geom_wkt'] and pd.notna(target_row['geom_wkt']): focus_geom = wkt.loads(target_row['geom_wkt'])
                else: focus_geom = Point(target_row['x'], target_row['y'])
                zoom_level = 16 
            elif st.session_state.map_focus['type'] == 'xy':
                focus_geom = Point(st.session_state.map_focus['x'], st.session_state.map_focus['y'])
                zoom_level = 16 

        html_map = create_interactive_map(gdf_forest, user_geom=focus_geom, custom_zoom=zoom_level, all_records_df=df_global, focus_req_val=focus_req_val)
        st.markdown(html_map, unsafe_allow_html=True)
    except Exception as e: st.warning(f"لا يمكن تحميل الخريطة. ({e})")

# ==========================================
# TAB 2: VERIFY AND ADD TO DATABASE 
# ==========================================
with tab2:
    st.subheader("1. إدخال الإحداثيات والتحقق (Entrée des coordonnées)")
    geom_mode = st.radio("طريقة إدخال الإحداثيات (Méthode d'entrée):",["نقطة (Point X, Y)", "إكسيل (Excel Polygon)", "ملف (Shapefile/GeoJSON)", "WKT (نص)"], horizontal=True)
    user_geom = None
    
    if geom_mode == "نقطة (Point X, Y)":
        c1, c2 = st.columns(2)
        x_input = c1.number_input("X (Merchich Nord)", value=350000.0, format="%.2f")
        y_input = c2.number_input("Y (Merchich Nord)", value=400000.0, format="%.2f")
        user_geom = Point(x_input, y_input)
        st.session_state.src_bytes = None; st.session_state.src_filename = None
        
    elif geom_mode == "إكسيل (Excel Polygon)":
        st.info("قم برفع ملف Excel. يجب أن يكون: العمود الأول (الاسم/Borne)، العمود الثاني (X)، العمود الثالث (Y).")
        file = st.file_uploader("رفع ملف Excel", type=['xlsx', 'csv'])
        if file:
            try:
                df = pd.read_excel(file) if file.name.endswith('xlsx') else pd.read_csv(file)
                x_str = df.iloc[:, 1].astype(str).str.replace(',', '.')
                y_str = df.iloc[:, 2].astype(str).str.replace(',', '.')
                x_coords = pd.to_numeric(x_str, errors='coerce')
                y_coords = pd.to_numeric(y_str, errors='coerce')
                temp_df = pd.DataFrame({'x': x_coords, 'y': y_coords}).dropna()
                coords = list(zip(temp_df['x'], temp_df['y']))
                if len(coords) >= 3:
                    user_geom = Polygon(coords)
                    st.success(f"✅ تم تشكيل المضلع بنجاح ({len(coords)} نقطة).")
                    st.session_state.src_bytes = file.getvalue(); st.session_state.src_filename = file.name
                else: st.error("المضلع يحتاج إلى 3 نقاط صحيحة على الأقل. تأكد من أن (X) في العمود الثاني و (Y) في العمود الثالث.")
            except Exception as e: st.error(f"خطأ في قراءة الملف: {e}")
                
    elif geom_mode == "ملف (Shapefile/GeoJSON)":
        st.info("بالنسبة لـ Shapefile، يرجى رفع جميع الملفات المرافقة (.shp, .shx, .dbf, .prj) دفعة واحدة.")
        files = st.file_uploader("رفع الملفات (Upload Files)", accept_multiple_files=True)
        if files:
            temp_dir = tempfile.mkdtemp()
            main_file = None
            for f in files:
                path = os.path.join(temp_dir, f.name)
                with open(path, "wb") as out: out.write(f.getbuffer())
                if f.name.endswith(('.shp', '.geojson', '.kml')): main_file = path
            if main_file:
                try:
                    gdf_uploaded = gpd.read_file(main_file)
                    if gdf_uploaded.crs and gdf_uploaded.crs != "EPSG:26191": gdf_uploaded = gdf_uploaded.to_crs(epsg=26191)
                    user_geom = gdf_uploaded.geometry.iloc[0]
                    st.success("✅ تم قراءة الملف الجغرافي بنجاح.")
                    zip_buffer = io.BytesIO()
                    with zipfile.ZipFile(zip_buffer, "w") as zf:
                        for f in files: zf.writestr(f.name, f.getbuffer())
                    st.session_state.src_bytes = zip_buffer.getvalue(); st.session_state.src_filename = "shapefile_archive.zip"
                except Exception as e: st.error(f"خطأ في قراءة الملف: {e}")
            else: st.warning("يرجى رفع الملف الرئيسي (.shp أو .geojson أو .kml).")
                
    elif geom_mode == "WKT (نص)":
        wkt_str = st.text_area("أدخل الإحداثيات بصيغة WKT:")
        if wkt_str:
            try:
                user_geom = wkt.loads(wkt_str)
                st.success("✅ تم قراءة WKT بنجاح.")
                st.session_state.src_bytes = None; st.session_state.src_filename = None
            except: st.error("صيغة WKT غير صحيحة.")

    st.markdown('<div class="btn-green">', unsafe_allow_html=True)
    if st.button("🔍 تحقق من الموقع"):
        if not os.path.exists(MY_MAP_FILE): st.error(f"⚠️ لم يتم العثور على ملف الخريطة: {MY_MAP_FILE}")
        elif user_geom is None: st.error("⚠️ الرجاء إدخال الإحداثيات أولاً.")
        else:
            with st.spinner('جاري التحليل إنشاء الخرائط...'):
                result, c_name, loaded_gdf = verify_forest_coordinates(user_geom, MY_MAP_FILE)
                st.session_state.verification_result = result
                st.session_state.current_geom = user_geom 
                st.session_state.closest_canton_name, st.session_state.gdf = c_name, loaded_gdf
    st.markdown('</div>', unsafe_allow_html=True)

    if st.session_state.verification_result and st.session_state.current_geom:
        st.info(f"**النتيجة / Distance:** {st.session_state.verification_result}")
        if st.session_state.gdf is not None:
            st.subheader("🗺️ الموقع على الخريطة التفاعلية")
            html_map = create_interactive_map(st.session_state.gdf, st.session_state.current_geom, custom_zoom=16)
            st.markdown(html_map, unsafe_allow_html=True)
            
        st.subheader("2. إدخال المعطيات وحفظها في قاعدة البيانات")
        c1, c2 = st.columns(2)
        with c1:
            requisition = st.text_input("Réquisition (رقم المطلب)")
            nom_immeuble = st.text_input("Nom de l'immeuble")
            nom_demandeur = st.text_input("Nom du demandeur")
            type_bornage = st.selectbox("Type de bornage", ["BI", "BC"])
            num_corr = st.number_input("N° de la correspondance", step=1, min_value=0)
            ref_rep = st.number_input("REF de la reponse du centre", step=1, min_value=0)
        with c2:
            bulletin_officiel = st.text_input("Bulletin officiel")
            superficie = st.text_input("Superficie")
            date_operation = st.date_input("Date de l'operation")
            type_dropdown = st.selectbox("Type",["sans coordonnées", "Coordonnées centre", "tableaux de calcule de contenance"])
            date_corr = st.date_input("Date (Correspondance)")
            date_rep = st.date_input("Date (Reponse)")
        
        st.markdown('<div class="btn-green">', unsafe_allow_html=True)
        if st.button("💾 حفظ في قاعدة البيانات"):
            conn = sqlite3.connect(DB_FILE); c = conn.cursor()
            geom_wkt = st.session_state.current_geom.wkt
            centroid_x, centroid_y = st.session_state.current_geom.centroid.x, st.session_state.current_geom.centroid.y
            c.execute("""INSERT INTO records (requisition, nom_immeuble, bulletin_officiel, nom_demandeur, type_bornage, date_operation, superficie, x, y, num_correspondance, date_correspondance, ref_reponse, date_reponse, distance, type, created_by, geom_wkt, source_file, source_file_name) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""", (requisition, nom_immeuble, bulletin_officiel, nom_demandeur, type_bornage, str(date_operation), superficie, centroid_x, centroid_y, num_corr, str(date_corr), ref_rep, str(date_rep), st.session_state.verification_result, type_dropdown, st.session_state.username, geom_wkt, st.session_state.src_bytes, st.session_state.src_filename))
            conn.commit(); conn.close()
            st.success("✅ تم الحفظ بنجاح!")
        st.markdown('</div>', unsafe_allow_html=True)

        st.write("---")
        st.write("**📄 توليد الخريطة الكارطوغرافية للطباعة (Aperçu / Preview):**")
        if st.session_state.gdf is not None:
            img_buffer = create_printable_map(st.session_state.gdf, st.session_state.current_geom, st.session_state.closest_canton_name, requisition)
            st.image(img_buffer, caption="Aperçu de la carte", use_container_width=True)
            img_buffer.seek(0)
            custom_download_button("📥 تحميل الخريطة (Télécharger PNG)", img_buffer.getvalue(), f"Carte_{requisition}_{st.session_state.closest_canton_name}.png", "image/png")

# ==========================================
# TAB 3: DATABASE & ARCHIVE
# ==========================================
with tab3:
    st.subheader("🗄️ إدارة قاعدة البيانات والأرشيف الرقمي")
    conn = sqlite3.connect(DB_FILE)
    
    if st.session_state.role in ['chef', 'dpanef']: df_records = pd.read_sql_query("SELECT * FROM records", conn)
    else: df_records = pd.read_sql_query(f"SELECT * FROM records WHERE created_by='{st.session_state.username}'", conn)
        
    df_fiche = pd.read_sql_query("SELECT * FROM fiche_technique", conn)
    if st.session_state.role not in ['chef', 'dpanef']: df_fiche = df_fiche[df_fiche['record_id'].isin(df_records['id'])]
    
    if not df_records.empty:
        # SMART GREEN HIGHLIGHTING WITH BLACK TEXT
        def highlight_green(s):
            is_inside = s['distance'].__contains__("داخل") or s['distance'].__contains__("تداخل جزئي")
            return['background-color: #a8e6cf; color: black; font-weight: bold;' if is_inside else '' for v in s]

        c1, c2 = st.columns(2)
        with c1: search_q = st.text_input("🔍 بحث برقم المطلب (Réquisition) أو المراسلة:")
        with c2: 
            st.write("")
            show_only_inside = st.checkbox("✅ عرض الملفات المتداخلة مع الملك الغابوي فقط")
        
        if search_q:
            df_records = df_records[(df_records['requisition'].str.contains(search_q, case=False, na=False)) | 
                                    (df_records['num_correspondance'].astype(str).str.contains(search_q, na=False))]
        if show_only_inside:
            df_records = df_records[df_records['distance'].str.contains("داخل|تداخل جزئي", na=False)]
            
        df_fiche = df_fiche[df_fiche['record_id'].isin(df_records['id'])]
        df_records.insert(0, 'الترتيب', range(1, len(df_records) + 1))
        
        query_join = "SELECT r.*, f.redacteurs, f.commune, f.cercle, f.caidat, f.foret, f.lieu_dit, f.carte, f.echelle, f.superficie_dec, f.stade_delimitation, f.passage_commission, f.borne_proche, f.chevauchement, f.description, f.reboisement, f.equipement, f.exploitation, f.pv_dresses, f.actes_propriete, f.empietement, f.date_doc FROM records r LEFT JOIN fiche_technique f ON r.id = f.record_id"
        if st.session_state.role not in ['chef', 'dpanef']: query_join += f" WHERE r.created_by='{st.session_state.username}'"
        df_joined_full = pd.read_sql_query(query_join, conn)
        
        if search_q: df_joined_full = df_joined_full[(df_joined_full['requisition'].str.contains(search_q, case=False, na=False)) | (df_joined_full['num_correspondance'].astype(str).str.contains(search_q, na=False))]
        if show_only_inside: df_joined_full = df_joined_full[df_joined_full['distance'].str.contains("داخل|تداخل جزئي", na=False)]
        
        df_joined_full.insert(0, 'الترتيب', range(1, len(df_joined_full) + 1))
        
        export_joined = df_joined_full.drop(columns=['geom_wkt', 'source_file'], errors='ignore')
        export_records = df_records.drop(columns=['geom_wkt', 'source_file'], errors='ignore')
        
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine='openpyxl') as writer: 
            export_joined.to_excel(writer, index=False, sheet_name='Vue_Globale')
            export_records.to_excel(writer, index=False, sheet_name='Données_Base')
            df_fiche.to_excel(writer, index=False, sheet_name='Fiche_Technique')
        custom_download_button("📥 تحميل قاعدة البيانات كملف Excel", buffer.getvalue(), f"DB_{datetime.now().strftime('%Y-%m-%d')}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        
        st.markdown("---")
        view_choice = st.radio("👀 عرض الجداول (Toggle View):",["الجدول الرئيسي (المعطيات الأساسية)", "جدول الفيش التقني", "الجدول الشامل المدمج"], horizontal=True)
        
        if view_choice == "الجدول الرئيسي (المعطيات الأساسية)":
            if st.session_state.role == 'dpanef': st.dataframe(export_records.style.apply(highlight_green, axis=1), hide_index=True)
            else:
                edited_df_rec = st.data_editor(export_records.style.apply(highlight_green, axis=1), num_rows="dynamic", hide_index=True)
                if st.button("🔄 حفظ التعديلات في الجدول"):
                    edited_df_rec = edited_df_rec.drop(columns=['الترتيب'], errors='ignore')
                    edited_df_rec['geom_wkt'] = df_records['geom_wkt']; edited_df_rec['source_file'] = df_records['source_file']
                    edited_df_rec.to_sql('records', conn, if_exists='replace', index=False)
                    st.success("تم التحديث!"); st.rerun()
                
        elif view_choice == "جدول الفيش التقني":
            if st.session_state.role == 'dpanef': st.dataframe(df_fiche, hide_index=True)
            else:
                edited_df_fiche = st.data_editor(df_fiche, num_rows="dynamic", hide_index=True)
                if st.button("🔄 حفظ التعديلات في الجدول"):
                    edited_df_fiche.to_sql('fiche_technique', conn, if_exists='replace', index=False)
                    st.success("تم التحديث!"); st.rerun()
        else:
            st.dataframe(export_joined.style.apply(highlight_green, axis=1), hide_index=True)

        st.markdown("---")
        st.subheader("📄 الأرشيف وتوليد الفيش التقني")
        options = {f"Réquisition: {row['requisition']} | Immeuble: {row['nom_immeuble']}": row for idx, row in df_records.iterrows()}
        selected_record_key = st.selectbox("📌 اختر الملف:",["-- اختر ملفاً --"] + list(options.keys()))
        
        if selected_record_key != "-- اختر ملفاً --":
            selected_data = options[selected_record_key]
            rec_id, req_name = selected_data['id'], selected_data['requisition']

            st.write("📂 **الأرشيف الرقمي (Archive Numérique):**")
            c = conn.cursor()
            c.execute("SELECT scanned_fiche, source_file, source_file_name FROM records WHERE id=?", (rec_id,))
            fetch_archive = c.fetchone()
            scan_path, src_blob, src_name = fetch_archive[0] if fetch_archive else None, fetch_archive[1] if fetch_archive else None, fetch_archive[2] if fetch_archive else None
            
            if src_blob and src_name: custom_download_button("📥 تحميل الملف الجغرافي الأصلي (Télécharger Source)", src_blob, f"{req_name}_{src_name}")
            if scan_path and os.path.exists(scan_path):
                st.success("يوجد فيش تقني مؤرشف مسبقاً لهذا المطلب.")
                with open(scan_path, "rb") as file: custom_download_button("📥 تحميل الفيش المؤرشف (Télécharger Scan)", file.read(), os.path.basename(scan_path), "application/pdf")
            
            if st.session_state.role != 'dpanef':
                uploaded_file = st.file_uploader("رفع الفيش التقني الموقع (Upload Signed PDF/Image)", type=["pdf", "png", "jpg", "jpeg"])
                if uploaded_file is not None:
                    if st.button("💾 حفظ الملف في الأرشيف"):
                        file_ext = uploaded_file.name.split('.')[-1]
                        save_path = f"uploads/scans/Req_{req_name}_{datetime.now().strftime('%Y%m%d%H%M')}.{file_ext}"
                        with open(save_path, "wb") as f: f.write(uploaded_file.getbuffer())
                        c.execute("UPDATE records SET scanned_fiche=? WHERE id=?", (save_path, rec_id))
                        conn.commit(); st.success("تم حفظ الملف بنجاح!"); st.rerun()

            st.write("---")
            st.write("📝 **توليد الفيش التقني (Générer Fiche Technique):**")
            c.execute("SELECT * FROM fiche_technique WHERE record_id = ?", (rec_id,))
            saved_fiche = c.fetchone()
            
            def_redacteurs = saved_fiche[2].split(", ") if saved_fiche and saved_fiche[2] else[]
            def_comm, def_cerc, def_caid = (saved_fiche[3] if saved_fiche else "M'diq"), (saved_fiche[4] if saved_fiche else "Tétouan"), (saved_fiche[5] if saved_fiche else "")
            def_for  = saved_fiche[6].split(" & ") if saved_fiche and saved_fiche[6] else ["Anjra Nord"]
            def_lieu, def_cart, def_ech = (saved_fiche[7] if saved_fiche else ""), (saved_fiche[8] if saved_fiche else "Tétouan"), (saved_fiche[9] if saved_fiche else "1/50000")
            def_sup, def_stad = (saved_fiche[10] if saved_fiche else ""), (saved_fiche[11] if saved_fiche else "Délimitation définitive")
            def_pass, def_born, def_chev = (saved_fiche[12] if saved_fiche else "Oui"), (saved_fiche[13] if saved_fiche else ""), (saved_fiche[14] if saved_fiche else "Non")
            def_desc, def_reb, def_equi = (saved_fiche[15] if saved_fiche else ""), (saved_fiche[16] if saved_fiche else "Néant"), (saved_fiche[17] if saved_fiche else "Néant")
            def_expl, def_pv, def_act, def_emp = (saved_fiche[18] if saved_fiche else "Néant"), (saved_fiche[19] if saved_fiche else "Néant"), (saved_fiche[20] if saved_fiche else "Néant"), (saved_fiche[21] if saved_fiche else "Hors Domaine")
            
            dist_val = selected_data['distance']
            if "داخل" in dist_val or "Totalement" in dist_val: auto_emp = "Totalement"
            elif "تداخل جزئي" in dist_val or "Partiellement" in dist_val: auto_emp = "Partiellement"
            else: auto_emp = "Hors Domaine"
            if not saved_fiche: def_emp = auto_emp

            if st.session_state.last_selected_record != selected_record_key:
                st.session_state.redacteurs_list = def_redacteurs
                st.session_state.last_selected_record = selected_record_key

            col_r1, col_r2 = st.columns([3, 1])
            with col_r1: new_redacteur = st.text_input("Ajouter un rédacteur", disabled=(st.session_state.role == 'dpanef'))
            with col_r2:
                st.write("") 
                if st.session_state.role != 'dpanef' and st.button("➕ Ajouter Rédacteur"):
                    if new_redacteur and new_redacteur not in st.session_state.redacteurs_list:
                        st.session_state.redacteurs_list.append(new_redacteur); st.rerun()
            redacteurs_str = ", ".join(st.session_state.redacteurs_list) if st.session_state.redacteurs_list else "Aucun rédacteur"

            c1, c2, c3 = st.columns(3)
            with c1:
                commune, cercle, caidat = st.text_input("Commune Rurale", value=def_comm), st.text_input("Cercle", value=def_cerc), st.text_input("Caïdat", value=def_caid)
                foret_str = " & ".join(st.multiselect("Forêt",["Anjra Nord", "Al haouz"], default=def_for))
                lieu_dit, carte_nom = st.text_input("Lieu dit", value=def_lieu), st.text_input("Sur carte", value=def_cart)
            with c2:
                echelle, superficie_dec = st.text_input("Échelle", value=def_ech), st.text_input("Superficie déclarée", value=def_sup)
                stade_list =["Délimitation provisoire", "En cours de délmitation définitive", "Délimitation définitive", "Homologué", "Titre foncier"]
                stade_delim = st.selectbox("Stade de délimitation", stade_list, index=stade_list.index(def_stad) if def_stad in stade_list else 2)
                passage_comm = st.selectbox("Passage commission",["Oui", "Non"], index=0 if def_pass=="Oui" else 1)
                borne_proche, chev_list = st.text_input("N° borne proche", value=def_born),["Totalement", "Partiellement", "Non"]
                chevauchement = st.selectbox("Chevauchement", chev_list, index=chev_list.index(def_chev) if def_chev in chev_list else 2)
            with c3:
                description = st.text_area("Description", value=def_desc)
                reboisement, equipement = st.text_input("Reboisement", value=def_reb), st.text_input("Equipement", value=def_equi)
                exploitation, pv_dresses = st.text_input("Exploitation", value=def_expl), st.text_input("P.V. dressés", value=def_pv)
                actes_prop, emp_list = st.text_input("Actes", value=def_act), ["Hors Domaine", "Partiellement", "Totalement"]
                empietement = st.selectbox("Empiètement", emp_list, index=emp_list.index(def_emp) if def_emp in emp_list else 0)
                date_doc = st.date_input("Date")

            st.markdown('<div class="btn-blue">', unsafe_allow_html=True)
            if st.button("💾 حفظ البيانات و ⚙️ توليد المستند (Générer Word)"):
                with st.spinner('جاري إنشاء المستند...'):
                    if st.session_state.role != 'dpanef':
                        c = conn.cursor()
                        if saved_fiche: c.execute("""UPDATE fiche_technique SET redacteurs=?, commune=?, cercle=?, caidat=?, foret=?, lieu_dit=?, carte=?, echelle=?, superficie_dec=?, stade_delimitation=?, passage_commission=?, borne_proche=?, chevauchement=?, description=?, reboisement=?, equipement=?, exploitation=?, pv_dresses=?, actes_propriete=?, empietement=?, date_doc=? WHERE record_id=?""", (redacteurs_str, commune, cercle, caidat, foret_str, lieu_dit, carte_nom, echelle, superficie_dec, stade_delim, passage_comm, borne_proche, chevauchement, description, reboisement, equipement, exploitation, pv_dresses, actes_prop, empietement, date_doc.strftime('%d/%m/%Y'), rec_id))
                        else: c.execute("""INSERT INTO fiche_technique (record_id, redacteurs, commune, cercle, caidat, foret, lieu_dit, carte, echelle, superficie_dec, stade_delimitation, passage_commission, borne_proche, chevauchement, description, reboisement, equipement, exploitation, pv_dresses, actes_propriete, empietement, date_doc) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", (rec_id, redacteurs_str, commune, cercle, caidat, foret_str, lieu_dit, carte_nom, echelle, superficie_dec, stade_delim, passage_comm, borne_proche, chevauchement, description, reboisement, equipement, exploitation, pv_dresses, actes_prop, empietement, date_doc.strftime('%d/%m/%Y')))
                        conn.commit()
                    
                    wkt_str = selected_data.get('geom_wkt')
                    if wkt_str and pd.notna(wkt_str): saved_geom = wkt.loads(wkt_str)
                    else: saved_geom = Point(selected_data['x'], selected_data['y'])
                        
                    _, canton_name_str, loaded_gdf = verify_forest_coordinates(saved_geom, MY_MAP_FILE)
                    img_buffer = create_printable_map(loaded_gdf, saved_geom, canton_name_str, selected_data['requisition']) if loaded_gdf is not None else None
                    
                    doc_data = {
                        'requisition': str(selected_data['requisition']), 'nom_immeuble': str(selected_data['nom_immeuble']), 'bulletin_officiel': str(selected_data['bulletin_officiel']), 'nom_demandeur': str(selected_data['nom_demandeur']), 'superficie': str(selected_data['superficie']), 'x': str(selected_data['x']), 'y': str(selected_data['y']), 'canton': canton_name_str, 'commune': commune, 'cercle': cercle, 'caidat': caidat, 'foret': foret_str, 'perimetre': "M'diq", 'lieu_dit': lieu_dit, 'carte': carte_nom, 'echelle': echelle, 'superficie_dec': superficie_dec, 'stade_delimitation': stade_delim, 'passage_commission': passage_comm, 'borne_proche': borne_proche, 'chevauchement': chevauchement, 'description': description, 'reboisement': reboisement, 'equipement': equipement, 'exploitation': exploitation, 'pv_dresses': pv_dresses, 'actes_propriete': actes_prop, 'empietement': empietement, 'redacteurs': redacteurs_str, 'date_now': date_doc.strftime('%d/%m/%Y')
                    }
                    word_file = generate_fiche_technique(doc_data, img_buffer)
                    if st.session_state.role != 'dpanef': st.success("✅ تم الحفظ وتجهيز المستند بنجاح!")
                    else: st.success("✅ تم تجهيز المستند للقراءة!")
                    custom_download_button("📥 تحميل الفيش التقني (Word .docx)", word_file.getvalue(), f"Fiche_Reconnaissance_{selected_data['requisition']}.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            st.markdown('</div>', unsafe_allow_html=True)

        if st.session_state.role == 'chef':
            st.markdown("---")
            st.subheader("🗑️ حذف ملف (Delete Record)")
            c_del = sqlite3.connect(DB_FILE).cursor()
            c_del.execute("SELECT id, requisition, nom_immeuble FROM records")
            all_records = c_del.fetchall()
            if all_records:
                del_options = {f"ID: {r[0]} | Réquisition: {r[1]} | Immeuble: {r[2]}": r[0] for r in all_records}
                selected_del = st.selectbox("الملف المراد حذفه:", list(del_options.keys()))
                st.markdown('<div class="btn-red">', unsafe_allow_html=True)
                if st.button("❌ تأكيد الحذف (لا يمكن التراجع)"):
                    del_id = del_options[selected_del]
                    c_del.execute("DELETE FROM fiche_technique WHERE record_id = ?", (del_id,))
                    c_del.execute("DELETE FROM records WHERE id = ?", (del_id,))
                    c_del.connection.commit(); st.success("تم الحذف!"); st.rerun()
                st.markdown('</div>', unsafe_allow_html=True)
            c_del.connection.close()
    conn.close()

# ==========================================
# TAB 4: MESSAGING SYSTEM + EMAIL 
# ==========================================
with tab4:
    st.subheader("💬 المراسلات والإشعارات (Messagerie et Notifications)")
    conn = sqlite3.connect(DB_FILE); c = conn.cursor()
    
    if st.session_state.role in ['chef', 'dpanef']: c.execute("SELECT requisition FROM records")
    else: c.execute("SELECT requisition FROM records WHERE created_by=?", (st.session_state.username,))
    
    reqs = [r[0] for r in c.fetchall()]
    
    if not reqs: st.info("لا توجد مطالب مسجلة بعد لبدء المراسلة.")
    else:
        selected_req_msg = st.selectbox("اختر المطلب للتواصل حوله (Dossier):", reqs)
        
        c.execute("UPDATE messages SET is_read=1 WHERE receiver_user=? AND requisition=?", (st.session_state.username, selected_req_msg))
        if st.session_state.role in ['chef', 'dpanef']:
            c.execute("UPDATE messages SET is_read=1 WHERE receiver_user='admin' AND requisition=?", (selected_req_msg,))
        conn.commit()

        emails_to_notify = []
        if st.session_state.role in['chef', 'dpanef']:
            c.execute("SELECT created_by FROM records WHERE requisition=?", (selected_req_msg,))
            fetch_created_by = c.fetchone()
            receiver_for_db = fetch_created_by[0] if fetch_created_by else None
            if receiver_for_db:
                c.execute("SELECT email FROM users WHERE username=?", (receiver_for_db,))
                fetch_email = c.fetchone()
                if fetch_email and fetch_email[0]: emails_to_notify.append(fetch_email[0])
                st.write(f"**محادثة مع عنصر الفرقة:** {receiver_for_db}")
            else: st.warning("⚠️ هذا الملف قديم. لا يمكن إرسال إشعار بريد إلكتروني لمنشئه.")
        else:
            receiver_for_db = 'admin'
            c.execute("SELECT email FROM users WHERE role IN ('chef', 'dpanef')")
            emails_to_notify = [r[0] for r in c.fetchall() if r[0]]
            st.write("**محادثة مع رئيس المركز والمديرية الإقليمية**")

        if st.session_state.role == 'chef':
            with st.expander("🗑️ إدارة المحادثة (Gestion de la conversation)"):
                c.execute("SELECT id, sender_user, message, image_path, timestamp FROM messages WHERE requisition=? ORDER BY timestamp ASC", (selected_req_msg,))
                all_msgs = c.fetchall()
                if all_msgs:
                    st.warning("⚠️ تحذير: لا يمكن التراجع عن عمليات الحذف.")
                    col_del1, col_del2 = st.columns(2)
                    with col_del1:
                        st.write("**حذف رسالة محددة:**")
                        msg_dict = {}
                        for m in all_msgs:
                            snippet = m[2][:20] + "..." if m[2] else "[صورة]"
                            label = f"{m[4]} | {m[1]}: {snippet}"
                            msg_dict[label] = m[0]
                        msg_to_del = st.selectbox("اختر رسالة:", list(msg_dict.keys()))
                        if st.button("❌ حذف الرسالة المحددة"):
                            target_id = msg_dict[msg_to_del]
                            c.execute("SELECT image_path FROM messages WHERE id=?", (target_id,))
                            img_p = c.fetchone()[0]
                            if img_p and os.path.exists(img_p): os.remove(img_p)
                            c.execute("DELETE FROM messages WHERE id=?", (target_id,))
                            conn.commit(); st.success("تم حذف الرسالة!"); st.rerun()
                    with col_del2:
                        st.write("**مسح المحادثة بالكامل:**")
                        st.write("سيتم حذف جميع الرسائل والصور الخاصة بهذا المطلب.")
                        if st.button("🚨 مسح المحادثة بالكامل"):
                            for m in all_msgs:
                                if m[3] and os.path.exists(m[3]): os.remove(m[3])
                            c.execute("DELETE FROM messages WHERE requisition=?", (selected_req_msg,))
                            conn.commit(); st.success("تم مسح المحادثة!"); st.rerun()
                else: st.info("لا توجد رسائل لحذفها.")

        st.markdown("---")
        
        @st.fragment(run_every=5)
        def render_chat_window():
            conn_chat = sqlite3.connect(DB_FILE); c_chat = conn_chat.cursor()
            c_chat.execute("SELECT sender_user, message, image_path, timestamp FROM messages WHERE requisition=? ORDER BY timestamp ASC", (selected_req_msg,))
            msgs = c_chat.fetchall()
            conn_chat.close()
            
            st.markdown('<div class="chat-container">', unsafe_allow_html=True)
            for msg in msgs:
                sender, text, img_path, time = msg
                if sender == st.session_state.username:
                    st.markdown(f"<div class='chat-row row-me'><div class='chat-bubble bubble-me'><div class='chat-sender sender-me'>أنت</div>{text}<div class='chat-time'>{time}</div></div></div>", unsafe_allow_html=True)
                else:
                    st.markdown(f"<div class='chat-row row-other'><div class='chat-bubble bubble-other'><div class='chat-sender sender-other'>{sender}</div>{text}<div class='chat-time'>{time}</div></div></div>", unsafe_allow_html=True)
                if img_path and os.path.exists(img_path): 
                    col_img1, col_img2 = st.columns([1,2]) if sender == st.session_state.username else st.columns([2,1])
                    with (col_img1 if sender == st.session_state.username else col_img2): st.image(img_path, width=300)
            st.markdown('</div>', unsafe_allow_html=True)
        
        render_chat_window()

        with st.form("message_form", clear_on_submit=True):
            new_msg = st.text_area("رسالة جديدة (Message):")
            msg_img = st.file_uploader("إرفاق صورة (Optionnel: Attacher Image)", type=["png", "jpg", "jpeg"])
            send_btn = st.form_submit_button("إرسال (Envoyer)")
            
            if send_btn and (new_msg or msg_img):
                img_save_path = ""
                if msg_img:
                    img_save_path = f"uploads/messages/msg_{datetime.now().strftime('%Y%m%d%H%M%S')}_{msg_img.name}"
                    with open(img_save_path, "wb") as f: f.write(msg_img.getbuffer())
                
                conn = sqlite3.connect(DB_FILE); c = conn.cursor()
                c.execute("INSERT INTO messages (requisition, sender_user, receiver_user, message, image_path, timestamp, is_read) VALUES (?, ?, ?, ?, ?, ?, 0)",
                          (selected_req_msg, st.session_state.username, receiver_for_db, new_msg, img_save_path, datetime.now().strftime('%Y-%m-%d %H:%M')))
                conn.commit(); conn.close()
                
                if emails_to_notify:
                    email_subject = f"إشعار جديد: مطلب رقم {selected_req_msg}"
                    email_body = f"مرحباً،\n\nلديك رسالة جديدة بخصوص المطلب رقم: {selected_req_msg}\n\nالرسالة من: {st.session_state.full_name}\n\nالنص:\n{new_msg}\n\nيرجى الدخول إلى النظام للرد."
                    success, email_status = send_email_notification(emails_to_notify, email_subject, email_body, img_save_path)
                    if success: st.success("تم الإرسال وإرسال إشعار عبر البريد الإلكتروني للجميع!")
                    else: st.warning(f"تم الإرسال داخل النظام فقط. (حالة البريد: {email_status})")
                else: st.success("تم الإرسال داخل النظام بنجاح.")
                st.rerun()
    conn.close()

# ==========================================
# TAB 5: DASHBOARD (CHEF & DPANEF ONLY)
# ==========================================
with tab5:
    if st.session_state.role in['chef', 'dpanef']:
        st.subheader("📊 لوحة الإحصائيات (Tableau de bord)")
        conn = sqlite3.connect(DB_FILE)
        query = """SELECT r.*, f.stade_delimitation, f.empietement FROM records r LEFT JOIN fiche_technique f ON r.id = f.record_id"""
        df_stats = pd.read_sql_query(query, conn)
        conn.close()
        
        if df_stats.empty:
            st.info("لا توجد بيانات كافية لعرض الإحصائيات.")
        else:
            total_reqs = len(df_stats)
            inside_count = len(df_stats[df_stats['distance'].str.contains("داخل|تداخل جزئي", na=False)])
            outside_count = total_reqs - inside_count
            
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("إجمالي المطالب (Total)", total_reqs)
            c2.metric("تداخل (Superposition/Inside)", inside_count)
            c3.metric("خارج الملك الغابوي (Hors)", outside_count)
            c4.metric("عدد العناصر النشطة (BM Actifs)", df_stats['created_by'].nunique())
            
            st.markdown("---")
            
            col_chart1, col_chart2 = st.columns(2)
            with col_chart1:
                st.write("**توزيع المطالب حسب المستخدم (Par Utilisateur)**")
                user_counts = df_stats['created_by'].value_counts()
                st.bar_chart(user_counts)
                
            with col_chart2:
                st.write("**توزيع المطالب حسب التداخل (État d'empiètement)**")
                fig_pie, ax_pie = plt.subplots(figsize=(6, 4), facecolor="none")
                labels =['Dans/Superposé', 'Hors Domaine']
                sizes = [inside_count, outside_count]
                colors =['#2E8B57', '#DC143C']
                if sum(sizes) > 0:
                    ax_pie.pie(sizes, labels=labels, autopct='%1.1f%%', colors=colors, startangle=90, textprops={'color':"w", 'weight':'bold'})
                    ax_pie.legend(labels, loc="best")
                    ax_pie.axis('equal')
                    st.pyplot(fig_pie)
                else: st.info("لا توجد بيانات كافية للرسم البياني.")
                    
            st.markdown("---")
            st.write("**تطور المطالب حسب تاريخ العملية (Évolution chronologique)**")
            df_stats['date_added'] = pd.to_datetime(df_stats['date_operation'], errors='coerce')
            time_stats = df_stats.groupby('date_operation').size()
            if not time_stats.empty: st.line_chart(time_stats)
    else:
        st.error("⛔ عذراً، ليس لديك صلاحية للوصول إلى لوحة الإحصائيات.")

# ==========================================
# TAB 6: ADMIN DASHBOARD (CHEF ONLY)
# ==========================================
with tab6:
    if st.session_state.role == 'chef':
        st.subheader("⚙️ إدارة حسابات المستخدمين (Gestion des Utilisateurs)")
        col_new, col_edit = st.columns(2)
        
        with col_new:
            with st.form("new_user"):
                st.write("**إضافة مستخدم جديد**")
                new_user = st.text_input("اسم المستخدم (Username)")
                new_pass = st.text_input("كلمة المرور (Password)")
                if st.form_submit_button("🎲 توليد كلمة مرور آمنة"): st.info(f"كلمة المرور المقترحة: **{generate_safe_password()}** (يرجى نسخها ولصقها أعلاه)")
                new_full = st.text_input("الاسم الكامل (Nom Complet)")
                new_email = st.text_input("البريد الإلكتروني (Email)")
                new_role = st.selectbox("الدور (Role)",["عنصر فرقة (BM)", "مديرية إقليمية (DPANEF)"])
                role_val = 'bm' if new_role == "عنصر فرقة (BM)" else 'dpanef'
                create_btn = st.form_submit_button("إنشاء الحساب (Créer)")
                
                if create_btn and new_user and new_pass and new_email:
                    conn = sqlite3.connect(DB_FILE); c = conn.cursor()
                    try:
                        c.execute("INSERT INTO users (username, password, plain_password, role, full_name, email) VALUES (?, ?, ?, ?, ?, ?)", (new_user, hash_password(new_pass), new_pass, role_val, new_full, new_email))
                        conn.commit(); st.success(f"تم إنشاء حساب للمستخدم {new_user} بنجاح!")
                    except sqlite3.IntegrityError: st.error("اسم المستخدم موجود مسبقاً!")
                    conn.close()
        
        with col_edit:
            with st.form("edit_user"):
                st.write("**تعديل بيانات مستخدم**")
                conn = sqlite3.connect(DB_FILE)
                all_users = pd.read_sql_query("SELECT username FROM users", conn)['username'].tolist()
                user_to_edit = st.selectbox("اختر المستخدم", all_users)
                update_pass = st.text_input("كلمة المرور الجديدة", type="password")
                update_email = st.text_input("البريد الإلكتروني الجديد")
                update_btn = st.form_submit_button("تحديث البيانات")
                
                if update_btn:
                    c = conn.cursor()
                    if update_pass: c.execute("UPDATE users SET password=?, plain_password=? WHERE username=?", (hash_password(update_pass), update_pass, user_to_edit))
                    if update_email: c.execute("UPDATE users SET email=? WHERE username=?", (update_email, user_to_edit))
                    conn.commit(); st.success(f"تم تحديث بيانات {user_to_edit} بنجاح!")
                conn.close()

        st.write("---")
        st.write("المستخدمون المسجلون وكلمات المرور (Utilisateurs):")
        conn = sqlite3.connect(DB_FILE)
        df_users = pd.read_sql_query("SELECT id, username, plain_password as password, role, full_name, email FROM users", conn)
        st.dataframe(df_users, hide_index=True)
        conn.close()
    else:
        st.error("⛔ عذراً، ليس لديك صلاحية للوصول إلى لوحة الإدارة.")