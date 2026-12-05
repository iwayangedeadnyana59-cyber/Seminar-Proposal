from pathlib import Path
import sqlite3
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
from etl import DB, extract, standardize_room_types
from data_admin import import_excel, get_manual, get_log, init_tables, get_properties, get_property_codes, add_property, update_property, preview_excel, register_property_from_excel
from insights import analyze
from hybrid_ai import evidence_payload, generate_strategy

st.set_page_config(page_title='Executive BI | Multi-Unit', page_icon='🏨', layout='wide', initial_sidebar_state='expanded')
COLORS={'ASG':'#29C7C5','RVP':'#6998FF','SCK':'#F5B96B','UTU':'#C49CFF'}
st.markdown("""<style>
/* Looker Studio-inspired light corporate report theme */
:root { --ink:#243247; --muted:#68778b; --line:#dfe5ed; --panel:#ffffff; --canvas:#f4f6f9; --blue:#2874b8; }
.stApp, [data-testid="stAppViewContainer"] {background:#f4f6f9!important;color:#243247!important;}
/* Hilangkan header toolbar Streamlit yang menimpa bagian atas laporan. */
[data-testid="stHeader"] {display:none!important;height:0!important;min-height:0!important;}
[data-testid="stToolbar"] {right:1rem!important;top:.25rem!important;}
[data-testid="stMainBlockContainer"], .block-container {padding-top:1rem!important;padding-bottom:1.5rem!important;max-width:1680px!important;}
[data-testid="stSidebar"] {background:#ffffff!important;border-right:1px solid #e1e6ed!important;min-width:230px!important;max-width:230px!important;}
[data-testid="stSidebarUserContent"] {padding:1rem .7rem!important;}
[data-testid="stSidebar"] [data-testid="stButton"] button {width:100%;justify-content:flex-start;text-align:left;border:0!important;border-radius:7px!important;min-height:35px!important;padding:7px 11px!important;background:transparent!important;color:#526176!important;font-size:13px!important;box-shadow:none!important;}
[data-testid="stSidebar"] [data-testid="stButton"] button:hover {background:#edf3f9!important;color:#1f5f98!important;}
[data-testid="stSidebar"] [data-testid="stButton"] button[kind="primary"] {background:#e8f1fa!important;color:#205f96!important;font-weight:650!important;border-left:3px solid #2874b8!important;}
.sidebar-brand {padding:9px 9px 16px;border-bottom:1px solid #e3e8ef;margin-bottom:14px;}
.sidebar-brand strong {color:#243247;font-size:17px;font-weight:700;}
.sidebar-brand small {display:block;color:#8190a3;font-size:10px;margin-top:3px;}
.sidebar-section {color:#8794a5;font-size:10px;font-weight:700;letter-spacing:.09em;margin:14px 9px 6px;}
.filter-hint {font-size:10px;letter-spacing:.09em;font-weight:700;color:#7d8b9d;margin:5px 0;}
h1,h2,h3,h4 {color:#243247!important;letter-spacing:-.02em;}
p, label, [data-testid="stMarkdownContainer"] {color:inherit;}
[data-testid="stMetric"] {background:#ffffff;border:1px solid #e0e6ed;border-radius:9px;padding:12px 14px;box-shadow:0 1px 2px rgba(28,45,65,.035);}
[data-testid="stMetricLabel"] {color:#68778b!important;font-size:12px!important;}
[data-testid="stMetricValue"] {color:#243247!important;font-weight:650!important;}
div[data-testid="stPlotlyChart"] {border:1px solid #e0e6ed;border-radius:9px;overflow:hidden;background:#ffffff;padding:5px;}
[data-testid="stDataFrame"] {border:1px solid #e0e6ed;border-radius:9px;background:#fff;}
[data-testid="stVerticalBlock"] {gap:.65rem;}
[data-testid="stHorizontalBlock"] {gap:.75rem;}
[data-testid="stExpander"] {border:1px solid #dfe5ed!important;border-radius:9px!important;background:#fff!important;}
[data-testid="stTextInput"] input,[data-testid="stSelectbox"] div[data-baseweb="select"],[data-testid="stMultiSelect"] div[data-baseweb="select"] {background:#fff!important;}
[data-testid="stButton"] button[kind="primary"], [data-testid="stFormSubmitButton"] button {background:#2874b8!important;border-color:#2874b8!important;color:#fff!important;border-radius:7px!important;}
[data-testid="stAlert"] {border-radius:8px!important;}
/* Global light-theme fixes: labels, BaseWeb select menu, buttons and popovers */
[data-testid="stAppViewContainer"], [data-testid="stMain"], [data-testid="stMainBlockContainer"] {background:#f4f6f9!important;color:#243247!important;}
[data-testid="stMarkdownContainer"], [data-testid="stMarkdownContainer"] p,
[data-testid="stWidgetLabel"], [data-testid="stWidgetLabel"] p,
[data-testid="stSelectbox"] label, [data-testid="stRadio"] label,
[data-testid="stCaptionContainer"] {color:#526176!important;}
[data-testid="stSelectbox"] [data-baseweb="select"] > div,
[data-testid="stMultiSelect"] [data-baseweb="select"] > div {background:#fff!important;color:#243247!important;border-color:#cfd8e3!important;}
[data-testid="stSelectbox"] [data-baseweb="select"] *,
[data-testid="stMultiSelect"] [data-baseweb="select"] * {color:#243247!important;}
/* Streamlit dropdown is rendered in a portal outside the selectbox */
[data-baseweb="popover"], [data-baseweb="menu"], [role="listbox"] {background:#fff!important;color:#243247!important;border:1px solid #d8e0e9!important;box-shadow:0 8px 24px rgba(25,42,62,.14)!important;}
[data-baseweb="popover"] *, [data-baseweb="menu"] *, [role="listbox"] * {color:#243247!important;}
[role="option"] {background:#fff!important;color:#243247!important;}
[role="option"]:hover, [aria-selected="true"] {background:#eaf2fb!important;color:#174f82!important;}
[data-testid="stDownloadButton"] button, [data-testid="stDownloadButton"] button p,
[data-testid="stButton"] button, [data-testid="stFormSubmitButton"] button {background:#fff!important;color:#245b8f!important;border:1px solid #b9c9da!important;border-radius:7px!important;}
[data-testid="stDownloadButton"] button:hover, [data-testid="stButton"] button:hover {background:#edf4fb!important;color:#174f82!important;border-color:#8eaccb!important;}
[data-testid="stDownloadButton"] svg, [data-testid="stButton"] svg {fill:#245b8f!important;color:#245b8f!important;}
/* Remove Streamlit top chrome and its colored strip */
[data-testid="stHeader"], [data-testid="stToolbar"], [data-testid="stDecoration"] {display:none!important;height:0!important;min-height:0!important;}
html, body, .stApp {border-top:0!important;}
@media(max-width:800px) {[data-testid="stSidebar"] {min-width:220px!important;max-width:220px!important;}}
</style>""",unsafe_allow_html=True)

def money(v):return 'Rp '+f'{v:,.0f}'.replace(',','.')
def chart(fig, height=305):
    # Paksa seluruh elemen Plotly ke palet terang; mencegah teks putih dari
    # template lama tetap terbawa ke kanvas putih.
    ink = '#334155'
    muted = '#64748B'
    fig.update_layout(
        template='plotly_white', height=height, autosize=True,
        paper_bgcolor='#FFFFFF', plot_bgcolor='#FFFFFF',
        margin=dict(l=48, r=22, t=52, b=42), legend_title_text='',
        title_font=dict(size=14, color=ink),
        font=dict(family='Arial, sans-serif', size=12, color=ink),
        legend=dict(font=dict(size=11, color=ink), bgcolor='rgba(255,255,255,0)'),
        colorway=['#2874B8','#16A085','#E39A3B','#8B72C7','#D45B63']
    )
    fig.update_xaxes(
        gridcolor='#E8EDF3', zerolinecolor='#DCE3EB', linecolor='#DCE3EB',
        tickfont=dict(color=muted, size=11), title_font=dict(color=ink, size=12)
    )
    fig.update_yaxes(
        gridcolor='#E8EDF3', zerolinecolor='#DCE3EB', linecolor='#DCE3EB',
        tickfont=dict(color=muted, size=11), title_font=dict(color=ink, size=12)
    )
    # Pastikan label teks pada pie/bar juga terbaca di latar putih.
    fig.update_traces(selector=dict(type='pie'), textfont=dict(color=ink))
    st.plotly_chart(fig, width='stretch', config={'displayModeBar':False,'displaylogo':False,'responsive':True})

if not DB.exists():
    with st.spinner('Menyiapkan data...'):extract()
init_tables()
@st.cache_data(show_spinner=False)
def load(db_mtime):
    with sqlite3.connect(DB) as conn:
        return pd.read_sql_query('SELECT * FROM reservations',conn),pd.read_sql_query('SELECT * FROM etl_audit',conn)
df,audit=load(DB.stat().st_mtime)
manual=get_manual()
if not manual.empty:
    manual=manual.rename(columns={'id':'manual_id'})
    manual['sheet']='INPUT MANUAL'
    manual['source_file']='INPUT MANUAL'
    manual['excel_row']=None
    manual['stay_days']=manual['nights']
    manual['valid_dates']=True
    manual['quality_flag']='OK'
    df=pd.concat([df,manual],ignore_index=True)

# Standardisasi tipe kamar UTU diterapkan juga pada data yang sudah tersimpan
# dan input manual, bukan hanya pada proses ETL Excel.
df=standardize_room_types(df)

for c in ['checkin','checkout','reservation_date']:df[c]=pd.to_datetime(df[c],errors='coerce')
for c in ['net_rate','receive_payout','selling_price','nights','total_room','qty']:
    df[c]=pd.to_numeric(df[c],errors='coerce')
df['valid_dates']=df['valid_dates'].fillna(0).astype(bool)
for c in ['property','source','category','room_type']:df[c]=df[c].fillna('Tidak diketahui').astype(str)

PAGES = ['Ringkasan Eksekutif','Perbandingan Properti','Analisis Pendapatan','Peta Geografis Tamu','Kontribusi OTA','Rekomendasi Bisnis','Kualitas Data','Kelola Data']
# Navigation is intentionally plain: no emojis, oversized tiles, or decorative badges.
if 'nav_page' not in st.session_state or st.session_state.nav_page not in PAGES:
    st.session_state.nav_page=PAGES[0]
with st.sidebar:
    st.markdown('<div class="sidebar-brand"><strong>Property BI</strong><small>Management Dashboard</small></div>', unsafe_allow_html=True)
    st.markdown('<div class="sidebar-section">ANALISIS</div>', unsafe_allow_html=True)
    for i, item in enumerate(PAGES):
        if i == 5:
            st.markdown('<div class="sidebar-section">MANAJEMEN</div>', unsafe_allow_html=True)
        if st.button(item, key='side_'+str(i), type='primary' if st.session_state.nav_page == item else 'secondary', width='stretch'):
            st.session_state.nav_page=item
            st.rerun()
page=st.session_state.nav_page
with st.expander('⚙ Filter dashboard · Properti / Periode / Kategori', expanded=False):
    with st.container(border=True):
        cprop, cbasis, cmode = st.columns([1.5,1,1])
        with cprop:
            st.markdown('<div class="filter-hint">PROPERTI</div>',unsafe_allow_html=True)
            units=st.multiselect('Pilih unit',get_property_codes(active_only=True),default=sorted(set(df.property.unique()) & set(get_property_codes(active_only=True))),label_visibility='collapsed',placeholder='Pilih properti',key='filter_units')
        with cbasis:
            st.markdown('<div class="filter-hint">DASAR PERIODE</div>',unsafe_allow_html=True)
            basis=st.selectbox('Dasar periode',['Tanggal check-in','Tanggal reservasi'],label_visibility='collapsed',key='filter_basis')
        date_col='checkin' if basis=='Tanggal check-in' else 'reservation_date'
        valid=df[date_col].dropna()
        if valid.empty:st.error('Tidak ada tanggal valid');st.stop()
        with cmode:
            st.markdown('<div class="filter-hint">MODE WAKTU</div>',unsafe_allow_html=True)
            time_mode=st.selectbox('Cara memilih periode',['Rentang bulan','Pilih bulan bebas','Rentang tanggal'],label_visibility='collapsed',key='filter_mode')
        available_months=pd.period_range(valid.min().to_period('M'),valid.max().to_period('M'),freq='M')
        month_options=[str(m) for m in available_months]
        chosen_months=[]
        period_ok=True
        if time_mode=='Rentang bulan':
            cstart,cend=st.columns(2)
            with cstart:
                from_month=st.selectbox('Dari bulan',month_options,index=0,format_func=lambda x:pd.Period(x).strftime('%B %Y'))
            with cend:
                to_month=st.selectbox('Sampai bulan',month_options,index=len(month_options)-1,format_func=lambda x:pd.Period(x).strftime('%B %Y'))
            period_ok=from_month<=to_month
            if period_ok:
                start=pd.Period(from_month).start_time
                end=pd.Period(to_month).end_time
            else:
                start,end=valid.min(),valid.max()
                st.warning('Bulan awal tidak boleh setelah bulan akhir.')
        elif time_mode=='Pilih bulan bebas':
            chosen_months=st.multiselect('Pilih satu atau beberapa bulan',month_options,default=month_options,format_func=lambda x:pd.Period(x).strftime('%B %Y'))
            period_ok=bool(chosen_months)
            start=pd.Period(min(chosen_months)).start_time if period_ok else valid.min()
            end=pd.Period(max(chosen_months)).end_time if period_ok else valid.max()
        else:
            period=st.date_input('Dari tanggal – sampai tanggal',(valid.min().date(),valid.max().date()),min_value=valid.min().date(),max_value=valid.max().date())
            period_ok=len(period)==2
            start=pd.Timestamp(period[0]) if period_ok else valid.min()
            end=(pd.Timestamp(period[1])+pd.Timedelta(days=1)-pd.Timedelta(nanoseconds=1)) if period_ok else valid.max()
        with st.expander('Filter lanjutan',expanded=False):
            categories=sorted(df.category.unique())
            selected_categories=st.multiselect('Kategori reservasi',categories,default=categories)
        if 'selected_categories' not in locals():selected_categories=sorted(df.category.unique())

with st.expander("↻ Sinkronisasi sumber Excel",expanded=False):
    st.caption('Gunakan sinkronisasi hanya jika file Excel sumber telah diperbarui. Cadangkan database sebelum sinkronisasi.')
    if st.button('↻  Sinkronisasi Excel',width='stretch'):
        extract();load.clear();st.rerun()

if page != 'Kelola Data' and (not units or not selected_categories or not period_ok):
    st.info('Pilih unit, kategori, dan periode waktu yang valid.');st.stop()
mask=df.property.isin(units)&df.category.isin(selected_categories)&df[date_col].between(start,end)
if time_mode=='Pilih bulan bebas':
    mask=mask&df[date_col].dt.to_period('M').astype(str).isin(chosen_months)
f=df.loc[mask].copy()
st.title(page)
st.caption(f'Business Intelligence Multi-Unit  •  {start:%d %b %Y} – {end:%d %b %Y}  •  Dasar: {basis}  •  Mode: {time_mode}' + (f'  •  Bulan dipilih: {", ".join(chosen_months)}' if time_mode=='Pilih bulan bebas' else ''))
if page == 'Kelola Data':
    st.subheader('Pusat Pembaruan Dataset')
    st.info('Data diperbarui setelah unggah atau simpan berhasil. Ini pembaruan langsung setelah aksi pengguna, bukan sinkronisasi otomatis dari PMS/OTA.')
    tab_new, tab_update, tab_history = st.tabs(['Input Properti Baru', 'Input Report Terbaru', 'Riwayat & Properti'])
    with tab_new:
        st.markdown('**Daftarkan properti baru sekaligus unggah file Excel reservasinya.**')
        st.caption('Kode properti diisi dari nama file bila nama file seperti BVR.xlsx. Anda dapat mengoreksinya sebelum menyimpan.')
        new_file = st.file_uploader('Excel properti baru (.xlsx)', type=['xlsx'], key='new_property_file')
        suggested = new_file.name.rsplit('.', 1)[0].strip().upper() if new_file else ''
        if suggested and not suggested.isalnum():
            suggested = ''
        with st.form('new_property_upload'):
            c1,c2=st.columns(2)
            with c1:
                new_code=st.text_input('Kode properti', value=suggested[:12], max_chars=12, placeholder='BVR')
                new_name=st.text_input('Nama properti', placeholder='Bali Villa Resort')
            with c2:
                new_location=st.text_input('Lokasi (opsional)', placeholder='Ubud, Bali')
                new_rooms=st.number_input('Jumlah kamar (opsional)', min_value=0, max_value=100000, value=0, step=1)
            confirm_new=st.checkbox('Saya sudah memeriksa kode properti, identitas, dan isi Excel.')
            submit_new=st.form_submit_button('Validasi & Tambahkan Properti', type='primary')
        if new_file:
            try:
                info=preview_excel(new_file.getvalue())
                st.info(f"Pratinjau: {info['rows']:,} baris reservasi terbaca · Worksheet: {', '.join(info['sheets'])}")
                st.dataframe(pd.DataFrame(info['samples']), hide_index=True, width='stretch')
            except Exception as exc:
                st.error(f'File belum valid: {exc}')
        if submit_new:
            if not new_file or not confirm_new:
                st.error('Pilih file Excel dan centang konfirmasi terlebih dahulu.')
            else:
                try:
                    with st.spinner('Mendaftarkan properti dan memproses Excel...'):
                        result=register_property_from_excel(new_code,new_name,new_location,int(new_rooms) or None,new_file.name,new_file.getvalue())
                    load.clear()
                    st.success(f"Properti {new_code.strip().upper()} berhasil ditambahkan. Total seluruh unit: {result['records']:,} record. Buka Ringkasan Eksekutif untuk melihat hasilnya.")
                except Exception as exc:
                    st.error(f'Properti tidak ditambahkan: {exc}')
    with tab_update:
        st.markdown('**Perbarui report properti yang sudah terdaftar.**')
        st.caption('Gunakan Excel kumulatif berisi booking lama dan baru. Sistem mengganti hanya data Excel properti yang dipilih; properti lain tidak diubah.')
        codes=get_property_codes()
        with st.form('latest_report_upload'):
            upload_unit=st.selectbox('Properti yang diperbarui',codes)
            uploaded=st.file_uploader('Report terbaru (.xlsx)',type=['xlsx'],key='latest_report_file')
            confirm=st.checkbox('File ini berisi SELURUH riwayat reservasi properti tersebut, termasuk booking lama dan baru. Saya memahami bahwa data Excel lama unit ini akan diganti.')
            submit_upload=st.form_submit_button('Validasi & Perbarui Report',type='primary')
        if uploaded:
            try:
                info=preview_excel(uploaded.getvalue())
                existing=int((df['property']==upload_unit).sum())
                st.info(f"Data unit saat ini: {existing:,} record · Report baru: {info['rows']:,} baris terbaca")
                if info['rows'] < existing:
                    st.warning('Jumlah baris baru lebih sedikit daripada data lama. Pastikan report memang lengkap sebelum mengganti.')
                st.dataframe(pd.DataFrame(info['samples']),hide_index=True,width='stretch')
            except Exception as exc:
                st.error(f'File belum valid: {exc}')
        if submit_upload:
            if not uploaded or not confirm:
                st.error('Pilih file dan centang konfirmasi kelengkapan riwayat.')
            else:
                try:
                    preview_excel(uploaded.getvalue())
                    with st.spinner('Memvalidasi dan mengganti dataset unit...'):
                        result=import_excel(upload_unit,'Ganti seluruh data unit',uploaded.name,uploaded.getvalue())
                    load.clear()
                    st.success(f"Report {upload_unit} berhasil diperbarui. Total seluruh unit: {result['records']:,} record.")
                except Exception as exc:
                    st.error(f'Pembaruan ditolak: {exc}')
        st.caption('File lama yang diganti disimpan di folder upload_history sebagai cadangan. Input manual tidak dihapus.')
    with tab_history:
        st.markdown('**Properti terdaftar**')
        props=get_properties()
        st.dataframe(props.rename(columns={'code':'Kode','name':'Nama','location':'Lokasi','room_count':'Jumlah kamar','active':'Aktif','created_at':'Didaftarkan'}),hide_index=True,width='stretch')
        with st.expander('Ubah informasi / status properti'):
            edit_code=st.selectbox('Pilih properti',get_property_codes(),key='edit_code')
            current=props.loc[props.code.eq(edit_code)].iloc[0]
            with st.form('edit_property'):
                edit_name=st.text_input('Nama',value=str(current['name']))
                edit_location=st.text_input('Lokasi',value=str(current['location'] or ''))
                edit_rooms=st.number_input('Jumlah kamar (0 = belum diketahui)',min_value=0,max_value=100000,value=int(current['room_count']) if pd.notna(current['room_count']) else 0)
                edit_active=st.checkbox('Aktif',value=bool(current['active']))
                edit_submit=st.form_submit_button('Simpan Perubahan')
            if edit_submit:
                if not edit_name.strip():st.error('Nama tidak boleh kosong.')
                else:
                    update_property(edit_code,edit_name,edit_location,int(edit_rooms) or None,edit_active)
                    st.success('Informasi properti diperbarui.');st.rerun()
        st.markdown('**Riwayat unggah**')
        logs=get_log()
        if logs.empty:st.info('Belum ada riwayat upload melalui aplikasi.')
        else:st.dataframe(logs,hide_index=True,width='stretch')
    st.stop()
if f.empty:st.warning('Tidak ada data pada filter ini.');st.stop()
f['month']=f[date_col].dt.to_period('M').astype(str)
metrics=[('Record reservasi',f'{len(f):,}'.replace(',','.')),('Selling Price',money(f.selling_price.sum())),('Receive Payout',money(f.receive_payout.sum())),('Net Rate',money(f.net_rate.sum()))]
# Kartu KPI responsif: angka rupiah selalu tampil lengkap, tanpa ellipsis.
kpi_cards = "".join(
    f'<div class="bi-kpi"><div class="bi-kpi-label">{label}</div>'
    f'<div class="bi-kpi-number">{value}</div></div>'
    for label, value in metrics
)
st.markdown(f"""
<style>
.bi-kpi-grid {{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:10px;margin:5px 0 8px}}
.bi-kpi {{min-width:0;background:#FFFFFF;border:1px solid #DCE3EB;border-top:3px solid #2874B8;border-radius:10px;padding:12px 14px;box-shadow:0 1px 3px rgba(30,50,75,.045);}}
.bi-kpi-label {{font-size:12px;color:#64748B;margin-bottom:6px;}}
.bi-kpi-number {{font-size:clamp(17px,1.65vw,28px);line-height:1.3;color:#243247;font-weight:700;
 font-variant-numeric:tabular-nums;overflow-wrap:anywhere;white-space:normal;letter-spacing:-.035em;}}
@media(max-width:1100px) {{.bi-kpi-grid {{grid-template-columns:repeat(2,minmax(0,1fr));}}}}
@media(max-width:540px) {{.bi-kpi-grid {{grid-template-columns:1fr;}}}}
</style>
<div class="bi-kpi-grid">{kpi_cards}</div>
""", unsafe_allow_html=True)
st.caption('Angka finansial = penjumlahan nilai kolom sumber pada record terfilter; bukan otomatis pendapatan akuntansi yang diakui.')
unit=f.groupby('property',as_index=False).agg(reservasi=('property','size'),selling_price=('selling_price','sum'),receive_payout=('receive_payout','sum'),net_rate=('net_rate','sum'))
if page=='Ringkasan Eksekutif':
    a,b=st.columns([1.65,1])
    with a:
        x=f.groupby(['month','property'],as_index=False)['receive_payout'].sum()
        chart(px.line(x,x='month',y='receive_payout',color='property',markers=True,color_discrete_map=COLORS,title='Tren Receive Payout per Properti'))
    with b:
        chart(px.bar(unit.sort_values('receive_payout'),x='receive_payout',y='property',orientation='h',color='property',color_discrete_map=COLORS,title='Kontribusi Payout per Unit'))
    a,b=st.columns(2)
    with a:
        x=f.groupby('category',as_index=False).size()
        chart(px.pie(x,names='category',values='size',hole=.65,title='Komposisi Kategori Reservasi'))
    with b:
        x=f.groupby('source',as_index=False).size().nlargest(10,'size')
        chart(px.bar(x,x='size',y='source',orientation='h',title='10 Sumber Reservasi Teratas'))
    st.divider()
    with st.expander('Growth Intelligence — Pola Permintaan, Performa Kamar & Target', expanded=False):
        st.markdown('#### Peluang Pertumbuhan & Perilaku Reservasi')
        st.caption('Seluruh angka dihitung dari record pada filter aktif. Data Walk In tetap termasuk dalam laporan operasional, tetapi tidak dipakai sebagai pemicu rekomendasi strategi.')
        g=f.copy()
        g['stay_calc']=(g['checkout']-g['checkin']).dt.days
        g.loc[~g['stay_calc'].between(1,90),'stay_calc']=pd.NA
        g['lead_calc']=(g['checkin']-g['reservation_date']).dt.days
        g.loc[~g['lead_calc'].between(0,730),'lead_calc']=pd.NA
        valid_stay=g['stay_calc'].dropna()
        valid_lead=g['lead_calc'].dropna()
        early=(valid_lead>=30).sum()/len(valid_lead)*100 if len(valid_lead) else None
        c1,c2,c3,c4=st.columns(4)
        c1.metric('Record reservasi',f'{len(g):,}'.replace(',','.'))
        c2.metric('Rata-rata lama menginap',f'{valid_stay.mean():.1f} malam'.replace('.',',') if len(valid_stay) else 'N/A')
        c3.metric('Rata-rata lead time',f'{valid_lead.mean():.1f} hari'.replace('.',',') if len(valid_lead) else 'N/A')
        c4.metric('Early booking (≥30 hari)',f'{early:.1f}%'.replace('.',',') if early is not None else 'N/A')
        st.caption(f'Cakupan data: lama menginap {len(valid_stay)}/{len(g)} record; lead time {len(valid_lead)}/{len(g)} record. Record bukan booking unik yang telah diverifikasi.')
        t1,t2,t3=st.tabs(['Pola Permintaan','Performa Kamar','Peluang & Target'])
        with t1:
            left,right=st.columns(2)
            with left:
                if len(valid_stay):
                    bucket=pd.cut(valid_stay,bins=[0,1,2,3,90],labels=['1 malam','2 malam','3 malam','≥4 malam'],include_lowest=True)
                    counts=bucket.value_counts().reindex(['1 malam','2 malam','3 malam','≥4 malam'],fill_value=0).reset_index()
                    counts.columns=['Lama menginap','Record']
                    fig=px.bar(counts,x='Lama menginap',y='Record',title='Distribusi Lama Menginap',color_discrete_sequence=['#29C7C5'])
                    chart(fig,285)
                else:st.info('Tanggal check-in/check-out belum cukup untuk lama menginap.')
            with right:
                dated=g.dropna(subset=['checkin']).copy()
                if not dated.empty:
                    names=['Sen','Sel','Rab','Kam','Jum','Sab','Min']
                    dated['weekday']=dated.checkin.dt.dayofweek
                    day=dated.groupby('weekday').size().reindex(range(7),fill_value=0).reset_index(name='Record')
                    day['Hari']=[names[i] for i in day.weekday]
                    fig=px.bar(day,x='Hari',y='Record',title='Pola Check-in per Hari',color_discrete_sequence=['#6998FF'])
                    chart(fig,285)
                else:st.info('Tanggal check-in tidak tersedia.')
            left,right=st.columns(2)
            with left:
                if len(valid_lead):
                    buckets=pd.cut(valid_lead,bins=[-0.01,3,7,14,29,730],labels=['0–3 hari','4–7 hari','8–14 hari','15–29 hari','≥30 hari'])
                    lead=buckets.value_counts().reindex(['0–3 hari','4–7 hari','8–14 hari','15–29 hari','≥30 hari'],fill_value=0).reset_index()
                    lead.columns=['Lead time','Record']
                    chart(px.bar(lead,x='Record',y='Lead time',orientation='h',title='Jarak Reservasi ke Check-in',color_discrete_sequence=['#29C7C5']),285)
                else:st.info('Tanggal reservasi/check-in belum cukup untuk lead time.')
            with right:
                month=g.dropna(subset=['checkin']).copy()
                if not month.empty:
                    month['bulan']=month.checkin.dt.to_period('M').astype(str)
                    m=month.groupby('bulan',as_index=False).size()
                    chart(px.line(m,x='bulan',y='size',markers=True,title='Tren Record Check-in Bulanan',color_discrete_sequence=['#C49CFF']),285)
            st.caption('Pola hari dan bulan berdasarkan tanggal check-in, terlepas dari dasar periode filter. Ini menunjukkan jumlah record, bukan occupancy.')
        with t2:
            rooms=g.groupby('room_type',dropna=False).agg(Record=('property','size'),Payout=('receive_payout','sum'),Selling=('selling_price','sum')).reset_index().rename(columns={'room_type':'Tipe kamar'})
            rooms['Rata-rata payout per record']=rooms['Payout']/rooms['Record'].clip(lower=1)
            rooms=rooms.sort_values('Payout',ascending=False)
            left,right=st.columns([1.15,1])
            with left:
                chart(px.bar(rooms.head(10).sort_values('Payout'),x='Payout',y='Tipe kamar',orientation='h',title='Payout menurut Tipe Kamar',color_discrete_sequence=['#29C7C5']),300)
            with right:
                st.markdown('**Ringkasan tipe kamar**')
                st.dataframe(rooms,hide_index=True,width='stretch',height=290,column_config={'Payout':st.column_config.NumberColumn(format='Rp %.0f'),'Selling':st.column_config.NumberColumn(format='Rp %.0f'),'Rata-rata payout per record':st.column_config.NumberColumn(format='Rp %.0f')})
            st.caption('Rata-rata payout dihitung per record sumber, bukan ADR. Tidak termasuk pengukuran occupancy.')
        with t3:
            st.markdown('**Target Growth Simulator**')
            chosen=st.selectbox('Properti untuk simulasi',sorted(g.property.unique()),key='growth_property')
            months=sorted(g.loc[g.property.eq(chosen),'month'].dropna().unique())
            if months:
                base_month=st.selectbox('Bulan baseline',months,index=len(months)-1,key='growth_month')
                baseline=int(((g.property==chosen)&(g.month==base_month)).sum())
                target_pct=st.slider('Target pertumbuhan record reservasi (%)',0,50,15,5,key='growth_pct')
                import math
                target=math.ceil(baseline*(1+target_pct/100))
                a,b,c=st.columns(3)
                a.metric('Baseline',f'{baseline} record')
                b.metric('Target',f'{target} record')
                c.metric('Tambahan dibutuhkan',f'+{target-baseline} record')
                st.caption('Simulasi aritmetika, bukan prediksi atau target occupancy. Untuk target occupancy diperlukan inventori kamar harian dan room nights terjual.')
            st.markdown('**Temuan berbasis data untuk evaluasi owner**')
            strategic=g[~g['source'].astype(str).str.contains(r'walk\s*[- ]?\s*in',case=False,na=False,regex=True)].copy()
            if strategic.empty:
                st.info('Belum ada data non-Walk In pada filter ini untuk analisis strategi.')
            else:
                strategic['check_month']=strategic['checkin'].dt.to_period('M').astype(str)
                focus=strategic.groupby('property').agg(records=('property','size'),payout=('receive_payout','sum')).sort_values('payout',ascending=False)
                best=focus.index[0]
                st.markdown(f'**Kontribusi terbesar:** {best} memiliki total payout {money(focus.loc[best,"payout"])} dari {int(focus.loc[best,"records"])} record non-Walk In pada filter aktif.')
                channel=strategic.groupby('source').agg(records=('source','size'),payout=('receive_payout','sum')).sort_values('payout',ascending=False)
                if len(channel):
                    top=channel.index[0]
                    st.markdown(f'**Kanal prioritas untuk ditinjau:** {top} menyumbang payout non-Walk In terbesar, yaitu {money(channel.loc[top,"payout"])}. Periksa biaya komisi, ketersediaan kamar, dan profitabilitas sebelum memperluas promosi.')
                if len(valid_lead):
                    st.markdown(f'**Waktu pemesanan:** {early:.1f}% record dengan lead time valid dipesan ≥30 hari sebelum check-in. Gunakan pola ini untuk menguji waktu kampanye, bukan sebagai bukti penyebab perubahan permintaan.')
                st.caption('Rekomendasi adalah hipotesis operasional yang perlu diuji. Walk In tidak dipakai sebagai pemicu pada bagian ini.')
elif page=='Rekomendasi Bisnis':
    st.markdown('### Property Growth Advisor — Strategi Berbasis Data')
    st.info('Strategi spesifik berdasarkan tren, OTA, dan nilai booking. Walk In dikecualikan dari pemicu rekomendasi. Ini analisis berbasis aturan yang dapat diaudit, bukan AI generatif atau prediksi occupancy. Validasi data pembatalan, kapasitas kamar, dan room nights tetap diperlukan.')
    available=sorted(df.loc[df.property.isin(units) & df.category.isin(selected_categories),date_col].dropna().dt.to_period('M').astype(str).unique())
    if not available:
        st.warning('Tidak ada periode yang dapat dianalisis.')
    else:
        selected_period=st.selectbox('Bulan yang akan dievaluasi',available,index=len(available)-1,help='Selalu dibandingkan dengan bulan kalender sebelumnya, termasuk bila berada di luar filter sidebar.')
        selected_units=sorted(set(units))
        summaries=[]
        for prop in selected_units:
            summary,rec=analyze(df,date_col,prop,selected_period,selected_categories)
            summaries.append({'Properti':prop,'Bulan evaluasi':summary['month'],'Record bulan ini':summary['current'],
                              'Record bulan sebelumnya':summary['previous'],
                              'Perubahan (%)':round(summary['delta_pct'],2) if summary['delta_pct'] is not None else None})
            with st.expander(f"{prop} — {summary['current']} record ({summary['month']})",expanded=len(selected_units)==1):
                st.caption(f"Dibandingkan dengan {summary['previous_month']} ({summary['previous']} record)")
                # Cards instead of a wide, horizontally scrolling dataframe.
                priority_colors={'Tinggi':'#f87171','Sedang':'#fbbf24','Pemantauan':'#5eead4','Perlu verifikasi':'#93c5fd'}
                st.markdown(f'**{len(rec)} rekomendasi untuk {prop}**')
                for idx, item in rec.reset_index(drop=True).iterrows():
                    priority=str(item.get('Prioritas','Pemantauan'))
                    accent=priority_colors.get(priority,'#93c5fd')
                    with st.container(border=True):
                        left,right=st.columns([4,1],vertical_alignment='center')
                        with left:
                            st.markdown(f'**Rekomendasi {idx+1} — {prop}**')
                        with right:
                            st.markdown(f'<span style="color:{accent};font-weight:700">{priority}</span>',unsafe_allow_html=True)
                        st.caption('TEMUAN DATA')
                        st.markdown(f"**{item['Temuan data']}**")
                        st.markdown('**🔎 Alasan strategis**')
                        st.write(str(item.get('Analisis strategis','Belum tersedia')))
                        st.markdown('**💡 Rencana tindakan yang disarankan**')
                        st.write(str(item['Tindakan yang disarankan']))
                        st.markdown('**📊 Indikator evaluasi**')
                        st.write(str(item['Indikator evaluasi']))
                st.download_button(f'Unduh rekomendasi {prop}',rec.to_csv(index=False).encode('utf-8-sig'),file_name=f'rekomendasi_{prop}_{selected_period}.csv',mime='text/csv',key=f'rec_{prop}')
        st.markdown('### ✨ Hybrid AI — Strategic Growth Advisor')
        st.caption('Python menghitung indikator dan rekomendasi yang dapat diaudit; AI hanya menyusun strategi dari agregat. Tidak ada data tamu individual yang dikirim.')
        ai_property=st.selectbox('Properti untuk analisis AI',selected_units,key='ai_property')
        payload=evidence_payload(df,date_col,ai_property,selected_period,selected_categories)
        with st.expander('Lihat bukti agregat yang akan dikirim ke AI (transparansi)'):
            st.json(payload)
        import os
        secret_key=os.environ.get('OPENAI_API_KEY','')
        try:
            secret_key=st.secrets.get('OPENAI_API_KEY',secret_key)
        except (FileNotFoundError,KeyError):
            pass
        ai_model=st.text_input('Model API',value='gpt-4.1-mini',help='Sesuaikan dengan model yang tersedia pada akun API Anda.')
        consent=st.checkbox('Saya telah memeriksa agregat di atas dan menyetujui pengiriman ringkasan tersebut ke penyedia API AI.',key='ai_consent')
        if st.button('✨ Buat strategi mendalam dengan AI',disabled=not consent, type='primary'):
            if not secret_key:
                st.error('OPENAI_API_KEY belum diatur. Lihat README_HYBRID_AI.md. Rekomendasi berbasis aturan tetap tersedia di atas.')
            else:
                try:
                    with st.spinner('AI menyusun strategi berdasarkan data agregat...'):
                        result=generate_strategy(payload,secret_key,ai_model)
                    st.session_state['ai_result']={'prop':ai_property,'period':selected_period,'text':result}
                except Exception as exc:
                    st.error(f'Permintaan AI gagal ({type(exc).__name__}). Periksa API key, akses model, koneksi, dan kuota. Rekomendasi aturan tetap tersedia.')
        previous=st.session_state.get('ai_result')
        if previous and previous['prop']==ai_property and previous['period']==selected_period:
            st.markdown(previous['text'])
            st.download_button('Unduh strategi AI (.md)',previous['text'],file_name=f'strategi_ai_{ai_property}_{selected_period}.md',mime='text/markdown')
        st.markdown('#### Perbandingan perubahan bulanan')
        summary_df=pd.DataFrame(summaries)
        st.dataframe(summary_df,hide_index=True,width='stretch')
        st.download_button('Unduh ringkasan seluruh properti',summary_df.to_csv(index=False).encode('utf-8-sig'),file_name=f'ringkasan_rekomendasi_{selected_period}.csv',mime='text/csv')
        st.warning('Untuk rekomendasi peningkatan occupancy yang lebih akurat, tambahkan data kapasitas kamar per hari, room nights terjual, pembatalan, dan kamar out-of-order. Perbandingan bulan berbeda panjang juga perlu dinormalisasi.')
elif page=='Perbandingan Properti':
    measure=st.selectbox('Indikator perbandingan',['receive_payout','selling_price','net_rate','reservasi'],format_func=lambda x:x.replace('_',' ').title())
    chart(px.bar(unit,x='property',y=measure,color='property',color_discrete_map=COLORS,title=f'Perbandingan {measure.replace("_"," ").title()}'))
    # Tabel presentasi: nilai finansial ditampilkan sebagai Rupiah dengan pemisah ribuan Indonesia.
    unit_display=unit.rename(columns={
        'property':'Properti',
        'reservasi':'Reservasi',
        'selling_price':'Selling Price (Rp)',
        'receive_payout':'Receive Payout (Rp)',
        'net_rate':'Net Rate (Rp)'
    }).copy()
    unit_display['Reservasi']=unit_display['Reservasi'].map(lambda v: f'{int(v):,}'.replace(',', '.'))
    for col in ['Selling Price (Rp)','Receive Payout (Rp)','Net Rate (Rp)']:
        unit_display[col]=unit_display[col].map(money)
    st.dataframe(unit_display,hide_index=True,width='stretch',column_config={
        'Properti':st.column_config.TextColumn('Properti'),
        'Reservasi':st.column_config.TextColumn('Reservasi'),
        'Selling Price (Rp)':st.column_config.TextColumn('Selling Price'),
        'Receive Payout (Rp)':st.column_config.TextColumn('Receive Payout'),
        'Net Rate (Rp)':st.column_config.TextColumn('Net Rate')
    })
elif page=='Analisis Pendapatan':
    measure=st.selectbox('Pilih metrik finansial',['receive_payout','selling_price','net_rate'],format_func=lambda x:x.replace('_',' ').title())
    x=f.groupby(['month','property'],as_index=False)[measure].sum()
    left,right=st.columns([1.15,1],gap='small')
    with left:
        fig=px.area(x,x='month',y=measure,color='property',color_discrete_map=COLORS,title=f'Tren {measure.replace("_"," ").title()}')
        fig.update_layout(hovermode='x unified',legend=dict(orientation='h',y=-.25,x=0))
        chart(fig,height=315)
    with right:
        source_data=f.groupby(['source'],as_index=False)[measure].sum().nlargest(8,measure)
        fig=px.bar(source_data.sort_values(measure),x=measure,y='source',orientation='h',title='8 Sumber Reservasi Teratas')
        fig.update_layout(yaxis_title=None,xaxis_title=None,margin=dict(l=15,r=12,t=46,b=34))
        chart(fig,height=315)
elif page=='Kontribusi OTA':
    st.subheader('📊 Kontribusi OTA per Properti')
    st.caption('Persentase dihitung dari record reservasi, bukan jumlah tamu unik. Filter unit, tanggal, bulan, dan kategori di sidebar berlaku untuk semua visualisasi.')
    ota_names={'trip.com':'Trip.com','tiket.com':'Tiket.com','agoda':'Agoda','traveloka':'Traveloka',
               'airbnb':'Airbnb','expedia':'Expedia','booking.com':'Booking.com',
               'dida':'Dida','dida travel':'Dida'}
    work=f.copy()
    work['channel']=work['source'].fillna('').astype(str).str.strip().str.lower().map(ota_names).fillna('Non-OTA / Lainnya')
    metric=st.radio('Dasar kontribusi',['Jumlah reservasi','Receive Payout','Selling Price'],horizontal=True)
    denominator=st.radio('Dasar persentase',['Semua reservasi properti','Hanya reservasi OTA'],horizontal=True,
                         help='Semua reservasi properti memasukkan Direct/Walk In ke penyebut. Hanya reservasi OTA membandingkan sesama OTA.')
    metric_col={'Jumlah reservasi':None,'Receive Payout':'receive_payout','Selling Price':'selling_price'}[metric]
    if metric_col:
        work['_value']=pd.to_numeric(work[metric_col],errors='coerce').fillna(0)
    else:
        work['_value']=1
    ota=work[work['channel']!='Non-OTA / Lainnya'].copy()
    if ota.empty:
        st.info('Tidak ada transaksi OTA pada filter yang dipilih.')
    else:
        total_ota=ota['_value'].sum()
        total_all=work['_value'].sum()
        denom=total_all if denominator=='Semua reservasi properti' else total_ota
        summary=ota.groupby('channel',as_index=False).agg(nilai=('_value','sum'),reservasi=('channel','size')).sort_values('nilai',ascending=False)
        summary['persentase']=summary['nilai'].div(denom).mul(100) if denom else 0
        dominant=summary.iloc[0]
        c1,c2,c3=st.columns(3)
        c1.metric('OTA dominan',dominant['channel'])
        c2.metric('Kontribusi OTA dominan',f"{dominant['persentase']:.1f}%")
        c3.metric('Total reservasi dari OTA',f'{len(ota):,}')
        fig=px.bar(summary.sort_values('persentase'),x='persentase',y='channel',orientation='h',
                   text=summary.sort_values('persentase')['persentase'].map(lambda v:f'{v:.1f}%'),
                   title='Kontribusi Setiap OTA (%)',labels={'persentase':'Kontribusi (%)','channel':'OTA'})
        fig.update_traces(textposition='outside',cliponaxis=False)
        chart(fig,height=320)
        st.subheader('Perbandingan kontribusi OTA di setiap properti')
        all_totals=work.groupby('property')['_value'].sum()
        ota_totals=ota.groupby('property')['_value'].sum()
        comparison=ota.groupby(['property','channel'],as_index=False).agg(nilai=('_value','sum'),reservasi=('channel','size'))
        bases=all_totals if denominator=='Semua reservasi properti' else ota_totals
        comparison['persentase']=comparison.apply(lambda r:100*r['nilai']/bases.get(r['property'],0) if bases.get(r['property'],0) else 0,axis=1)
        pivot=comparison.pivot(index='property',columns='channel',values='persentase').fillna(0).round(1)
        pivot=pivot.reindex(sorted(work['property'].unique()),fill_value=0)
        fig=px.imshow(pivot,text_auto='.1f',aspect='auto',color_continuous_scale='Teal',
                      labels={'x':'OTA','y':'Properti','color':'Kontribusi (%)'},title='Heatmap Persentase OTA per Properti')
        chart(fig,height=310)
        top=comparison.sort_values(['property','persentase'],ascending=[True,False]).drop_duplicates('property')
        st.markdown('**OTA yang paling mendominasi setiap properti**')
        st.dataframe(top.rename(columns={'property':'Properti','channel':'OTA dominan','reservasi':'Reservasi','persentase':'Kontribusi (%)','nilai':'Nilai'})[['Properti','OTA dominan','Reservasi','Kontribusi (%)','Nilai']],hide_index=True,width='stretch')
        st.markdown('**Detail kontribusi setiap OTA**')
        st.dataframe(comparison.rename(columns={'property':'Properti','channel':'OTA','reservasi':'Reservasi','persentase':'Kontribusi (%)','nilai':'Nilai'}).sort_values(['Properti','Kontribusi (%)'],ascending=[True,False]),hide_index=True,width='stretch')
        st.download_button('⬇ Unduh analisis OTA (CSV)',comparison.to_csv(index=False).encode('utf-8-sig'),file_name='kontribusi_ota.csv',mime='text/csv')
        st.caption('Kanal OTA dikenali dari kolom Source. Dida dan Dida Travel digabung menjadi Dida. Sumber lain dikelompokkan Non-OTA / Lainnya; klasifikasi dapat disesuaikan dengan kebijakan perusahaan.')
elif page=='Peta Geografis Tamu':
    st.subheader('🌍 Persentase Negara Asal Tamu per Properti')
    st.caption('Setiap persentase = jumlah record reservasi dari negara tersebut ÷ seluruh record reservasi pada properti yang dipilih × 100%. Data NATIONALITY merepresentasikan kewarganegaraan pada reservasi, bukan jumlah tamu unik atau lokasi GPS.')
    def normalize_country(value):
        if pd.isna(value) or str(value).strip().lower() in ('','-','nan','none','unknown','n/a','tidak diketahui'):
            return 'Tidak Diketahui'
        x=str(value).strip()
        aliases={'USA':'United States','US':'United States','UK':'United Kingdom','Korea':'South Korea',
                 'Netherland':'Netherlands','Chili':'Chile','UAE':'United Arab Emirates',
                 'Africa':'Tidak Diketahui','Russian Federation':'Russia','PRC':'China'}
        return aliases.get(x,x)
    geo=f.copy()
    geo['negara']=geo['nationality'].map(normalize_country)
    geo_stats=geo.groupby(['property','negara'],as_index=False).size().rename(columns={'size':'reservasi'})
    geo_stats['total_properti']=geo_stats.groupby('property')['reservasi'].transform('sum')
    geo_stats['persentase']=100*geo_stats['reservasi']/geo_stats['total_properti']
    all_units=sorted(geo_stats.property.unique())
    chosen=st.selectbox('Pilih properti',all_units,key='geo_unit')
    local=geo_stats[geo_stats.property.eq(chosen)].sort_values('reservasi',ascending=False).copy()
    known=local[local.negara.ne('Tidak Diketahui')].copy()
    unknown=int(local.loc[local.negara.eq('Tidak Diketahui'),'reservasi'].sum())
    dominant=known.iloc[0] if not known.empty else None
    c1,c2,c3,c4=st.columns(4)
    c1.metric('Properti',chosen)
    c2.metric('Total record reservasi',f'{int(local.reservasi.sum()):,}'.replace(',','.'))
    c3.metric('Negara dominan',str(dominant.negara) if dominant is not None else 'Belum tersedia')
    c4.metric('Persentase dominan',f'{dominant.persentase:.2f}%' if dominant is not None else '—')
    st.caption(f'Negara asal tidak diketahui: {unknown} reservasi ({100*unknown/int(local.reservasi.sum()):.2f}%). Negara ini tidak dapat ditampilkan pada peta.')
    if not known.empty:
        # Tabel ranking ditampilkan sebelum peta agar persentase SEMUA negara
        # dapat dibaca tanpa bergantung pada hover atau label yang bertumpuk.
        st.markdown('#### Persentase setiap negara')
        ranked_view=local.sort_values(['reservasi','negara'],ascending=[False,True]).copy()
        ranked_view['persentase_tampil']=ranked_view['persentase'].map(lambda x:f'{x:.2f}%')
        ranked_view=ranked_view.rename(columns={'negara':'Negara','reservasi':'Jumlah reservasi'})
        st.dataframe(
            ranked_view[['Negara','Jumlah reservasi','persentase_tampil']].rename(columns={'persentase_tampil':'Persentase dari seluruh reservasi'}),
            hide_index=True, width='stretch', height=min(420, 38 + 35*len(ranked_view)),
            column_config={
                'Negara': st.column_config.TextColumn('Negara', width='medium'),
                'Jumlah reservasi': st.column_config.NumberColumn('Jumlah reservasi', format='%d'),
                'Persentase dari seluruh reservasi': st.column_config.TextColumn('Persentase dari seluruh reservasi', width='large')
            }
        )
        st.caption('Persentase dihitung terhadap seluruh reservasi pada properti terpilih, termasuk record dengan negara asal tidak diketahui. Gunakan tabel ini untuk melihat seluruh negara; peta digunakan untuk melihat persebaran geografis.')

        # Setiap negara mendapat warna berbeda; persentase ditampilkan sebagai label permanen mengambang.
        fig = go.Figure()

        # Titik tengah negara untuk label permanen.
        country_centers = {
            'Indonesia': (-2.5, 118.0), 'China': (35.0, 103.0),
            'Japan': (36.2, 138.0), 'Russia': (61.5, 105.0),
            'South Korea': (36.5, 127.8), 'North Korea': (40.0, 127.0),
            'India': (22.5, 79.0), 'Thailand': (15.0, 101.0),
            'Malaysia': (4.2, 102.0), 'Singapore': (1.35, 103.8),
            'Vietnam': (16.0, 108.0), 'Philippines': (12.5, 122.0),
            'Australia': (-25.0, 134.0), 'New Zealand': (-41.0, 174.0),
            'United States': (39.0, -98.0), 'Canada': (57.0, -106.0),
            'United Kingdom': (54.0, -2.5), 'France': (46.5, 2.5),
            'Germany': (51.0, 10.0), 'Spain': (40.2, -3.5),
            'Italy': (42.5, 12.5), 'Netherlands': (52.2, 5.3),
            'Switzerland': (46.8, 8.2), 'Turkey': (39.0, 35.0),
            'United Arab Emirates': (24.2, 54.5), 'Saudi Arabia': (24.0, 45.0),
            'Qatar': (25.3, 51.2), 'Brazil': (-10.0, -52.0),
            'Mexico': (23.0, -102.0), 'South Africa': (-29.0, 24.0),
            'Egypt': (26.8, 30.8), 'Sri Lanka': (7.8, 80.7),
            'Taiwan': (23.7, 121.0), 'Hong Kong': (22.3, 114.2),
            'Ireland': (53.2, -8.0), 'Sweden': (62.0, 15.0),
            'Norway': (62.0, 10.0), 'Denmark': (56.0, 10.0),
            'Belgium': (50.8, 4.5), 'Austria': (47.5, 14.5),
            'Portugal': (39.5, -8.0), 'Greece': (39.0, 22.0),
        }
        # Offset dibuat lebih lebar di Eropa dan Asia Tenggara untuk mengurangi tabrakan.
        label_offsets = {
            'United Kingdom': (3.0, -8.0), 'Ireland': (5.0, -9.0),
            'Netherlands': (2.0, 7.0), 'Belgium': (-3.0, -2.0),
            'France': (-3.5, -7.0), 'Germany': (2.0, 2.0),
            'Switzerland': (-4.0, 5.0), 'Spain': (-2.0, -8.0),
            'Italy': (-4.0, 5.0), 'Austria': (4.0, 7.0),
            'Denmark': (5.0, 4.0), 'Norway': (4.0, -2.0),
            'Sweden': (4.0, 5.0), 'Portugal': (-1.0, -6.0),
            'Singapore': (-4.0, 4.0), 'Malaysia': (-3.0, -4.0),
            'South Korea': (3.0, 5.0), 'Taiwan': (-3.0, 4.0),
            'Hong Kong': (3.0, 5.0), 'Qatar': (3.0, 4.0),
            'United Arab Emirates': (-3.0, 5.0),
        }
        label_rows = []
        try:
            from countryinfo import CountryInfo
        except ImportError:
            CountryInfo = None

        country_aliases = {
            'Türkiye': 'Turkey', 'Czechia': 'Czech Republic',
            'Côte d’Ivoire': 'Ivory Coast', "Cote d'Ivoire": 'Ivory Coast',
            'Republic of Korea': 'South Korea', 'Korea, Republic of': 'South Korea',
            'Russian Federation': 'Russia'
        }
        # Palet kategori dengan warna berbeda untuk tiap negara (bukan gradasi nilai).
        import colorsys
        country_names_for_map = [country_aliases.get(str(v), str(v)) for v in known['negara'].tolist()]
        unique_map_countries = list(dict.fromkeys(country_names_for_map))
        country_color_map = {}
        color_count = max(len(unique_map_countries), 1)
        for idx, country in enumerate(unique_map_countries):
            hue = (idx * 0.61803398875) % 1.0
            r, g, b = colorsys.hsv_to_rgb(hue, 0.62, 0.82)
            country_color_map[country] = '#{:02X}{:02X}{:02X}'.format(int(r*255), int(g*255), int(b*255))

        # Warnai area negara satu per satu dengan warna kategori yang berbeda.
        map_rows = known.copy()
        map_rows['map_country'] = map_rows['negara'].map(lambda v: country_aliases.get(str(v), str(v)))
        map_rows = map_rows.drop_duplicates('map_country').copy()
        map_rows['color_id'] = map_rows['map_country'].map({name:i for i,name in enumerate(unique_map_countries)})
        if not map_rows.empty:
            n_colors = len(unique_map_countries)
            discrete_scale = []
            for i, country in enumerate(unique_map_countries):
                left = i / n_colors
                right = (i + 1) / n_colors
                color = country_color_map[country]
                discrete_scale.extend([[left, color], [right, color]])
            fig.add_trace(go.Choropleth(
                locations=map_rows['map_country'], locationmode='country names',
                z=map_rows['color_id'], zmin=0, zmax=max(n_colors-1, 1),
                colorscale=discrete_scale, showscale=False,
                marker=dict(line=dict(color='#FFFFFF', width=0.8)),
                customdata=map_rows[['negara','reservasi','persentase']].to_numpy(),
                hovertemplate='<b>%{customdata[0]}</b><br>Reservasi: %{customdata[1]}<br>Persentase: %{customdata[2]:.2f}%<extra></extra>',
                showlegend=False, name='Negara asal'
            ))
        for _, row in known.iterrows():
            country_name = country_aliases.get(str(row['negara']), str(row['negara']))
            center = country_centers.get(country_name)
            if center is None and CountryInfo is not None:
                try:
                    latlng = CountryInfo(country_name).info().get('latlng')
                    if latlng and len(latlng) == 2:
                        center = (float(latlng[0]), float(latlng[1]))
                except Exception:
                    center = None
            if center is not None:
                lat, lon = center
                dlat, dlon = label_offsets.get(country_name, (0.0, 0.0))
                label_rows.append({
                    'lat': lat + dlat, 'lon': lon + dlon,
                    'label': f"{row['persentase']:.2f}%",
                    'country': str(row['negara']),
                    'reservasi': int(row['reservasi']),
                    'persentase': float(row['persentase']),
                    'color': country_color_map.get(country_name, '#2874B8')
                })

        if label_rows:
            labels_df = pd.DataFrame(label_rows)
            # Marker berwarna kontras, ukuran mengikuti kontribusi negara.
            marker_sizes = (labels_df['persentase'].clip(lower=0).pow(0.35) * 9 + 22).clip(25, 43)
            fig.add_trace(go.Scattergeo(
                lat=labels_df['lat'], lon=labels_df['lon'],
                text=labels_df['label'], mode='markers+text',
                textposition='top center',
                textfont=dict(family='Arial, sans-serif', size=13, color='#172B4D'),
                marker=dict(
                    size=10, color=labels_df['color'],
                    opacity=1.0, line=dict(color='#FFFFFF', width=1.5)
                ),
                customdata=labels_df[['country', 'reservasi', 'persentase']],
                hovertemplate='<b>%{customdata[0]}</b><br>Jumlah reservasi: %{customdata[1]:,}<br>Persentase: %{customdata[2]:.2f}%<extra></extra>',
                showlegend=False, name='Persentase negara'
            ))

        missing_labels = sorted(set(known['negara']) - set(labels_df['country'])) if label_rows else sorted(set(known['negara']))
        if missing_labels:
            st.caption(
                'Label peta belum memiliki titik koordinat untuk: ' +
                ', '.join(missing_labels) +
                '. Persentasenya tetap tersedia pada tabel di atas.'
            )

        fig.update_geos(
            showframe=False, showcoastlines=True, coastlinecolor='#9AAABD',
            showcountries=True, countrycolor='#FFFFFF', countrywidth=1.1,
            showland=True, landcolor='#EEF2F6',
            showocean=True, oceancolor='#F7FAFC',
            bgcolor='#FFFFFF', projection_type='natural earth',
            projection_scale=1.12, center=dict(lat=20, lon=95)
        )
        fig.update_layout(
            template='plotly_white',
            font=dict(family='Arial, sans-serif', size=13, color='#243247'),
            height=760, autosize=True,
            margin=dict(l=8, r=8, t=58, b=8),
            title=dict(x=0.02, y=0.97, font=dict(size=16, color='#243247')),
            showlegend=False,
            paper_bgcolor='#FFFFFF', plot_bgcolor='#FFFFFF'
        )
        st.plotly_chart(fig, width='stretch', config={
            'displayModeBar': True, 'displaylogo': False,
            'scrollZoom': True, 'responsive': True
        })
        st.caption('Setiap negara yang dikenali diberi warna kategori berbeda. Persentase tampil sebagai label mengambang permanen di atas titik negara; arahkan kursor hanya jika ingin melihat detail reservasi.')
    else:
        st.info('Tidak ada negara asal teridentifikasi pada properti dan filter ini.')
    st.markdown('#### Negara yang mendominasi setiap properti')
    valid_geo=geo_stats[geo_stats.negara.ne('Tidak Diketahui')].copy()
    if not valid_geo.empty:
        winners=valid_geo.sort_values(['property','reservasi','negara'],ascending=[True,False,True]).drop_duplicates('property')
        winners=winners[['property','negara','reservasi','total_properti','persentase']].copy()
        winners['persentase']=winners['persentase'].map(lambda x:f'{x:.2f}%')
        winners.columns=['Properti','Negara dominan','Jumlah reservasi negara','Total reservasi properti','Persentase dominasi']
        st.dataframe(winners,hide_index=True,width="stretch")
    st.markdown('#### Peringkat negara asal pada properti terpilih')
    ranked=local[['negara','reservasi','persentase']].copy()
    ranked['persentase']=ranked.persentase.map(lambda x:f'{x:.2f}%')
    ranked.columns=['Negara','Jumlah reservasi','Persentase']
    st.dataframe(ranked,hide_index=True,width="stretch")
    st.download_button('⬇ Ekspor persentase semua properti (CSV)',
        geo_stats.to_csv(index=False).encode('utf-8-sig'),file_name='persentase_geografis_semua_properti.csv',mime='text/csv')
    st.info('Persentase negara tidak diketahui tetap masuk penyebut. Dominasi ditentukan dari negara yang diketahui; jika ada nilai sama, urutan nama digunakan sebagai penentu tampilan.')
else:
    st.subheader('Audit Ekstraksi')
    st.dataframe(audit,hide_index=True,width="stretch")
    st.metric('Record dengan tanggal perlu diperiksa',int((~f.valid_dates).sum()))
    bad=f[~f.valid_dates]
    if len(bad):st.dataframe(bad[['property','sheet','excel_row','checkin','checkout','quality_flag']],hide_index=True,width="stretch")
    st.info('Validasi lanjutan: pembatalan/refund, duplikasi antar-sheet, definisi kolom finansial, dan inventori kamar.')
    st.dataframe(f.drop(columns=['madhava_revenue'],errors='ignore'),hide_index=True,width="stretch")
st.download_button('⬇ Ekspor data terfilter (CSV)',f.drop(columns=['madhava_revenue'],errors='ignore').to_csv(index=False).encode('utf-8-sig'),file_name='bi_multiunit_filtered.csv',mime='text/csv')
st.caption('Occupancy, ADR, dan RevPAR tidak ditampilkan karena inventori kamar tersedia dan room-nights terjual belum tervalidasi. Data ini untuk analisis operasional awal.')
