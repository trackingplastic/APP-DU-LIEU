import streamlit as st
import pandas as pd
import sqlite3, io, hashlib
from pathlib import Path
from datetime import date
import plotly.express as px

st.set_page_config(page_title="Quản lý sản xuất Plastic", page_icon="🏭", layout="wide")
st.markdown('''<style>
[data-testid='stAppViewContainer']{background:#f4f7fb}.block-container{padding-top:1rem}
.kpi{background:white;border-left:5px solid #1976d2;border-radius:12px;padding:14px;box-shadow:0 2px 10px #0001}
.small{color:#607080;font-size:.85rem}
</style>''', unsafe_allow_html=True)

APP_DIR=Path(__file__).resolve().parent
DB=APP_DIR/'production.db'
DEFAULT_XLSX=APP_DIR/'Tracking Injection machine 1_Dong_bo.xlsx'
CORE=['MSS','Year','Date','Product Type','Machine ID\nMã số Máy','Item','Cavity','Mold','Shift','W.T(hr) (Plan)','Plan (Kit)','W.T(hr) (Act)','Act (Kit)','Act (Pcs)']
USERS={'Hòa':'Nhập liệu','Sự':'Nhập liệu','Cư':'Nhập liệu','Nam':'Nhập liệu','Thảo':'Xem','A Haron':'Xem','Thoại':'Duyệt','Tuất':'Duyệt','Nguyen, Thi Huong':'Quản trị'}

def conn():
    c=sqlite3.connect(DB,check_same_thread=False); c.execute('PRAGMA journal_mode=WAL'); return c

def clean_name(s): return str(s).strip().replace('\n',' ')
def ident(s): return '"'+str(s).replace('"','""')+'"'

def normalize(df):
    df=df.copy(); df.columns=[clean_name(c) for c in df.columns]
    rename={'Machine ID Mã số Máy':'Machine ID','W.T(hr) (Plan)':'WT Plan','W.T(hr) (Act)':'WT Act','Plan (Kit)':'Plan Kit','Act (Kit)':'Act Kit','Act (Pcs)':'Act Pcs'}
    df=df.rename(columns=rename)
    wanted=['MSS','Year','Date','Product Type','Machine ID','Item','Cavity','Mold','Shift','WT Plan','Plan Kit','WT Act','Act Kit','Act Pcs']
    for c in wanted:
        if c not in df: df[c]=None
    df=df[wanted]
    df['Date']=pd.to_datetime(df['Date'],errors='coerce').dt.strftime('%Y-%m-%d')
    df['Year']=pd.to_numeric(df['Year'],errors='coerce').fillna(pd.to_datetime(df['Date'],errors='coerce').dt.year).astype('Int64')
    for c in ['Cavity','WT Plan','Plan Kit','WT Act','Act Kit','Act Pcs']: df[c]=pd.to_numeric(df[c],errors='coerce')
    return df

def init_db():
    c=conn()
    c.execute('''CREATE TABLE IF NOT EXISTS production(
    id INTEGER PRIMARY KEY AUTOINCREMENT, MSS TEXT, Year INTEGER, Date TEXT, "Product Type" TEXT,
    "Machine ID" TEXT, Item TEXT, Cavity REAL, Mold TEXT, Shift TEXT, "WT Plan" REAL,
    "Plan Kit" REAL, "WT Act" REAL, "Act Kit" REAL, "Act Pcs" REAL,
    row_key TEXT UNIQUE, created_by TEXT, updated_by TEXT, approved_by TEXT, status TEXT DEFAULT 'Chờ duyệt', created_at TEXT DEFAULT CURRENT_TIMESTAMP)''')
    c.execute('''CREATE TABLE IF NOT EXISTS item_master(Item TEXT PRIMARY KEY, Cavity REAL, Mold TEXT)''')
    c.commit(); c.close()

def key_for(row):
    text='|'.join(str(row.get(x,'')) for x in ['MSS','Date','Machine ID','Item','Shift','WT Act','Act Kit'])
    return hashlib.sha256(text.encode('utf-8')).hexdigest()

def insert_df(df,user):
    df=normalize(df); c=conn(); added=dup=0
    for _,r in df.iterrows():
        vals=r.where(pd.notna(r),None).to_dict(); k=key_for(vals)
        try:
            c.execute('''INSERT INTO production(MSS,Year,Date,"Product Type","Machine ID",Item,Cavity,Mold,Shift,"WT Plan","Plan Kit","WT Act","Act Kit","Act Pcs",row_key,created_by,updated_by,status)
            VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)''',[vals[x] for x in ['MSS','Year','Date','Product Type','Machine ID','Item','Cavity','Mold','Shift','WT Plan','Plan Kit','WT Act','Act Kit','Act Pcs']]+[k,user,user,'Chờ duyệt'])
            if vals.get('Item') is not None: c.execute('INSERT OR REPLACE INTO item_master(Item,Cavity,Mold) VALUES(?,?,?)',(str(vals['Item']),vals.get('Cavity'),vals.get('Mold')))
            added+=1
        except sqlite3.IntegrityError: dup+=1
    c.commit(); c.close(); return added,dup

def load_initial():
    c=conn(); n=c.execute('SELECT COUNT(*) FROM production').fetchone()[0]; c.close()
    if n==0 and DEFAULT_XLSX.exists():
        try: insert_df(pd.read_excel(DEFAULT_XLSX,sheet_name='Total'), 'Hệ thống')
        except Exception as e: st.warning(f'Chưa tự nhập file ban đầu: {e}')

def get_data():
    c=conn(); df=pd.read_sql_query('SELECT * FROM production ORDER BY Date DESC,id DESC',c); c.close(); return df

init_db(); load_initial()
st.title('🏭 ỨNG DỤNG QUẢN LÝ DỮ LIỆU SẢN XUẤT PLASTIC')
with st.sidebar:
    st.header('👤 Người dùng')
    user=st.selectbox('Chọn tên đăng nhập',list(USERS))
    role=USERS[user]; st.info(f'Vai trò: **{role}**')
    page=st.radio('Chức năng',['Dashboard','Dữ liệu & tìm kiếm','Thêm dữ liệu','Nhập Excel','Duyệt dữ liệu','Phân quyền'])
    st.caption('Dữ liệu được lưu trong production.db và không mất khi đóng ứng dụng.')
can_edit=role in ['Nhập liệu','Quản trị']; can_approve=role in ['Duyệt','Quản trị']
df=get_data()

if page=='Dashboard':
    st.subheader('📊 Dashboard quản lý')
    if df.empty: st.warning('Chưa có dữ liệu.'); st.stop()
    df['Date_dt']=pd.to_datetime(df['Date'],errors='coerce')
    c1,c2,c3,c4=st.columns(4)
    c1.metric('Tổng dòng',f"{len(df):,}"); c2.metric('Sản lượng Act (Pcs)',f"{df['Act Pcs'].sum():,.0f}")
    c3.metric('Số Item',df['Item'].nunique()); c4.metric('Chờ duyệt',(df.status=='Chờ duyệt').sum())
    period=st.selectbox('Xem theo',['Ngày','Tuần','Tháng','Năm'])
    freq={'Ngày':'D','Tuần':'W','Tháng':'M','Năm':'Y'}[period]
    d=df.dropna(subset=['Date_dt']).copy(); d['Kỳ']=d['Date_dt'].dt.to_period(freq).astype(str)
    agg=d.groupby('Kỳ',as_index=False)[['Plan Kit','Act Kit','Act Pcs']].sum()
    st.plotly_chart(px.line(agg,x='Kỳ',y=['Plan Kit','Act Kit'],markers=True,title='Kế hoạch và thực tế'),use_container_width=True)
    left,right=st.columns(2)
    with left: st.plotly_chart(px.bar(d.groupby('Machine ID',as_index=False)['Act Pcs'].sum().sort_values('Act Pcs',ascending=False),x='Machine ID',y='Act Pcs',title='Sản lượng theo máy'),use_container_width=True)
    with right: st.plotly_chart(px.pie(d.groupby('Shift',as_index=False)['Act Pcs'].sum(),names='Shift',values='Act Pcs',title='Tỷ trọng theo ca'),use_container_width=True)

elif page=='Dữ liệu & tìm kiếm':
    st.subheader('🔎 Tìm kiếm, lọc và xuất dữ liệu')
    q=st.text_input('Tìm nhanh theo MSS, Item, máy hoặc Mold')
    f1,f2,f3,f4=st.columns(4)
    years=sorted([int(x) for x in df.Year.dropna().unique()],reverse=True)
    year=f1.multiselect('Năm',years); shift=f2.multiselect('Ca',sorted(df.Shift.dropna().astype(str).unique()))
    item=f3.multiselect('Item',sorted(df.Item.dropna().astype(str).unique())); machine=f4.multiselect('Máy',sorted(df['Machine ID'].dropna().astype(str).unique()))
    dates=st.date_input('Khoảng ngày',value=(),help='Chọn ngày bắt đầu và kết thúc')
    view=df.copy()
    if q:
        mask=False
        for c in ['MSS','Item','Machine ID','Mold']: mask=mask|view[c].astype(str).str.contains(q,case=False,na=False)
        view=view[mask]
    if year:view=view[view.Year.isin(year)]
    if shift:view=view[view.Shift.astype(str).isin(shift)]
    if item:view=view[view.Item.astype(str).isin(item)]
    if machine:view=view[view['Machine ID'].astype(str).isin(machine)]
    if isinstance(dates,(tuple,list)) and len(dates)==2: view=view[(pd.to_datetime(view.Date).dt.date>=dates[0])&(pd.to_datetime(view.Date).dt.date<=dates[1])]
    st.success(f'Tìm thấy {len(view):,} dòng')
    showcols=['id','MSS','Year','Date','Product Type','Machine ID','Item','Cavity','Mold','Shift','WT Plan','Plan Kit','WT Act','Act Kit','Act Pcs','status','created_by','approved_by']
    st.dataframe(view[showcols],use_container_width=True,height=430,hide_index=True)
    cols=st.multiselect('Chọn cột muốn xuất',showcols,default=showcols[1:15])
    if cols:
        bio=io.BytesIO()
        with pd.ExcelWriter(bio,engine='openpyxl') as w: view[cols].to_excel(w,index=False,sheet_name='Ket qua loc')
        st.download_button('⬇️ Xuất Excel sau khi lọc',bio.getvalue(),'Du_lieu_san_xuat_da_loc.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',use_container_width=True)
    if can_edit:
        st.divider(); st.subheader('✏️ Sửa hoặc xóa một dòng')
        rid=st.number_input('Nhập ID dòng',min_value=1,step=1)
        selected=df[df.id==rid]
        if not selected.empty:
            r=selected.iloc[0]
            with st.form('edit'):
                e1,e2,e3=st.columns(3); emss=e1.text_input('MSS',str(r.MSS)); edate=e2.date_input('Date',pd.to_datetime(r.Date).date()); eshift=e3.selectbox('Shift',['N','D','9'],index=['N','D','9'].index(r.Shift) if r.Shift in ['N','D','9'] else 0)
                eitem=st.text_input('Item',str(r.Item)); eact=st.number_input('Act (Pcs)',value=float(r['Act Pcs'] or 0)); save=st.form_submit_button('Lưu thay đổi')
                if save:
                    c=conn(); c.execute('UPDATE production SET MSS=?,Date=?,Year=?,Shift=?,Item=?,"Act Pcs"=?,updated_by=?,status=? WHERE id=?',(emss,str(edate),edate.year,eshift,eitem,eact,user,'Chờ duyệt',rid)); c.commit();c.close();st.success('Đã sửa dữ liệu.');st.rerun()
            if st.button('🗑️ Xóa dòng này',type='primary'):
                c=conn();c.execute('DELETE FROM production WHERE id=?',(rid,));c.commit();c.close();st.success('Đã xóa.');st.rerun()

elif page=='Thêm dữ liệu':
    st.subheader('➕ Thêm dữ liệu sản xuất')
    if not can_edit: st.error('Tài khoản này không có quyền thêm dữ liệu.'); st.stop()
    c=conn(); master=pd.read_sql_query('SELECT * FROM item_master ORDER BY Item',c); machines=pd.read_sql_query('SELECT DISTINCT "Machine ID" FROM production WHERE "Machine ID" IS NOT NULL ORDER BY 1',c)['Machine ID'].tolist(); c.close()
    with st.form('add',clear_on_submit=True):
        a,b,c1=st.columns(3); mss=a.text_input('MSS *'); d=b.date_input('Ngày *',date.today()); ptype=c1.selectbox('Product Type',['Injection','Extruder ELASTIC','S Chanel'])
        machine=a.selectbox('Machine ID *',machines or ['280T(PI030)']); item=b.selectbox('Item *',master.Item.astype(str).tolist() or ['']); shift=c1.selectbox('Shift *',['N','D','9'])
        mi=master[master.Item.astype(str)==str(item)]; cavity=float(mi.Cavity.iloc[0]) if not mi.empty and pd.notna(mi.Cavity.iloc[0]) else 0; mold=str(mi.Mold.iloc[0]) if not mi.empty else ''
        st.caption(f'Tự động theo Item: Cavity = {cavity:g} | Mold = {mold}')
        d1,d2,d3=st.columns(3); wtplan=d1.number_input('W.T(hr) (Plan)',min_value=0.0); plankit=d2.number_input('Plan (Kit)',min_value=0.0); wtact=d3.number_input('W.T(hr) (Act)',min_value=0.0)
        actkit=d1.number_input('Act (Kit)',min_value=0.0); actpcs=d2.number_input('Act (Pcs)',min_value=0.0); submit=st.form_submit_button('💾 Lưu dữ liệu',use_container_width=True)
        if submit:
            if not mss.strip(): st.error('Vui lòng nhập MSS.')
            else:
                x=pd.DataFrame([[mss,d.year,d,ptype,machine,item,cavity,mold,shift,wtplan,plankit,wtact,actkit,actpcs]],columns=['MSS','Year','Date','Product Type','Machine ID','Item','Cavity','Mold','Shift','WT Plan','Plan Kit','WT Act','Act Kit','Act Pcs'])
                add,dup=insert_df(x,user); st.success(f'Đã lưu {add} dòng. Trùng lặp: {dup}.')

elif page=='Nhập Excel':
    st.subheader('📥 Nhập dữ liệu từ Excel có sẵn')
    if not can_edit: st.error('Tài khoản này không có quyền nhập Excel.'); st.stop()
    f=st.file_uploader('Chọn file .xlsx',type=['xlsx'])
    if f:
        xls=pd.ExcelFile(f); sh=st.selectbox('Chọn sheet',xls.sheet_names,index=xls.sheet_names.index('Total') if 'Total' in xls.sheet_names else 0)
        preview=pd.read_excel(f,sheet_name=sh); st.dataframe(preview.head(20),use_container_width=True)
        if st.button('Nhập vào kho dữ liệu',type='primary'):
            add,dup=insert_df(preview,user); st.success(f'Nhập thành công {add:,} dòng. Bỏ qua {dup:,} dòng trùng.')

elif page=='Duyệt dữ liệu':
    st.subheader('✅ Duyệt dữ liệu')
    pending=df[df.status=='Chờ duyệt']; st.dataframe(pending[['id','MSS','Date','Machine ID','Item','Shift','Act Pcs','created_by']],use_container_width=True,hide_index=True)
    if not can_approve: st.info('Bạn chỉ được xem. Người duyệt: Thoại, Tuất hoặc Quản trị.'); st.stop()
    ids=st.multiselect('Chọn ID cần duyệt',pending.id.tolist())
    if st.button('Duyệt các dòng đã chọn',disabled=not ids):
        c=conn(); c.executemany("UPDATE production SET status='Đã duyệt',approved_by=? WHERE id=?",[(user,int(i)) for i in ids]);c.commit();c.close();st.success('Đã duyệt dữ liệu.');st.rerun()

else:
    st.subheader('🔐 Danh sách phân quyền')
    perm=pd.DataFrame([{'Tên':u,'Vai trò':r,'Nhập/Sửa/Xóa':'Có' if r in ['Nhập liệu','Quản trị'] else 'Không','Xem':'Có','Duyệt':'Có' if r in ['Duyệt','Quản trị'] else 'Không'} for u,r in USERS.items()])
    st.dataframe(perm,use_container_width=True,hide_index=True)
    st.warning('Bản chạy nội bộ dùng chọn tên. Khi đưa lên Internet nên bổ sung mật khẩu hoặc Microsoft Entra ID.')
