from io import BytesIO
from hashlib import sha256
import streamlit as st
from report_engine import read, report

st.set_page_config(page_title='گزارش پایان شیفت',layout='wide')
st.title('گزارش پایان شیفت')
st.caption('فایل اکسل را بارگذاری کنید، تاریخ و شیفت را انتخاب کنید و متن گزارش را پیش از ارسال بررسی کنید.')
upload=st.file_uploader('فایل اکسل',type=['xlsx'])
if upload is None:
    st.stop()

payload=upload.getvalue()
fingerprint=sha256(payload).hexdigest()
try:
    if st.session_state.get('workbook_id') != fingerprint:
        st.session_state['workbook_data']=dict(read(BytesIO(payload)))
        st.session_state['workbook_id']=fingerprint
    data=st.session_state['workbook_data']
except Exception as exc:
    st.error(f'خواندن فایل ناموفق بود: {exc}')
    st.stop()
if not data:
    st.warning('ردیفی با تاریخ و شماره شیفت معتبر پیدا نشد.')
    st.stop()
a,b,c,d=st.columns(4)
days=sorted({day for day,_ in data},reverse=True)
day=a.selectbox('تاریخ',days,format_func=lambda x:f'{x[:4]}/{x[4:6]}/{x[6:]}')
shift=b.selectbox('شماره شیفت',sorted(s for dt,s in data if dt==day))
name=c.text_input('عنوان شیفت','عصر کار')
site=d.text_input('سایت','سایت شمال')
a,b,c=st.columns(3)
transfer=a.text_area('انتقالات دستی؛ هر مسیر یک خط',placeholder='TK 602 → TK 40004')
roster=b.text_area('فهرست واحدها','CDU8\nMerox67\nMerox87')
feeds=c.text_area('خوراک و محصولات؛ هر واحد یک خط',placeholder='CDU8: خوراک T5003 | محصول T3010')
result=report(data[day,shift],day,f'{name} (شیفت {shift})',site,transfer,feeds,roster)
edited=st.text_area('پیش‌نمایش قابل ویرایش (برای کپی، متن را انتخاب کنید)',result,height=560,key='report_'+sha256(result.encode()).hexdigest())
st.download_button('دانلود گزارش متنی',edited.encode('utf-8-sig'),f'shift-{day}-{shift}.txt',mime='text/plain')
