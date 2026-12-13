import streamlit as st
import pandas as pd
import io
from cleaner import ExcelCleaner

# ─── إعدادات الصفحة ───
st.set_page_config(
    page_title="Excel Cleaner Pro",
    page_icon="🧹",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ─── تصميم CSS مخصص ───
st.markdown("""
    <style>
    .main { background-color: #f8f9fa; }
    .stButton>button { width: 100%; border-radius: 5px; height: 3em; background-color: #0F172A; color: white; }
    .stDownloadButton>button { width: 100%; border-radius: 5px; height: 3em; background-color: #10B981; color: white; }
    h1 { color: #1E3A8A; text-align: center; }
    </style>
""", unsafe_allow_html=True)

st.title("🧹 Excel Cleaner Pro")
st.markdown("<p style='text-align: center; color: gray;'>أداة تنظيف وتجهيز ملفات الإكسيل الاحترافية</p>", unsafe_allow_html=True)

# ─── التبويبات ───
tab1, tab2, tab3 = st.tabs(["🧹 تنظيف البيانات", "🔗 دمج الملفات", "🔄 تحويل الصيغ"])

# ═══════════════════════════════════════════════════
# التبويب الأول: التنظيف
# ═══════════════════════════════════════════════════
with tab1:
    uploaded_file = st.file_uploader("📂 اختر ملف إكسيل للتنظيف (xlsx, xls)", type=["xlsx", "xls"], key="clean_uploader")
    
    if uploaded_file is not None:
        try:
            df_original = pd.read_excel(uploaded_file)
            
            st.subheader("📊 البيانات الأصلية")
            st.dataframe(df_original.head(10), use_container_width=True)
            
            col1, col2, col3 = st.columns(3)
            col1.metric("عدد الصفوف", len(df_original))
            col2.metric("عدد الأعمدة", len(df_original.columns))
            col3.metric("القيم الفارغة", df_original.isna().sum().sum())

            st.sidebar.header("⚙️ إعدادات التنظيف")
            opt_empty_rows = st.sidebar.checkbox("مسح الصفوف الفارغة تماماً", value=True)
            opt_empty_cols = st.sidebar.checkbox("مسح الأعمدة الفارغة تماماً", value=True)
            opt_duplicates = st.sidebar.checkbox("إزالة الصفوف المكررة", value=True)
            opt_spaces = st.sidebar.checkbox("تنظيف المسافات الزائدة", value=True)
            opt_arabic = st.sidebar.checkbox("توحيد الحروف العربية (أ إ -> ا)", value=False)
            opt_dates = st.sidebar.checkbox("تنسيق التواريخ (YYYY-MM-DD)", value=False)

            if st.button("🚀 ابدأ التنظيف الآن"):
                with st.spinner("⏳ جاري تنظيف البيانات..."):
                    cleaner = ExcelCleaner(df_original)
                    
                    if opt_empty_rows: cleaner.remove_empty_rows()
                    if opt_empty_cols: cleaner.remove_empty_columns()
                    if opt_duplicates: cleaner.remove_duplicates()
                    if opt_spaces: cleaner.clean_text()
                    if opt_arabic: cleaner.fix_arabic_letters()
                    if opt_dates: cleaner.format_dates()
                    
                    df_clean, report = cleaner.get_data()

                    st.success("✅ تم تنظيف البيانات بنجاح!")
                    
                    st.subheader("📝 تقرير التنظيف")
                    c1, c2, c3, c4 = st.columns(4)
                    c1.metric("صفوف محذوفة", report["rows_removed"])
                    c2.metric("أعمدة محذوفة", report["empty_cols_removed"])
                    c3.metric("تكرارات محذوفة", report["duplicates_removed"])
                    c4.metric("تواريخ تم تنسيقها", report["dates_fixed"])

                    st.subheader("✨ البيانات بعد التنظيف")
                    st.dataframe(df_clean.head(10), use_container_width=True)

                    # تصدير
                    output = io.BytesIO()
                    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                        df_clean.to_excel(writer, index=False, sheet_name='Clean_Data')
                        worksheet = writer.sheets['Clean_Data']
                        for i, col in enumerate(df_clean.columns):
                            column_len = max(df_clean[col].astype(str).map(len).max(), len(col)) + 2
                            worksheet.set_column(i, i, column_len)
                    
                    processed_data = output.getvalue()
                    
                    st.download_button(
                        label="📥 تحميل الملف النظيف",
                        data=processed_data,
                        file_name="clean_data.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )
                    
        except Exception as e:
            st.error(f"❌ حدث خطأ: {e}")
    else:
        st.info("👆 الرجاء رفع ملف إكسيل لبدء العملية.")

# ═══════════════════════════════════════════════════
# التبويب الثاني: دمج الملفات
# ═══════════════════════════════════════════════════
with tab2:
    st.subheader("🔗 دمج ملفين إكسيل في ملف واحد")
    st.write("ارفع ملفين، وسنقوم بدمجهم فوق بعض (Append) في ملف واحد.")
    
    col_a, col_b = st.columns(2)
    with col_a:
        file1 = st.file_uploader("الملف الأول", type=["xlsx", "xls"], key="merge1")
    with col_b:
        file2 = st.file_uploader("الملف الثاني", type=["xlsx", "xls"], key="merge2")
        
    if file1 and file2:
        if st.button("🔗 دمج الملفات"):
            try:
                df1 = pd.read_excel(file1)
                df2 = pd.read_excel(file2)
                
                # دمج الملفات (فوق بعض)
                df_merged = pd.concat([df1, df2], ignore_index=True)
                
                st.success(f"✅ تم الدمج بنجاح! إجمالي الصفوف: {len(df_merged)}")
                st.dataframe(df_merged.head(10), use_container_width=True)
                
                # تصدير
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    df_merged.to_excel(writer, index=False, sheet_name='Merged_Data')
                merged_data = output.getvalue()
                
                st.download_button(
                    label="📥 تحميل الملف المدمج",
                    data=merged_data,
                    file_name="merged_data.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            except Exception as e:
                st.error(f"❌ حدث خطأ في الدمج: {e}")

# ═══════════════════════════════════════════════════
# التبويب الثالث: تحويل الصيغ
# ═══════════════════════════════════════════════════
with tab3:
    st.subheader("🔄 تحويل الصيغ (Excel -> CSV / JSON)")
    file_convert = st.file_uploader("اختر ملف إكسيل للتحويل", type=["xlsx", "xls"], key="convert_uploader")
    
    if file_convert:
        try:
            df_conv = pd.read_excel(file_convert)
            st.dataframe(df_conv.head(5), use_container_width=True)
            
            format_choice = st.radio("اختر الصيغة التي تريد التحويل إليها:", ["CSV", "JSON"], horizontal=True)
            
            if st.button("🔄 تحويل الملف"):
                if format_choice == "CSV":
                    csv_data = df_conv.to_csv(index=False).encode('utf-8-sig')
                    st.download_button(
                        label="📥 تحميل ملف CSV",
                        data=csv_data,
                        file_name="converted_data.csv",
                        mime="text/csv"
                    )
                elif format_choice == "JSON":
                    json_data = df_conv.to_json(orient="records", force_ascii=False).encode('utf-8')
                    st.download_button(
                        label="📥 تحميل ملف JSON",
                        data=json_data,
                        file_name="converted_data.json",
                        mime="application/json"
                    )
        except Exception as e:
            st.error(f"❌ حدث خطأ في التحويل: {e}")