# app.py
import streamlit as st
import pandas as pd
import os
import tempfile
import zipfile
from io import BytesIO
from datetime import datetime
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, PatternFill
from openpyxl import load_workbook

# ------------------ ثوابت (نفس الموجودة في الكود الأصلي) ------------------
PAYER_NAME = "مديرية تربية البصرة"
PAYER_ACCOUNT = "IQ26RAFB002100366585001"
CURRENCY = "IQD"
DETAILS_OF_CHARGES = "SLEV"
REMITTANCE_INFO_TEMPLATE = "SALARY {} {}"
MAX_ROWS_PER_FILE = 4000
MAX_AMOUNT_PER_FILE = 4_500_000_000

BANK_BICS = {
    'RAFB': 'RAFBIQB1098', 'RDBA': 'RDBAIQB1046', 'AIBI': 'AIBIIQBA991',
    'IDBQ': 'IDBQIQBA004', 'AINI': 'AINIIQBA015', 'NBIQ': 'NBIQIQBA830'
}
ARABIC_BANK_NAME_MAP = {
    'RAFB': 'الرافدين', 'RDBA': 'الرشيد', 'AIBI': 'آشور',
    'IDBQ': 'التنمية', 'AINI': 'الطيف', 'NBIQ': 'الأهلي'
}
ALL_BRANCHES_BIC = {
    'RAFBIQB1098', 'RDBAIQB1046', 'AIBIIQBA991', 'IDBQIQBA004',
    'AINIIQBA015', 'AINIIQBA009',
    'NBIQIQBA830', 'NBIQIQBA856', 'NBIQIQBA859', 'NBIQIQBA005',
    'NBIQIQBA860', 'NBIQIQBA862', 'NBIQIQBA849', 'NBIQIQBA865',
    'NBIQIQBA844', 'NBIQIQBA848', 'NBIQIQBA850'
}
BANKS_WITH_DYNAMIC_BRANCHES = ['AINI', 'NBIQ']
BANK_KEYS_FOR_FILTERING = list(BANK_BICS.keys())
ARABIC_MONTHS = {
    1: "كانون الثاني", 2: "شباط", 3: "آذار", 4: "نيسان", 5: "أيار", 6: "حزيران",
    7: "تموز", 8: "آب", 9: "أيلول", 10: "تشرين الأول", 11: "تشرين الثاني", 12: "كانون الأول"
}

# ------------------ دوال مساعدة (مأخوذة ومعدلة من الكود الأصلي) ------------------

def get_receiver_bic_dynamic(row):
    key = row['Bank Key']
    iban = str(row['Iban'])
    if key in BANKS_WITH_DYNAMIC_BRANCHES:
        try:
            branch_code = iban[8:11]
            bic_prefix = key + 'IQBA'
            suggested_bic = bic_prefix + branch_code
            if suggested_bic in ALL_BRANCHES_BIC:
                return suggested_bic
            else:
                return BANK_BICS[key]
        except Exception:
            return BANK_BICS[key]
    else:
        return BANK_BICS.get(key, '')

def adjust_column_width_openpyxl(excel_path, min_width=15, min_width_for_summary=25):
    """
    يعيد ضبط عرض الأعمدة لملف Excel الموجود في المسار excel_path.
    يستخدم openpyxl لقراءة الملف وتعديل column_dimensions.
    """
    wb = load_workbook(excel_path)
    for ws in wb.worksheets:
        for col_cells in ws.columns:
            max_length = 0
            column = get_column_letter(col_cells[0].column)
            for cell in col_cells:
                try:
                    if cell.value is not None:
                        l = len(str(cell.value))
                        if l > max_length:
                            max_length = l
                except:
                    pass
            # استخدم حد أدنى مختلف لورقة الملخص (إذا اسمها يحتوي summary/ملخص)
            use_min = min_width_for_summary if 'ملخص' in ws.title or 'summary' in ws.title.lower() else min_width
            adjusted_width = max(max_length + 3, use_min)
            ws.column_dimensions[column].width = adjusted_width
    wb.save(excel_path)

def set_arabic_number_format_openpyxl(excel_path, sheet_name, column_names, is_currency=False):
    """
    يطبق تنسيق الأرقام العربية (الهندية) لأعمدة محددة داخل ورقة معينة.
    """
    wb = load_workbook(excel_path)
    if sheet_name not in wb.sheetnames:
        wb.save(excel_path); return
    ws = wb[sheet_name]
    number_format = '[$-ar-SA,100]0'
    if is_currency:
        number_format = '[$-ar-SA,100]#,##0.00'
    header = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
    for col_name in column_names:
        if col_name in header:
            col_idx = header.index(col_name) + 1
            col_letter = get_column_letter(col_idx)
            for cell in ws[col_letter][1:]:
                if cell.value is not None:
                    cell.number_format = number_format
    wb.save(excel_path)

# ------------------ دالة إنشاء الملخص (مطابقة للكود الأصلي) ------------------

def create_summary_file_from_outputs(output_files, output_directory):
    """
    يقرأ ملفات الإخراج (قائمة المسارات) وينشئ ملف ملخص هيكلي مطابق للكود الأصلي.
    يرجع مسار ملف الملخص الناتج.
    """
    summary_by_bank = {}
    key_map_reverse = {v: k for k, v in ARABIC_BANK_NAME_MAP.items()}

    # اجمع البيانات من كل ملف
    for file_path in output_files:
        try:
            filename = os.path.basename(file_path)
            df = pd.read_excel(file_path)
            parts = filename.split('_')
            if len(parts) >= 4:
                arabic_bank_name = parts[0]
                branch_code = parts[3]
            else:
                continue
            bank_key = key_map_reverse.get(arabic_bank_name, 'Unknown')
            if bank_key not in summary_by_bank:
                summary_by_bank[bank_key] = {
                    'name_ar': arabic_bank_name,
                    'files': [],
                    'total_employees': 0,
                    'total_amount': 0.0
                }
            num_employees = len(df)
            total_amount = float(df['Amount'].sum()) if 'Amount' in df.columns else 0.0
            summary_by_bank[bank_key]['files'].append({
                'اسم الملف': filename,
                'رمز الفرع': branch_code,
                'عدد المنتسبين': num_employees,
                'المبلغ الإجمالي (د.ع)': total_amount
            })
            summary_by_bank[bank_key]['total_employees'] += num_employees
            summary_by_bank[bank_key]['total_amount'] += total_amount
        except Exception as e:
            # تجاهل ملفات لا تقرأ أو بها خطأ
            continue

    # بناء هيكل الملخص
    full_summary_data = []
    grand_total_employees = 0
    grand_total_amount = 0.0

    FIELD_FILE = 'اسم الملف / المصرف'
    FIELD_BRANCH = 'رمز الفرع / المفتاح'
    FIELD_COUNT = 'عدد المنتسبين (الصفوف)'
    FIELD_AMOUNT = 'المبلغ الإجمالي (د.ع)'

    sorted_bank_keys = sorted(summary_by_bank.keys())
    for bank_key in sorted_bank_keys:
        bank_data = summary_by_bank[bank_key]
        for file_data in bank_data['files']:
            full_summary_data.append({
                FIELD_FILE: file_data['اسم الملف'],
                FIELD_BRANCH: file_data['رمز الفرع'],
                FIELD_COUNT: file_data['عدد المنتسبين'],
                FIELD_AMOUNT: round(file_data['المبلغ الإجمالي (د.ع)'], 2)
            })
        full_summary_data.append({
            FIELD_FILE: f"**المجموع الكلي لـ {bank_data['name_ar']}**",
            FIELD_BRANCH: bank_key,
            FIELD_COUNT: bank_data['total_employees'],
            FIELD_AMOUNT: round(bank_data['total_amount'], 2)
        })
        full_summary_data.append({FIELD_FILE: '', FIELD_BRANCH: '', FIELD_COUNT: '', FIELD_AMOUNT: ''})
        grand_total_employees += bank_data['total_employees']
        grand_total_amount += bank_data['total_amount']

    full_summary_data.append({
        FIELD_FILE: "**المجموع الكلي النهائي لكافة المصارف**",
        FIELD_BRANCH: "GRAND TOTAL",
        FIELD_COUNT: grand_total_employees,
        FIELD_AMOUNT: round(grand_total_amount, 2)
    })

    df_full_summary = pd.DataFrame(full_summary_data)

    # احفظ ملف الملخص مع تطبيق تنسيقات بسيطة
    date_str = datetime.now().strftime('%Y%m%d_%H%M%S')
    summary_output_file = os.path.join(output_directory, f"Summary_Report_{date_str}.xlsx")
    with pd.ExcelWriter(summary_output_file, engine='openpyxl') as writer:
        df_full_summary.to_excel(writer, index=False, sheet_name='ملخص_هيكلي_كامل')
    # ضبط أعمدة وتهيئة تنسيقات الأرقام
    adjust_column_width_openpyxl(summary_output_file)
    set_arabic_number_format_openpyxl(summary_output_file, 'ملخص_هيكلي_كامل', [FIELD_COUNT], is_currency=False)
    set_arabic_number_format_openpyxl(summary_output_file, 'ملخص_هيكلي_كامل', [FIELD_AMOUNT], is_currency=True)

    # تطبيق تلوين للمجاميع (نفس ألوان الكود الأصلي) - نقوم بذلك عبر openpyxl الآن
    wb = load_workbook(summary_output_file)
    ws = wb['ملخص_هيكلي_كامل']
    total_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    grand_total_fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
    bold_font = Font(bold=True, name="Arial")

    # ابدأ من الصف الثاني لأن الأولى رؤوس
    current_row = 2
    for index, row in df_full_summary.iterrows():
        cell_val = str(row[FIELD_FILE])
        if "**المجموع الكلي لـ" in cell_val:
            for col_idx in range(1, len(row) + 1):
                cell = ws.cell(row=current_row, column=col_idx)
                cell.fill = total_fill
                cell.font = bold_font
        elif "**المجموع الكلي النهائي" in cell_val:
            for col_idx in range(1, len(row) + 1):
                cell = ws.cell(row=current_row, column=col_idx)
                cell.fill = grand_total_fill
                cell.font = bold_font
        current_row += 1

    wb.save(summary_output_file)
    return summary_output_file

# ------------------ دالة المعالجة الأساسية (مطابقة الكود الأصلي) ------------------

def process_excel_data_streamlit(input_file_path_or_buffer, output_directory, st_write_progress=None):
    """
    input_file_path_or_buffer: مسار الملف أو buffer (streamlit UploadedFile)
    يعيد قائمة مسارات ملفات الإخراج المنشأة.
    """
    df = pd.read_excel(input_file_path_or_buffer)
    required_cols = ['الاسم', 'Iban', 'الراتب الصافي']
    if not all(col in df.columns for col in required_cols):
        raise ValueError(f"الملف يجب أن يحتوي على الأعمدة: {', '.join(required_cols)}")
    df['الراتب الصافي'] = pd.to_numeric(df['الراتب الصافي'], errors='coerce')
    df = df.dropna(subset=['الراتب الصافي', 'Iban', 'الاسم'])
    today = datetime.now()
    date_str = today.strftime('%Y%m%d')
    date_ref = today.strftime('%Y%m%d')
    current_year = today.strftime('%Y')
    current_month_arabic = ARABIC_MONTHS.get(today.month, "شهر غير محدد")

    df['Value Date'] = date_str
    df['Payer Name'] = PAYER_NAME
    df['Payer Acount'] = PAYER_ACCOUNT
    df['Amount'] = df['الراتب الصافي']
    df['Currency'] = CURRENCY
    df['Details of Charges'] = DETAILS_OF_CHARGES
    df['Beneficiary Name'] = df['الاسم']
    df['Beneficiary Acount'] = df['Iban']
    remittance_info = REMITTANCE_INFO_TEMPLATE.format(current_year, current_month_arabic)
    df['Remittance Information'] = remittance_info
    df['Bank Key'] = df['Iban'].astype(str).str[4:8]
    df_filtered = df[df['Bank Key'].isin(BANK_KEYS_FOR_FILTERING)].copy()
    df_filtered['Receiver BIC'] = df_filtered.apply(get_receiver_bic_dynamic, axis=1)
    df_filtered['Reference'] = date_ref + ' ' + df_filtered['Iban'].astype(str)

    final_cols = [
        'Reference', 'Value Date', 'Payer Name', 'Payer Acount', 'Amount',
        'Currency', 'Receiver BIC', 'Beneficiary Name', 'Beneficiary Acount',
        'Remittance Information', 'Details of Charges'
    ]
    df_final = df_filtered[final_cols]
    grouped_by_bank_bic = df_final.groupby('Receiver BIC')

    created_files = []
    file_count = 0
    for bic, bank_df in grouped_by_bank_bic:
        bank_key = bic[:4]
        arabic_bank_name = ARABIC_BANK_NAME_MAP.get(bank_key, 'مصرف_غير_معروف')
        num_rows = len(bank_df)
        start_row = 0
        file_index = 1
        # progress write (اختياري)
        if st_write_progress:
            st_write_progress(f"بدء تقسيم بيانات بنك {arabic_bank_name} - فرع {bic[-3:]}...")

        while start_row < num_rows:
            end_row = min(start_row + MAX_ROWS_PER_FILE, num_rows)
            current_slice = bank_df.iloc[start_row:end_row]
            total_amount = current_slice['Amount'].sum()
            while total_amount > MAX_AMOUNT_PER_FILE and len(current_slice) > 1:
                end_row -= 1
                current_slice = bank_df.iloc[start_row:end_row]
                total_amount = current_slice['Amount'].sum()
            if total_amount > MAX_AMOUNT_PER_FILE:
                current_slice = bank_df.iloc[start_row:start_row+1]
                end_row = start_row + 1
            output_file = os.path.join(output_directory, f"{arabic_bank_name}_الملف_{file_index}_{bic[-3:]}_{date_str}.xlsx")
            with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                current_slice.to_excel(writer, index=False, sheet_name='Sheet1')
            adjust_column_width_openpyxl(output_file)
            created_files.append(output_file)
            file_count += 1
            if st_write_progress:
                st_write_progress(f"تم إنشاء ملف: {os.path.basename(output_file)} — عدد الصفوف: {len(current_slice)}")
            start_row = end_row
            file_index += 1

    if st_write_progress:
        st_write_progress(f"اكتملت المعالجة بنجاح. تم إنشاء {file_count} ملف إخراج.")
    return created_files

# ------------------ واجهة Streamlit ------------------

st.set_page_config(page_title="معالج ملفات الرواتب - البصرة", layout="wide")
st.title("📊 معالج ملفات الرواتب (Streamlit) - البصرة")
st.markdown("ارفع ملف Excel (يحتوي الأعمدة: **الاسم**, **Iban**, **الراتب الصافي**) ثم اضغط **بدء المعالجة**.")

# عرض كل الأعمدة عند الطباعة
pd.set_option('display.max_columns', None)

uploaded_file = st.file_uploader("اختر ملف Excel (xlsx) للمعالجة", type=['xlsx'])
if uploaded_file:
    try:
        df_preview = pd.read_excel(uploaded_file)
        st.subheader("معاينة محتوى ملف الإدخال (كل الأعمدة تظهر):")
        st.dataframe(df_preview)  # يعرض كامل الأعمدة بفضل pd.set_option
    except Exception as e:
        st.error(f"خطأ بقراءة الملف: {e}")

col1, col2 = st.columns([1,1])
with col1:
    run_button = st.button("🚀 بدء المعالجة وإنشاء الملفات")
with col2:
    make_summary_check = st.checkbox("إنشاء ملف الملخص الإحصائي (Summary) بعد المعالجة", value=True)

if run_button:
    if not uploaded_file:
        st.error("يرجى رفع ملف Excel أولاً.")
    else:
        with st.spinner("⏳ جاري المعالجة... انتظر حتى يظهر الزر لتحميل النتائج."):
            try:
                with tempfile.TemporaryDirectory() as tmpdir:
                    # 1) معالجة الملف وإنشاء ملفات البنوك
                    status_holder = st.empty()
                    def status_write(msg):
                        status_holder.info(msg)

                    created = process_excel_data_streamlit(uploaded_file, tmpdir, st_write_progress=status_write)

                    # 2) إنشاء ملف الملخص إذا تم طلبه
                    summary_path = None
                    if make_summary_check:
                        status_write("⏳ جاري إنشاء الملخص الإحصائي...")
                        summary_path = create_summary_file_from_outputs(created, tmpdir)
                        status_write(f"✔️ تم إنشاء الملخص: {os.path.basename(summary_path)}")

                    # 3) zip كل الملفات (نتائج + ملخص إن وُجد)
                    zip_bytes_io = BytesIO()
                    zip_name = f"نتائج_الرواتب_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
                    with zipfile.ZipFile(zip_bytes_io, mode='w', compression=zipfile.ZIP_DEFLATED) as zf:
                        for f in created:
                            zf.write(f, os.path.basename(f))
                        if summary_path:
                            zf.write(summary_path, os.path.basename(summary_path))
                    zip_bytes_io.seek(0)

                    # 4) عرض نتائج للمستخدم وروابط تحميل
                    st.success(f"اكتملت المعالجة. تم إنشاء {len(created)} ملف إخراج.")
                    st.subheader("قائمة الملفات المنشأة (أسماء):")
                    for f in created:
                        st.write("- " + os.path.basename(f))
                    if summary_path:
                        st.write("- " + os.path.basename(summary_path))

                    st.download_button(
                        label="⬇️ تحميل الملفات المضغوطة (ZIP)",
                        data=zip_bytes_io,
                        file_name=zip_name,
                        mime="application/zip"
                    )

                    # 5) عرض أول ملف وملف الملخص في الواجهة كتفحص سريع (إن وُجد)
                    if created:
                        st.subheader("معاينة أول ملف ناتج (Sheet1):")
                        try:
                            df_first = pd.read_excel(created[0])
                            st.dataframe(df_first)
                        except Exception as e:
                            st.warning(f"تعذر عرض معاينة أول ملف: {e}")
                    if summary_path:
                        st.subheader("معاينة ملف الملخص الهيكلي:")
                        try:
                            df_summary = pd.read_excel(summary_path, sheet_name='ملخص_هيكلي_كامل')
                            st.dataframe(df_summary)
                        except Exception as e:
                            st.warning(f"تعذر عرض الملخص: {e}")

            except Exception as e:
                st.error(f"حدث خطأ أثناء المعالجة: {e}")
