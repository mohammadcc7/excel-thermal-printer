import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
import subprocess
import platform


def format_txt_cell(v):
    if v is None:
        return ''
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, (int, float)):
        if isinstance(v, float) and v.is_integer():
            return str(int(v))
        return str(round(v, 6)).rstrip('0').rstrip('.')
    text = str(v).strip()
    try:
        num = float(text)
        if num.is_integer():
            return str(int(num))
    except ValueError:
        pass
    return text


def format_number_clean(val):
    if val is None or str(val).strip() == '':
        return 0
    try:
        num = float(val)
        if num.is_integer():
            return int(num)
        return round(num, 2)
    except (ValueError, TypeError):
        return val


def detect_sales_columns(ws_src):
    header_row = 1
    for r in range(1, min(15, ws_src.max_row + 1)):
        row_vals = [str(ws_src.cell(row=r, column=c).value or '').strip() for c in range(1, ws_src.max_column + 1)]
        if any(k in row_vals for k in ['المادة', 'اسم المادة', 'تجهيز', 'الكمية', 'كمية', 'اسم العميل', 'العميل', 'المحل']):
            header_row = r
            break

    col_item, col_client, col_qty = (3, 5, 6)
    for c in range(1, ws_src.max_column + 1):
        val = str(ws_src.cell(row=header_row, column=c).value or '').strip()
        if val in ['المادة', 'اسم المادة']:
            col_item = c
        elif val in ['اسم العميل', 'العميل', 'المحل', 'اسم المحل']:
            col_client = c
        elif val in ['تجهيز', 'الكمية', 'كمية', 'المطلوب']:
            col_qty = c

    return header_row, col_item, col_client, col_qty


def format_sales_orders_custom(input_path, output_path, selected_items, report_title, remove_empty=True):
    wb_src = openpyxl.load_workbook(input_path, data_only=True)
    ws_src = wb_src.active
    header_row, col_item, col_client, col_qty = detect_sales_columns(ws_src)

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = report_title
    ws_out.views.sheetView[0].rightToLeft = True
    ws_out.append(['المادة', 'اسم العميل', 'الكمية'])
    totals_per_item = {}

    for r in range(header_row + 1, ws_src.max_row + 1):
        qty_val = ws_src.cell(row=r, column=col_qty).value
        if remove_empty and (qty_val is None or str(qty_val).strip() in ['', '0', 'None', '0.0']):
            continue
        item_val = str(ws_src.cell(row=r, column=col_item).value or '').strip()
        client_val = str(ws_src.cell(row=r, column=col_client).value or '').strip()
        if selected_items and item_val not in selected_items:
            continue
        try:
            num_qty = float(qty_val)
        except (ValueError, TypeError):
            num_qty = 0.0
        if remove_empty and num_qty == 0:
            continue

        qty_clean = int(num_qty) if num_qty.is_integer() else round(num_qty, 2)
        totals_per_item[item_val] = totals_per_item.get(item_val, 0.0) + num_qty
        ws_out.append([item_val, client_val, qty_clean])

    ws_out.append([])
    total_rows_start = ws_out.max_row + 1
    for item, total in totals_per_item.items():
        total_formatted = int(total) if float(total).is_integer() else round(total, 2)
        ws_out.append([f'مجموع {item}', 'الإجمالي', total_formatted])

    font_header = Font(name='Arial', size=12, bold=True, color='FFFFFF')
    font_body = Font(name='Arial', size=11, bold=True, color='000000')
    font_total = Font(name='Arial', size=12, bold=True, color='000000')
    fill_header = PatternFill(start_color='000000', end_color='000000', fill_type='solid')
    fill_zebra = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    fill_total = PatternFill(start_color='E2E2E2', end_color='E2E2E2', fill_type='solid')
    thin_side = Side(style='thin', color='000000')
    double_side = Side(style='double', color='000000')
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_side)
    center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws_out.row_dimensions[1].height = 28
    for r in range(1, ws_out.max_row + 1):
        if r > 1:
            ws_out.row_dimensions[r].height = 25
        is_header = r == 1
        is_total_row = r >= total_rows_start
        if not is_header and ws_out.cell(row=r, column=1).value is None:
            ws_out.row_dimensions[r].height = 10
            continue
        for c in range(1, 4):
            cell = ws_out.cell(row=r, column=c)
            cell.alignment = center_alignment
            if is_header:
                cell.font = font_header
                cell.border = border_all
                cell.fill = fill_header
            elif is_total_row:
                cell.font = font_total
                cell.border = border_total
                cell.fill = fill_total
            else:
                cell.font = font_body
                cell.border = border_all
                if r % 2 == 0:
                    cell.fill = fill_zebra

    ws_out.column_dimensions['A'].width = 18
    ws_out.column_dimensions['B'].width = 18
    ws_out.column_dimensions['C'].width = 8
    ws_out.page_margins.left = ws_out.page_margins.right = 0.0
    ws_out.page_margins.top = ws_out.page_margins.bottom = 0.01
    ws_out.page_setup.orientation = ws_out.ORIENTATION_PORTRAIT
    ws_out.sheet_properties.pageSetUpPr.fitToPage = True
    ws_out.page_setup.fitToWidth = 1
    ws_out.page_setup.fitToHeight = 1
    wb_out.save(output_path)


def format_by_client_grouped(input_path, output_path, selected_items, report_title, remove_empty=True):
    """
    يستخرج المواد المحددة من ملف حركة المواد المطلوبة ويرتبها حسب المحل (اسم العميل)
    مع تجميع الكميات لكل محل ضمن كل مادة وإضافة مجموع عام لكل مادة في النهاية.
    """
    wb_src = openpyxl.load_workbook(input_path, data_only=True)
    ws_src = wb_src.active
    header_row, col_item, col_client, col_qty = detect_sales_columns(ws_src)

    # {item_name: {client_name: qty}}
    grouped_data = {item: {} for item in selected_items}
    grand_totals = {item: 0.0 for item in selected_items}

    for r in range(header_row + 1, ws_src.max_row + 1):
        item_val = str(ws_src.cell(row=r, column=col_item).value or '').strip()
        if item_val not in selected_items:
            continue

        client_val = str(ws_src.cell(row=r, column=col_client).value or '').strip() or 'بدون محل'
        qty_val = ws_src.cell(row=r, column=col_qty).value

        if remove_empty and (qty_val is None or str(qty_val).strip() in ['', '0', 'None', '0.0']):
            continue

        try:
            num_qty = float(qty_val)
        except (ValueError, TypeError):
            num_qty = 0.0

        if remove_empty and num_qty == 0:
            continue

        grouped_data[item_val][client_val] = grouped_data[item_val].get(client_val, 0.0) + num_qty
        grand_totals[item_val] += num_qty

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = report_title
    ws_out.views.sheetView[0].rightToLeft = True
    ws_out.append(['اسم العميل', 'المادة', 'الكمية'])

    row_types = {1: 'header'}
    current_row = 2

    # الفرز حسب المحل (اسم العميل) لكل مادة
    for item in selected_items:
        clients_dict = grouped_data.get(item, {})
        sorted_clients = sorted(clients_dict.keys(), key=lambda x: x.strip())

        for client in sorted_clients:
            qty = clients_dict[client]
            qty_clean = int(qty) if float(qty).is_integer() else round(qty, 2)
            ws_out.append([client, item, qty_clean])
            row_types[current_row] = 'body'
            current_row += 1

        if sorted_clients:
            item_sum = grand_totals[item]
            sum_clean = int(item_sum) if float(item_sum).is_integer() else round(item_sum, 2)
            ws_out.append(['الإجمالي', f'مجموع {item}', sum_clean])
            row_types[current_row] = 'subtotal'
            current_row += 1

            # فاصل بسيط بين المادتين إن وُجدت بيانات لكليهما
            ws_out.append([])
            row_types[current_row] = 'spacer'
            current_row += 1

    # إزالة الفاصل الأخير إن وُجد
    if row_types.get(current_row - 1) == 'spacer':
        ws_out.delete_rows(current_row - 1, 1)
        row_types.pop(current_row - 1, None)
        current_row -= 1

    font_header = Font(name='Arial', size=12, bold=True, color='FFFFFF')
    font_body = Font(name='Arial', size=11, bold=True, color='000000')
    font_total = Font(name='Arial', size=12, bold=True, color='000000')
    fill_header = PatternFill(start_color='000000', end_color='000000', fill_type='solid')
    fill_zebra = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    fill_total = PatternFill(start_color='E2E2E2', end_color='E2E2E2', fill_type='solid')
    thin_side = Side(style='thin', color='000000')
    double_side = Side(style='double', color='000000')
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_side)
    center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws_out.row_dimensions[1].height = 28
    for r in range(1, ws_out.max_row + 1):
        rtype = row_types.get(r, 'body')
        if rtype == 'spacer':
            ws_out.row_dimensions[r].height = 10
            continue
        ws_out.row_dimensions[r].height = 25 if r > 1 else 28

        for c in range(1, 4):
            cell = ws_out.cell(row=r, column=c)
            cell.alignment = center_alignment
            if rtype == 'header':
                cell.font = font_header
                cell.border = border_all
                cell.fill = fill_header
            elif rtype == 'subtotal':
                cell.font = font_total
                cell.border = border_total
                cell.fill = fill_total
            else:
                cell.font = font_body
                cell.border = border_all
                if r % 2 == 0:
                    cell.fill = fill_zebra

    ws_out.column_dimensions['A'].width = 18
    ws_out.column_dimensions['B'].width = 18
    ws_out.column_dimensions['C'].width = 8
    ws_out.page_margins.left = ws_out.page_margins.right = 0.0
    ws_out.page_margins.top = ws_out.page_margins.bottom = 0.01
    ws_out.page_setup.orientation = ws_out.ORIENTATION_PORTRAIT
    ws_out.sheet_properties.pageSetUpPr.fitToPage = True
    ws_out.page_setup.fitToWidth = 1
    ws_out.page_setup.fitToHeight = 1
    wb_out.save(output_path)


def format_standard_two_column_sheet(input_path, output_path, report_title):
    wb_src = openpyxl.load_workbook(input_path, data_only=True)
    ws_src = wb_src.active
    data = []
    for row in ws_src.iter_rows(values_only=True):
        if any(row):
            valid_vals = [v for v in row if v is not None and str(v).strip() != '']
            if len(valid_vals) >= 2:
                item_name = valid_vals[0]
                qty = valid_vals[-1]
                data.append([item_name, qty])
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = report_title
    ws_out.views.sheetView[0].rightToLeft = True
    ws_out.merge_cells('A1:B1')
    ws_out['A1'] = report_title
    ws_out['A2'] = 'اسم المادة'
    ws_out['B2'] = 'المطلوب'
    for r in data:
        item_name, qty = (r[0], r[1])
        if item_name in ('اسم المادة', None) or str(item_name).strip() == '':
            continue
        try:
            val_float = float(qty)
            formatted_qty = int(val_float) if val_float.is_integer() else round(val_float, 2)
        except (ValueError, TypeError):
            formatted_qty = qty
        ws_out.append([item_name, formatted_qty])
    font_title = Font(name='Arial', size=16, bold=True)
    font_header = Font(name='Arial', size=14, bold=True, color='FFFFFF')
    font_body = Font(name='Arial', size=13, bold=True)
    fill_header = PatternFill(start_color='000000', end_color='000000', fill_type='solid')
    fill_zebra = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    thin_side = Side(style='thin', color='000000')
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws_out.row_dimensions[1].height = 32
    ws_out['A1'].font = font_title
    ws_out['A1'].alignment = center_align
    ws_out.row_dimensions[2].height = 28
    for c in range(1, 3):
        cell = ws_out.cell(row=2, column=c)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = center_align
        cell.border = border_all
    for r in range(3, ws_out.max_row + 1):
        ws_out.row_dimensions[r].height = 26
        for c in range(1, 3):
            cell = ws_out.cell(row=r, column=c)
            cell.font = font_body
            cell.alignment = center_align
            cell.border = border_all
            if r % 2 == 1:
                cell.fill = fill_zebra
    ws_out.column_dimensions['A'].width = 28
    ws_out.column_dimensions['B'].width = 15
    ws_out.page_margins.left = ws_out.page_margins.right = 0.0
    ws_out.page_margins.top = ws_out.page_margins.bottom = 0.01
    ws_out.page_setup.orientation = ws_out.ORIENTATION_PORTRAIT
    ws_out.sheet_properties.pageSetUpPr.fitToPage = True
    ws_out.page_setup.fitToWidth = 1
    ws_out.page_setup.fitToHeight = 1
    wb_out.save(output_path)


def print_excel_file(file_path):
    try:
        if platform.system() == 'Windows':
            os.startfile(file_path, 'print')
            return True
        else:
            subprocess.run(['lpr', file_path], check=True)
            return True
    except Exception as e:
        return str(e)


class App:
    def __init__(self, root):
        self.root = root
        self.root.title('منسق طلبات الأمين الحراري الشامل (مع محول TXT)')
        self.root.geometry('620x560')
        self.root.resizable(False, False)

        self.current_files = []
        self.txt_converter_files = []

        # --- قسم منسق طلبات الأمين (البرنامج الرئيسي) ---
        lbl_title = tk.Label(root, text='منسق ملفات الأمين للطابعة الحرارية (8سم)', font=('Arial', 13, 'bold'))
        lbl_title.pack(pady=8)

        frame_controls = tk.LabelFrame(root, text='إعدادات ومعالجة التقارير الحرارية', font=('Arial', 10, 'bold'))
        frame_controls.pack(fill='x', padx=15, pady=5)

        frame_type = tk.Frame(frame_controls)
        frame_type.pack(pady=5, fill='x', padx=10)
        tk.Label(frame_type, text='نوع التقرير:', font=('Arial', 10, 'bold')).pack(side='right', padx=5)
        self.file_type_var = tk.StringVar(value='تعرّف تلقائي')
        self.combo_type = ttk.Combobox(
            frame_type,
            textvariable=self.file_type_var,
            values=[
                'تعرّف تلقائي',
                'محلاية + خمس مواد',
                'حليب مطبوخ وجبنة حلوم',
                'ورقة الفرن',
                'هرايس بانواعها',
                'مستودع الجاهز'
            ],
            state='readonly',
            font=('Arial', 10, 'bold'),
            width=24
        )
        self.combo_type.pack(side='right', padx=5)

        self.chk_var = tk.BooleanVar(value=True)
        chk = tk.Checkbutton(frame_controls, text='حذف الصفوف فارغة/صفرية الكمية تلقائياً', variable=self.chk_var, font=('Arial', 9))
        chk.pack(anchor='e', padx=15, pady=2)

        self.direct_print_var = tk.BooleanVar(value=False)
        chk_print = tk.Checkbutton(frame_controls, text='إرسال الملفات للطابعة الحرارية مباشرة بعد إنتاجها', variable=self.direct_print_var, font=('Arial', 9, 'bold'), fg='#d9534f')
        chk_print.pack(anchor='e', padx=15, pady=2)

        frame_btns = tk.Frame(root)
        frame_btns.pack(pady=8)
        btn_select = tk.Button(frame_btns, text='📂 اختر ملف أو عدة ملفات Excel', font=('Arial', 10, 'bold'), bg='#007bff', fg='white', padx=10, pady=5, command=self.load_files_dialog)
        btn_select.pack(side='left', padx=5)

        self.lbl_files_status = tk.Label(root, text='لم يتم اختيار أي ملف للتقارير الحرارية', font=('Arial', 9), fg='gray')
        self.lbl_files_status.pack(pady=2)

        self.btn_process = tk.Button(root, text='⚡ معالجة واستخراج جميع الملفات إلى مجلد سطح المكتب', font=('Arial', 11, 'bold'), bg='#28a745', fg='white', padx=15, pady=7, state='disabled', command=self.process_files)
        self.btn_process.pack(pady=8)

        # --- قسم أداة تحويل Excel إلى TXT (Unicode) ---
        frame_txt_tool = tk.LabelFrame(root, text='أداة محول ملفات Excel إلى TXT (Unicode)', font=('Arial', 10, 'bold'), fg='#0056b3')
        frame_txt_tool.pack(fill='x', padx=15, pady=10)

        self.lbl_txt_status = tk.Label(frame_txt_tool, text='لم يتم اختيار أي ملف للتحويل', font=('Arial', 9), fg='gray')
        self.lbl_txt_status.pack(pady=3)

        frame_txt_btns = tk.Frame(frame_txt_tool)
        frame_txt_btns.pack(pady=6)

        btn_txt_select = tk.Button(frame_txt_btns, text='📂 (واحدة أو أكثر) Excel اختر ملفات', font=('Arial', 10, 'bold'), bg='#28a745', fg='white', padx=10, pady=5, command=self.load_txt_files_dialog)
        btn_txt_select.pack(side='left', padx=5)

        self.btn_txt_convert = tk.Button(frame_txt_btns, text='🔄 TXT (Unicode) تحويل الملفات إلى', font=('Arial', 10, 'bold'), bg='#007bff', fg='white', padx=10, pady=5, state='disabled', command=self.convert_to_txt_files)
        self.btn_txt_convert.pack(side='left', padx=5)

    def load_files_dialog(self):
        file_paths = filedialog.askopenfilenames(filetypes=[('Excel Files', '*.xlsx *.xls')])
        if not file_paths:
            return
        self.handle_loaded_files(list(file_paths))

    def handle_loaded_files(self, file_paths):
        self.current_files = file_paths
        self.lbl_files_status.config(text=f'تم اختيار {len(file_paths)} ملف للمعالجة', fg='green')
        if len(file_paths) == 1:
            detected = self.auto_detect_type(file_paths[0])
            self.file_type_var.set(detected)
        else:
            self.file_type_var.set('تعرّف تلقائي')
        self.btn_process.config(state='normal')

    def auto_detect_type(self, file_path):
        try:
            filename = os.path.basename(file_path).lower()
            if 'حليب' in filename or 'حلوم' in filename:
                return 'حليب مطبوخ وجبنة حلوم'
            elif 'هرايس' in filename or 'harees' in filename:
                return 'هرايس بانواعها'
            elif 'مستودع' in filename or 'جاهز' in filename or 'warehouse' in filename:
                return 'مستودع الجاهز'
            elif 'فرن' in filename or 'oven' in filename:
                return 'ورقة الفرن'
            elif 'مبيع' in filename or 'طلبات' in filename or 'محلاية' in filename or 'حركة' in filename:
                return 'محلاية + خمس مواد'
            else:
                wb = openpyxl.load_workbook(file_path, data_only=True)
                if 'تأثير الطلبيات على المخزون' in wb.sheetnames:
                    if 'رأسية التقرير' in wb.sheetnames:
                        ws_head = wb['رأسية التقرير']
                        for r in range(1, 4):
                            val = str(ws_head.cell(row=r, column=2).value or '').lower()
                            if 'هرايس' in val:
                                return 'هرايس بانواعها'
                            elif 'مستودع' in val:
                                return 'مستودع الجاهز'
                    return 'ورقة الفرن'
                else:
                    return 'محلاية + خمس مواد'
        except Exception:
            return 'محلاية + خمس مواد'

    def process_files(self):
        if not self.current_files:
            return
        desktop_path = os.path.join(os.path.expanduser('~'), 'Desktop')
        output_dir = os.path.join(desktop_path, 'جاهز للطباعه')
        os.makedirs(output_dir, exist_ok=True)
        direct_print = self.direct_print_var.get()
        processed_count = 0
        manual_type = self.file_type_var.get()

        for file_path in self.current_files:
            detected_type = manual_type if manual_type != 'تعرّف تلقائي' else self.auto_detect_type(file_path)

            if detected_type in ['ورقة الفرن', 'هرايس بانواعها', 'مستودع الجاهز']:
                try:
                    if detected_type == 'هرايس بانواعها':
                        out_name = 'جاهز_للطباعة_هرايس.xlsx'
                    elif detected_type == 'مستودع الجاهز':
                        out_name = 'جاهز_للطباعة_مستودع_الجاهز.xlsx'
                    else:
                        out_name = 'جاهز_للطباعة_ورقة_الفرن.xlsx'

                    save_path = os.path.join(output_dir, out_name)
                    format_standard_two_column_sheet(file_path, save_path, detected_type)
                    if direct_print:
                        print_excel_file(save_path)
                    processed_count += 1
                except Exception:
                    continue
            elif detected_type == 'حليب مطبوخ وجبنة حلوم':
                try:
                    path_milk_halloumi = os.path.join(output_dir, 'جاهز_للطباعة_حليب_مطبوخ_وجبنة_حلوم.xlsx')
                    format_by_client_grouped(
                        file_path,
                        path_milk_halloumi,
                        selected_items=['حليب مطبوخ', 'جبنة حلوم'],
                        report_title='حليب مطبوخ وجبنة حلوم',
                        remove_empty=self.chk_var.get()
                    )
                    if direct_print:
                        print_excel_file(path_milk_halloumi)
                    processed_count += 1
                except Exception:
                    continue
            elif detected_type == 'محلاية + خمس مواد':
                try:
                    path_both = os.path.join(output_dir, 'جاهز_للطباعة_محلاية_وغريبة.xlsx')
                    format_sales_orders_custom(file_path, path_both, selected_items=['محلاية', 'غريبة بالقشطة'], report_title='محلاية + غريبة', remove_empty=self.chk_var.get())
                    if direct_print:
                        print_excel_file(path_both)

                    five_items_set = {'كنافة ناعمة', 'غاز سائل كبير', 'كريمة', 'عش لحمة نية', 'عش البلبل فستق نية'}
                    path_five = os.path.join(output_dir, 'جاهز_للطباعة_خمس_مواد.xlsx')
                    format_sales_orders_custom(file_path, path_five, selected_items=five_items_set, report_title='خمس مواد', remove_empty=self.chk_var.get())
                    if direct_print:
                        print_excel_file(path_five)
                    processed_count += 2
                except Exception:
                    pass

        msg = f'تمت معالجة وإخراج جميع الملفات بنجاح تام ({processed_count} ملف)!\nموجودة الآن على سطح المكتب داخل مجلد (جاهز للطباعه).'
        if direct_print:
            msg += '\nوتم إرسالها للطباعة المباشرة على الطابعة الحرارية.'
        messagebox.showinfo('نجاح تام', msg)

    def load_txt_files_dialog(self):
        file_paths = filedialog.askopenfilenames(filetypes=[('Excel Files', '*.xlsx *.xls')])
        if not file_paths:
            return
        self.txt_converter_files = list(file_paths)
        self.lbl_txt_status.config(text=f'تم اختيار {len(self.txt_converter_files)} ملف للتحويل', fg='green')
        self.btn_txt_convert.config(state='normal')

    def convert_to_txt_files(self):
        if not self.txt_converter_files:
            return
        desktop_path = os.path.join(os.path.expanduser('~'), 'Desktop')
        output_dir = os.path.join(desktop_path, 'ملفات_TXT_الأمين')
        os.makedirs(output_dir, exist_ok=True)

        success_count = 0
        failed_files = []

        for file_path in self.txt_converter_files:
            file_name = os.path.basename(file_path)
            try:
                wb = openpyxl.load_workbook(file_path, data_only=True)
                ws = wb.active

                base_name = os.path.splitext(file_name)[0]
                out_txt_path = os.path.join(output_dir, f'{base_name}.txt')

                with open(out_txt_path, 'w', encoding='utf-16') as f:
                    for row in ws.iter_rows(values_only=True):
                        if any(v is not None and str(v).strip() != '' for v in row):
                            row_vals = [format_txt_cell(v) for v in row]
                            f.write('\t'.join(row_vals) + '\n')

                success_count += 1
            except Exception as e:
                failed_files.append(f'- {file_name}: {str(e)}')

        self.lbl_txt_status.config(text='لم يتم اختيار أي ملف للتحويل', fg='gray')
        self.txt_converter_files = []
        self.btn_txt_convert.config(state='disabled')

        if not failed_files:
            messagebox.showinfo(
                'نجاح التحويل',
                f'تم تحويل {success_count} ملف بنجاح!\nموجودة الآن في مجلد (ملفات_TXT_الأمين) على سطح المكتب.'
            )
        else:
            errors_text = '\n'.join(failed_files)
            messagebox.showwarning(
                'اكتمل التحويل مع ملاحظات',
                f'تم تحويل {success_count} ملف بنجاح، وفشل {len(failed_files)} ملف:\n\n{errors_text}'
            )


if __name__ == '__main__':
    root = tk.Tk()
    app = App(root)
    root.mainloop()
