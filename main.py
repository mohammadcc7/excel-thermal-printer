from difflib import SequenceMatcher
import os
import re
import sys
import platform
import subprocess
import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill


# قائمة أسماء المحلات المعتمدة (17 محل) لتصحيح النقص أو الأخطاء الإملائية الخفيفة في اسم ملف الإكسل عند التحويل إلى TXT
KNOWN_STORES = [
    'فيكتوريا',
    'قصور',
    'حميدية',
    'عرنوس',
    'برامكة',
    'وليد',
    'حجاز',
    'مزة',
    'مشروع دمر',
    'كفرسوسة',
    'ضاحية قدسيا',
    'قدسيا',
    'دمر البلد',
    'هدى',
    'جلاء',
    'شيخ سعد',
    'جرمانا',
]


def normalize_arabic_for_match(text):
    s = str(text or '').strip().lower()
    s = re.sub(r'[إأآا]', 'ا', s)
    s = re.sub(r'ى', 'ي', s)
    s = re.sub(r'ة', 'ه', s)
    s = re.sub(r'[^\w\s\u0600-\u06FF]+', ' ', s)
    s = re.sub(r'\s+', ' ', s).strip()
    return s


def resolve_store_filename(raw_base_name, known_stores=None, threshold=0.68):
    stores = known_stores if known_stores is not None else KNOWN_STORES
    cleaned_raw = sanitize_filename(raw_base_name)
    if not stores or not cleaned_raw:
        return cleaned_raw

    norm_raw = normalize_arabic_for_match(cleaned_raw)
    if not norm_raw:
        return cleaned_raw

    # ترتيب الأسماء من الأطول إلى الأقصر حتى تُطابق "ضاحية قدسيا" قبل "قدسيا" و"مشروع دمر" قبل "دمر البلد"
    ordered_stores = sorted(
        stores,
        key=lambda x: len(normalize_arabic_for_match(x)),
        reverse=True
    )

    # 1. مطابقة مباشرة: إذا احتوى اسم الملف على اسم محل معروف كما هو أو بعد التطبيع
    for store in ordered_stores:
        clean_store = sanitize_filename(store)
        norm_store = normalize_arabic_for_match(clean_store)
        if clean_store and clean_store in cleaned_raw:
            return clean_store
        if norm_store and norm_store in norm_raw:
            return clean_store

    # 2. مطابقة تقريبية للحروف الناقصة أو الأخطاء الإملائية البسيطة
    best_store = None
    best_score = 0.0

    for store in ordered_stores:
        clean_store = sanitize_filename(store)
        norm_store = normalize_arabic_for_match(clean_store)
        if not norm_store:
            continue

        ratio_full = SequenceMatcher(None, norm_raw, norm_store).ratio()

        best_window = ratio_full
        store_len = len(norm_store)
        if len(norm_raw) > store_len and store_len >= 3:
            for start in range(0, len(norm_raw) - store_len + 1):
                chunk = norm_raw[start:start + store_len]
                score = SequenceMatcher(None, chunk, norm_store).ratio()
                if score > best_window:
                    best_window = score

        score = max(ratio_full, best_window * 0.96)
        if score > best_score:
            best_score = score
            best_store = clean_store

    if best_store and best_score >= threshold:
        return best_store

    return cleaned_raw


def sanitize_filename(name):
    cleaned = re.sub(r'[\\/:*?"<>|]+', ' ', str(name or '')).strip()
    cleaned = re.sub(r'\s+', ' ', cleaned)
    return cleaned


def get_unique_txt_path(directory, base_name):
    safe_name = sanitize_filename(base_name) or 'ملف_محول'
    candidate = os.path.join(directory, f'{safe_name}.txt')
    if not os.path.exists(candidate):
        return candidate

    counter = 2
    while True:
        candidate = os.path.join(directory, f'{safe_name} ({counter}).txt')
        if not os.path.exists(candidate):
            return candidate
        counter += 1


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


def _apply_three_col_thermal_styles(ws_out, row_types, col_widths=(24, 24, 12)):
    font_banner = Font(name='Arial', size=18, bold=True, color='FFFFFF')
    font_header = Font(name='Arial', size=18, bold=True, color='FFFFFF')
    font_body = Font(name='Arial', size=18, bold=True, color='000000')
    font_total = Font(name='Arial', size=18, bold=True, color='000000')

    fill_banner = PatternFill(start_color='1E293B', end_color='1E293B', fill_type='solid')
    fill_header = PatternFill(start_color='000000', end_color='000000', fill_type='solid')
    fill_zebra = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    fill_total = PatternFill(start_color='E2E2E2', end_color='E2E2E2', fill_type='solid')

    thin_side = Side(style='thin', color='000000')
    double_side = Side(style='double', color='000000')
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_side)
    center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for r in range(1, ws_out.max_row + 1):
        rtype = row_types.get(r, 'body')
        if rtype == 'spacer':
            ws_out.row_dimensions[r].height = 12
            continue
        elif rtype == 'banner':
            ws_out.row_dimensions[r].height = 38
            for c in range(1, 4):
                cell = ws_out.cell(row=r, column=c)
                cell.font = font_banner
                cell.fill = fill_banner
                cell.alignment = center_alignment
                cell.border = border_all
            continue

        ws_out.row_dimensions[r].height = 36 if rtype == 'header' else 34
        for c in range(1, 4):
            cell = ws_out.cell(row=r, column=c)
            cell.alignment = center_alignment
            if rtype == 'header':
                cell.font = font_header
                cell.border = border_all
                cell.fill = fill_header
            elif rtype == 'total':
                cell.font = font_total
                cell.border = border_total
                cell.fill = fill_total
            else:
                cell.font = font_body
                cell.border = border_all
                if r % 2 == 0:
                    cell.fill = fill_zebra

    ws_out.column_dimensions['A'].width = col_widths[0]
    ws_out.column_dimensions['B'].width = col_widths[1]
    ws_out.column_dimensions['C'].width = col_widths[2]
    ws_out.page_margins.left = ws_out.page_margins.right = 0.0
    ws_out.page_margins.top = ws_out.page_margins.bottom = 0.01
    ws_out.page_setup.orientation = ws_out.ORIENTATION_PORTRAIT
    ws_out.sheet_properties.pageSetUpPr.fitToPage = True
    ws_out.page_setup.fitToWidth = 1
    ws_out.page_setup.fitToHeight = 1


def format_sales_orders_custom(input_path, output_path, selected_items, report_title, remove_empty=True):
    wb_src = openpyxl.load_workbook(input_path, data_only=True)
    ws_src = wb_src.active
    header_row, col_item, col_client, col_qty = detect_sales_columns(ws_src)

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = report_title[:31]
    ws_out.views.sheetView[0].rightToLeft = True

    ws_out.merge_cells('A1:C1')
    ws_out['A1'] = report_title
    ws_out.append(['المادة', 'اسم العميل', 'الكمية'])
    row_types = {1: 'banner', 2: 'header'}
    current_row = 3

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
        row_types[current_row] = 'body'
        current_row += 1

    ws_out.append([])
    row_types[current_row] = 'spacer'
    current_row += 1

    for item, total in totals_per_item.items():
        total_formatted = int(total) if float(total).is_integer() else round(total, 2)
        ws_out.append([f'مجموع {item}', 'الإجمالي', total_formatted])
        row_types[current_row] = 'total'
        current_row += 1

    _apply_three_col_thermal_styles(ws_out, row_types)
    wb_out.save(output_path)


def format_by_client_grouped(
    input_path,
    output_path,
    selected_items=None,
    keyword=None,
    exclude_keywords=None,
    report_title='تقرير',
    remove_empty=True
):
    wb_src = openpyxl.load_workbook(input_path, data_only=True)
    ws_src = wb_src.active
    header_row, col_item, col_client, col_qty = detect_sales_columns(ws_src)

    selected_set = set(selected_items) if selected_items else None
    excluded_list = [kw.strip() for kw in (exclude_keywords or []) if kw and kw.strip()]
    grouped_data = {}
    grand_totals = {}
    ordered_items = []

    if selected_items:
        for item in selected_items:
            grouped_data[item] = {}
            grand_totals[item] = 0.0
            ordered_items.append(item)

    for r in range(header_row + 1, ws_src.max_row + 1):
        item_val = str(ws_src.cell(row=r, column=col_item).value or '').strip()
        if not item_val:
            continue

        if selected_set is not None:
            matched = item_val in selected_set
        elif keyword:
            matched = keyword in item_val and not any(ex in item_val for ex in excluded_list)
        else:
            matched = not any(ex in item_val for ex in excluded_list)

        if not matched:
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

        if item_val not in grouped_data:
            grouped_data[item_val] = {}
            grand_totals[item_val] = 0.0
            ordered_items.append(item_val)

        grouped_data[item_val][client_val] = grouped_data[item_val].get(client_val, 0.0) + num_qty
        grand_totals[item_val] += num_qty

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = report_title[:31]
    ws_out.views.sheetView[0].rightToLeft = True

    ws_out.merge_cells('A1:C1')
    ws_out['A1'] = report_title
    ws_out.append(['اسم العميل', 'المادة', 'الكمية'])
    row_types = {1: 'banner', 2: 'header'}
    current_row = 3

    for item in ordered_items:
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
            row_types[current_row] = 'total'
            current_row += 1

            ws_out.append([])
            row_types[current_row] = 'spacer'
            current_row += 1

    if row_types.get(current_row - 1) == 'spacer':
        ws_out.delete_rows(current_row - 1, 1)
        row_types.pop(current_row - 1, None)
        current_row -= 1

    _apply_three_col_thermal_styles(ws_out, row_types)
    wb_out.save(output_path)


def format_by_store_items_grouped(
    input_path,
    output_path,
    selected_items=None,
    keyword=None,
    exclude_keywords=None,
    include_store_subtotal=False,
    report_title='تقرير حسب المحل',
    remove_empty=True
):
    wb_src = openpyxl.load_workbook(input_path, data_only=True)
    ws_src = wb_src.active
    header_row, col_item, col_client, col_qty = detect_sales_columns(ws_src)

    selected_set = set(selected_items) if selected_items else None
    excluded_list = [kw.strip() for kw in (exclude_keywords or []) if kw and kw.strip()]
    store_items = {}

    for r in range(header_row + 1, ws_src.max_row + 1):
        item_val = str(ws_src.cell(row=r, column=col_item).value or '').strip()
        if not item_val:
            continue

        if selected_set is not None:
            matched = item_val in selected_set
        elif keyword:
            matched = keyword in item_val and not any(ex in item_val for ex in excluded_list)
        else:
            matched = not any(ex in item_val for ex in excluded_list)

        if not matched:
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

        if client_val not in store_items:
            store_items[client_val] = {}
        store_items[client_val][item_val] = store_items[client_val].get(item_val, 0.0) + num_qty

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = report_title[:31]
    ws_out.views.sheetView[0].rightToLeft = True

    ws_out.merge_cells('A1:C1')
    ws_out['A1'] = report_title
    ws_out.append(['اسم العميل', 'المادة', 'الكمية'])
    row_types = {1: 'banner', 2: 'header'}
    current_row = 3

    sorted_stores = sorted(store_items.keys(), key=lambda x: x.strip())
    for store in sorted_stores:
        items_dict = store_items[store]
        store_total = 0.0

        for item_name, qty in items_dict.items():
            qty_clean = int(qty) if float(qty).is_integer() else round(qty, 2)
            ws_out.append([store, item_name, qty_clean])
            row_types[current_row] = 'body'
            current_row += 1
            store_total += qty

        if items_dict:
            if include_store_subtotal:
                sum_clean = int(store_total) if float(store_total).is_integer() else round(store_total, 2)
                ws_out.append([store, f'مجموع {store}', sum_clean])
                row_types[current_row] = 'total'
                current_row += 1

            ws_out.append([])
            row_types[current_row] = 'spacer'
            current_row += 1

    if row_types.get(current_row - 1) == 'spacer':
        ws_out.delete_rows(current_row - 1, 1)
        row_types.pop(current_row - 1, None)
        current_row -= 1

    _apply_three_col_thermal_styles(ws_out, row_types)
    wb_out.save(output_path)


def format_standard_two_column_sheet(input_path, output_path, report_title, include_grand_total=False):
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
    ws_out.title = report_title[:31]
    ws_out.views.sheetView[0].rightToLeft = True

    ws_out.merge_cells('A1:B1')
    ws_out['A1'] = report_title
    ws_out.append(['اسم المادة', 'المطلوب'])

    total_sum = 0.0
    for r in data:
        item_name, qty = (r[0], r[1])
        if item_name in ('اسم المادة', None) or str(item_name).strip() == '':
            continue
        try:
            val_float = float(qty)
            total_sum += val_float
            formatted_qty = int(val_float) if val_float.is_integer() else round(val_float, 2)
        except (ValueError, TypeError):
            formatted_qty = qty
        ws_out.append([item_name, formatted_qty])

    total_row_idx = None
    if include_grand_total:
        total_clean = int(total_sum) if float(total_sum).is_integer() else round(total_sum, 2)
        ws_out.append(['المجموع الكلي', total_clean])
        total_row_idx = ws_out.max_row

    font_title = Font(name='Arial', size=18, bold=True, color='FFFFFF')
    font_header = Font(name='Arial', size=18, bold=True, color='FFFFFF')
    font_body = Font(name='Arial', size=18, bold=True, color='000000')
    font_total = Font(name='Arial', size=18, bold=True, color='000000')

    fill_title = PatternFill(start_color='1E293B', end_color='1E293B', fill_type='solid')
    fill_header = PatternFill(start_color='000000', end_color='000000', fill_type='solid')
    fill_zebra = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    fill_total = PatternFill(start_color='E2E2E2', end_color='E2E2E2', fill_type='solid')

    thin_side = Side(style='thin', color='000000')
    double_side = Side(style='double', color='000000')
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_side)
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws_out.row_dimensions[1].height = 38
    for c in range(1, 3):
        cell = ws_out.cell(row=1, column=c)
        cell.font = font_title
        cell.fill = fill_title
        cell.alignment = center_align
        cell.border = border_all

    ws_out.row_dimensions[2].height = 36
    for c in range(1, 3):
        cell = ws_out.cell(row=2, column=c)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = center_align
        cell.border = border_all

    for r in range(3, ws_out.max_row + 1):
        ws_out.row_dimensions[r].height = 34
        is_total = (total_row_idx is not None and r == total_row_idx)
        for c in range(1, 3):
            cell = ws_out.cell(row=r, column=c)
            cell.alignment = center_align
            if is_total:
                cell.font = font_total
                cell.fill = fill_total
                cell.border = border_total
            else:
                cell.font = font_body
                cell.border = border_all
                if r % 2 == 1:
                    cell.fill = fill_zebra

    ws_out.column_dimensions['A'].width = 32
    ws_out.column_dimensions['B'].width = 18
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


ctk.set_appearance_mode('light')
ctk.set_default_color_theme('blue')


class App(ctk.CTk):
    FONT_FAMILY = 'Tahoma'
    BTN_ENABLED_GREEN = '#16A34A'
    BTN_HOVER_GREEN = '#15803D'
    BTN_DISABLED_BG = '#E2E8F0'
    BTN_DISABLED_TEXT = '#94A3B8'

    def __init__(self):
        super().__init__()
        self.title('منسق طلبات الأمين الحراري الشامل')
        self.geometry('660x640')
        self.resizable(False, False)
        self.configure(fg_color='#F1F5F9')

        self.current_files = []
        self.txt_converter_files = []

        self._build_ui()

    def _font(self, size, weight='normal'):
        return ctk.CTkFont(family=self.FONT_FAMILY, size=size, weight=weight)

    def _set_button_enabled(self, button, enabled):
        if enabled:
            button.configure(
                state='normal',
                fg_color=self.BTN_ENABLED_GREEN,
                hover_color=self.BTN_HOVER_GREEN,
                text_color='#FFFFFF'
            )
        else:
            button.configure(
                state='disabled',
                fg_color=self.BTN_DISABLED_BG,
                hover_color=self.BTN_DISABLED_BG,
                text_color=self.BTN_DISABLED_TEXT
            )

    def _build_ui(self):
        header_card = ctk.CTkFrame(
            self,
            fg_color='#0F172A',
            corner_radius=14,
            border_width=0
        )
        header_card.pack(fill='x', padx=18, pady=(16, 10))

        lbl_title = ctk.CTkLabel(
            header_card,
            text='منسق ملفات الأمين للطابعة الحرارية (8 سم)',
            font=self._font(18, 'bold'),
            text_color='#FFFFFF'
        )
        lbl_title.pack(pady=(12, 2))

        lbl_subtitle = ctk.CTkLabel(
            header_card,
            text='إعداد التقارير الحرارية ومحول ملفات Excel إلى TXT بترميز Unicode',
            font=self._font(12),
            text_color='#CBD5E1'
        )
        lbl_subtitle.pack(pady=(0, 12))

        thermal_card = ctk.CTkFrame(
            self,
            fg_color='#FFFFFF',
            corner_radius=14,
            border_width=1,
            border_color='#E2E8F0'
        )
        thermal_card.pack(fill='x', padx=18, pady=6)

        ctk.CTkLabel(
            thermal_card,
            text='إعدادات ومعالجة التقارير الحرارية',
            font=self._font(14, 'bold'),
            text_color='#0F172A'
        ).pack(anchor='e', padx=16, pady=(12, 6))

        type_row = ctk.CTkFrame(thermal_card, fg_color='transparent')
        type_row.pack(fill='x', padx=16, pady=4)

        ctk.CTkLabel(
            type_row,
            text='نوع التقرير:',
            font=self._font(13, 'bold'),
            text_color='#334155'
        ).pack(side='right', padx=(8, 0))

        self.file_type_var = ctk.StringVar(value='تعرّف تلقائي')
        self.combo_type = ctk.CTkComboBox(
            type_row,
            variable=self.file_type_var,
            values=[
                'تعرّف تلقائي',
                'محلاية + خمس مواد',
                'حليب مطبوخ وجبنة حلوم',
                'ورقة الفرن',
                'هرايس بانواعها',
                'مستودع الجاهز'
            ],
            state='readonly',
            width=230,
            height=34,
            corner_radius=8,
            font=self._font(12, 'bold'),
            dropdown_font=self._font(12),
            fg_color='#F8FAFC',
            border_color='#CBD5E1',
            button_color='#2563EB',
            button_hover_color='#1D4ED8',
            text_color='#0F172A'
        )
        self.combo_type.pack(side='right')

        self.chk_var = ctk.BooleanVar(value=True)
        chk_empty = ctk.CTkCheckBox(
            thermal_card,
            text='حذف الصفوف الفارغة أو صفرية الكمية تلقائياً',
            variable=self.chk_var,
            font=self._font(12),
            text_color='#334155',
            fg_color='#2563EB',
            hover_color='#1D4ED8',
            corner_radius=6
        )
        chk_empty.pack(anchor='e', padx=16, pady=(8, 4))

        self.direct_print_var = ctk.BooleanVar(value=False)
        chk_print = ctk.CTkCheckBox(
            thermal_card,
            text='إرسال الملفات للطابعة الحرارية مباشرة بعد إنتاجها',
            variable=self.direct_print_var,
            font=self._font(12, 'bold'),
            text_color='#B91C1C',
            fg_color='#DC2626',
            hover_color='#B91C1C',
            corner_radius=6
        )
        chk_print.pack(anchor='e', padx=16, pady=(4, 10))

        thermal_actions = ctk.CTkFrame(thermal_card, fg_color='transparent')
        thermal_actions.pack(fill='x', padx=16, pady=(2, 6))

        btn_select = ctk.CTkButton(
            thermal_actions,
            text='اختيار ملفات Excel (واحد أو أكثر)',
            font=self._font(13, 'bold'),
            height=38,
            corner_radius=9,
            fg_color='#2563EB',
            hover_color='#1D4ED8',
            text_color='#FFFFFF',
            command=self.load_files_dialog
        )
        btn_select.pack(fill='x')

        self.lbl_files_status = ctk.CTkLabel(
            thermal_card,
            text='لم يتم اختيار أي ملف للتقارير الحرارية',
            font=self._font(12),
            text_color='#64748B'
        )
        self.lbl_files_status.pack(pady=(6, 4))

        self.btn_process = ctk.CTkButton(
            thermal_card,
            text='معالجة واستخراج الملفات إلى سطح المكتب',
            font=self._font(13, 'bold'),
            height=40,
            corner_radius=9,
            text_color_disabled=self.BTN_DISABLED_TEXT,
            command=self.process_files
        )
        self.btn_process.pack(fill='x', padx=16, pady=(2, 14))
        self._set_button_enabled(self.btn_process, False)

        txt_card = ctk.CTkFrame(
            self,
            fg_color='#FFFFFF',
            corner_radius=14,
            border_width=1,
            border_color='#E2E8F0'
        )
        txt_card.pack(fill='x', padx=18, pady=(6, 16))

        ctk.CTkLabel(
            txt_card,
            text='أداة تحويل ملفات Excel إلى TXT (Unicode)',
            font=self._font(14, 'bold'),
            text_color='#0F172A'
        ).pack(anchor='e', padx=16, pady=(12, 4))

        self.lbl_txt_status = ctk.CTkLabel(
            txt_card,
            text='لم يتم اختيار أي ملف للتحويل إلى TXT',
            font=self._font(12),
            text_color='#64748B'
        )
        self.lbl_txt_status.pack(pady=(2, 8))

        txt_btns_row = ctk.CTkFrame(txt_card, fg_color='transparent')
        txt_btns_row.pack(fill='x', padx=16, pady=(0, 14))
        txt_btns_row.grid_columnconfigure(0, weight=1)
        txt_btns_row.grid_columnconfigure(1, weight=1)

        btn_txt_select = ctk.CTkButton(
            txt_btns_row,
            text='اختيار ملفات Excel للتحويل',
            font=self._font(12, 'bold'),
            height=38,
            corner_radius=9,
            fg_color='#0284C7',
            hover_color='#0369A1',
            text_color='#FFFFFF',
            command=self.load_txt_files_dialog
        )
        btn_txt_select.grid(row=0, column=0, padx=(0, 6), sticky='ew')

        self.btn_txt_convert = ctk.CTkButton(
            txt_btns_row,
            text='تحويل إلى TXT (Unicode)',
            font=self._font(12, 'bold'),
            height=38,
            corner_radius=9,
            text_color_disabled=self.BTN_DISABLED_TEXT,
            command=self.convert_to_txt_files
        )
        self.btn_txt_convert.grid(row=0, column=1, padx=(6, 0), sticky='ew')
        self._set_button_enabled(self.btn_txt_convert, False)

    def load_files_dialog(self):
        file_paths = filedialog.askopenfilenames(filetypes=[('Excel Files', '*.xlsx *.xls')])
        if not file_paths:
            return
        self.handle_loaded_files(list(file_paths))

    def handle_loaded_files(self, file_paths):
        self.current_files = file_paths
        self.lbl_files_status.configure(
            text=f'تم اختيار {len(file_paths)} ملف للمعالجة',
            text_color='#15803D'
        )
        if len(file_paths) == 1:
            detected = self.auto_detect_type(file_paths[0])
            self.file_type_var.set(detected)
        else:
            self.file_type_var.set('تعرّف تلقائي')
        self._set_button_enabled(self.btn_process, True)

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

    def _export_milk_and_halloumi(self, file_path, output_dir, direct_print):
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

    def _export_hareesa_from_movement(self, file_path, output_dir, direct_print):
        path_hareesa = os.path.join(output_dir, 'جاهز_للطباعة_هريسة_حركة_المواد.xlsx')
        format_by_store_items_grouped(
            file_path,
            path_hareesa,
            keyword='هريسة',
            exclude_keywords=['علبة هريسة', 'صحون فلين هريسة', 'قطر هريسة'],
            include_store_subtotal=False,
            report_title='هريسة حسب المحل',
            remove_empty=self.chk_var.get()
        )
        if direct_print:
            print_excel_file(path_hareesa)

    def _export_mahalaya_and_ghraybeh_by_store(self, file_path, output_dir, direct_print):
        path_both = os.path.join(output_dir, 'جاهز_للطباعة_محلاية_وغريبة.xlsx')
        format_by_store_items_grouped(
            file_path,
            path_both,
            selected_items=['محلاية', 'غريبة بالقشطة'],
            include_store_subtotal=False,
            report_title='غريبة ومحلاية',
            remove_empty=self.chk_var.get()
        )
        if direct_print:
            print_excel_file(path_both)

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
                    include_total = False
                    if detected_type == 'هرايس بانواعها':
                        out_name = 'جاهز_للطباعة_هرايس.xlsx'
                        include_total = True
                    elif detected_type == 'مستودع الجاهز':
                        out_name = 'جاهز_للطباعة_مستودع_الجاهز.xlsx'
                    else:
                        out_name = 'جاهز_للطباعة_ورقة_الفرن.xlsx'

                    save_path = os.path.join(output_dir, out_name)
                    format_standard_two_column_sheet(
                        file_path,
                        save_path,
                        detected_type,
                        include_grand_total=include_total
                    )
                    if direct_print:
                        print_excel_file(save_path)
                    processed_count += 1
                except Exception:
                    continue
            elif detected_type == 'حليب مطبوخ وجبنة حلوم':
                try:
                    self._export_milk_and_halloumi(file_path, output_dir, direct_print)
                    processed_count += 1
                except Exception:
                    continue
            elif detected_type == 'محلاية + خمس مواد':
                try:
                    self._export_mahalaya_and_ghraybeh_by_store(file_path, output_dir, direct_print)

                    five_items_set = {'كنافة ناعمة', 'غاز سائل كبير', 'كريمة', 'عش لحمة نية', 'عش البلبل فستق نية'}
                    path_five = os.path.join(output_dir, 'جاهز_للطباعة_خمس_مواد.xlsx')
                    format_sales_orders_custom(
                        file_path,
                        path_five,
                        selected_items=five_items_set,
                        report_title='خمس مواد',
                        remove_empty=self.chk_var.get()
                    )
                    if direct_print:
                        print_excel_file(path_five)

                    self._export_milk_and_halloumi(file_path, output_dir, direct_print)
                    self._export_hareesa_from_movement(file_path, output_dir, direct_print)
                    processed_count += 4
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
        self.lbl_txt_status.configure(
            text=f'تم اختيار {len(self.txt_converter_files)} ملف للتحويل',
            text_color='#15803D'
        )
        self._set_button_enabled(self.btn_txt_convert, True)

    def convert_to_txt_files(self):
        if not self.txt_converter_files:
            return

        success_count = 0
        failed_files = []

        for file_path in self.txt_converter_files:
            file_name = os.path.basename(file_path)
            try:
                wb = openpyxl.load_workbook(file_path, data_only=True)
                ws = wb.active

                source_dir = os.path.dirname(file_path)
                base_name = os.path.splitext(file_name)[0]
                resolved_name = resolve_store_filename(base_name)
                out_txt_path = get_unique_txt_path(source_dir, resolved_name)

                with open(out_txt_path, 'w', encoding='utf-16') as f:
                    for row in ws.iter_rows(values_only=True):
                        if any(v is not None and str(v).strip() != '' for v in row):
                            row_vals = [format_txt_cell(v) for v in row]
                            f.write('\t'.join(row_vals) + '\n')

                success_count += 1
            except Exception as e:
                failed_files.append(f'- {file_name}: {str(e)}')

        self.lbl_txt_status.configure(
            text='لم يتم اختيار أي ملف للتحويل إلى TXT',
            text_color='#64748B'
        )
        self.txt_converter_files = []
        self._set_button_enabled(self.btn_txt_convert, False)

        if not failed_files:
            messagebox.showinfo(
                'نجاح التحويل',
                f'تم تحويل {success_count} ملف بنجاح!\nتم حفظ ملفات TXT بأسماء المحلات في نفس مجلد ملفات الإكسل الأصلية.'
            )
        else:
            errors_text = '\n'.join(failed_files)
            messagebox.showwarning(
                'اكتمل التحويل مع ملاحظات',
                f'تم تحويل {success_count} ملف بنجاح، وفشل {len(failed_files)} ملف:\n\n{errors_text}'
            )


if __name__ == '__main__':
    app = App()
    app.mainloop()
