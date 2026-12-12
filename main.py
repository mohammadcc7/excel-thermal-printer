import os
import sys
import platform
import subprocess
import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill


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

    font_header = Font(name='Arial', size=18, bold=True, color='FFFFFF')
    font_body = Font(name='Arial', size=18, bold=True, color='000000')
    font_total = Font(name='Arial', size=18, bold=True, color='000000')
    fill_header = PatternFill(start_color='000000', end_color='000000', fill_type='solid')
    fill_zebra = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    fill_total = PatternFill(start_color='E2E2E2', end_color='E2E2E2', fill_type='solid')
    thin_side = Side(style='thin', color='000000')
    double_side = Side(style='double', color='000000')
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_side)
    center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws_out.row_dimensions[1].height = 36
    for r in range(1, ws_out.max_row + 1):
        if r > 1:
            ws_out.row_dimensions[r].height = 34
        is_header = r == 1
        is_total_row = r >= total_rows_start
        if not is_header and ws_out.cell(row=r, column=1).value is None:
            ws_out.row_dimensions[r].height = 12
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

    ws_out.column_dimensions['A'].width = 24
    ws_out.column_dimensions['B'].width = 24
    ws_out.column_dimensions['C'].width = 12
    ws_out.page_margins.left = ws_out.page_margins.right = 0.0
    ws_out.page_margins.top = ws_out.page_margins.bottom = 0.01
    ws_out.page_setup.orientation = ws_out.ORIENTATION_PORTRAIT
    ws_out.sheet_properties.pageSetUpPr.fitToPage = True
    ws_out.page_setup.fitToWidth = 1
    ws_out.page_setup.fitToHeight = 1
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
    ws_out.title = report_title
    ws_out.views.sheetView[0].rightToLeft = True
    ws_out.append(['اسم العميل', 'المادة', 'الكمية'])

    row_types = {1: 'header'}
    current_row = 2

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
            row_types[current_row] = 'subtotal'
            current_row += 1

            ws_out.append([])
            row_types[current_row] = 'spacer'
            current_row += 1

    if row_types.get(current_row - 1) == 'spacer':
        ws_out.delete_rows(current_row - 1, 1)
        row_types.pop(current_row - 1, None)
        current_row -= 1

    font_header = Font(name='Arial', size=18, bold=True, color='FFFFFF')
    font_body = Font(name='Arial', size=18, bold=True, color='000000')
    font_total = Font(name='Arial', size=18, bold=True, color='000000')
    fill_header = PatternFill(start_color='000000', end_color='000000', fill_type='solid')
    fill_zebra = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    fill_total = PatternFill(start_color='E2E2E2', end_color='E2E2E2', fill_type='solid')
    thin_side = Side(style='thin', color='000000')
    double_side = Side(style='double', color='000000')
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_side)
    center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws_out.row_dimensions[1].height = 36
    for r in range(1, ws_out.max_row + 1):
        rtype = row_types.get(r, 'body')
        if rtype == 'spacer':
            ws_out.row_dimensions[r].height = 12
            continue
        ws_out.row_dimensions[r].height = 34 if r > 1 else 36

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

    ws_out.column_dimensions['A'].width = 24
    ws_out.column_dimensions['B'].width = 24
    ws_out.column_dimensions['C'].width = 12
    ws_out.page_margins.left = ws_out.page_margins.right = 0.0
    ws_out.page_margins.top = ws_out.page_margins.bottom = 0.01
    ws_out.page_setup.orientation = ws_out.ORIENTATION_PORTRAIT
    ws_out.sheet_properties.pageSetUpPr.fitToPage = True
    ws_out.page_setup.fitToWidth = 1
    ws_out.page_setup.fitToHeight = 1
    wb_out.save(output_path)


def format_by_store_items_grouped(
    input_path,
    output_path,
    keyword='هريسة',
    exclude_keywords=None,
    report_title='هريسة حسب المحل',
    remove_empty=True
):
    """
    يستخرج كل مادة تحتوي على كلمة مفتاحية (مثل 'هريسة' مع استبعاد العبارات غير المطلوبة)
    ويرتب النتائج حسب المحل (اسم العميل) بحيث تأتي جميع أصناف الهريسة الخاصة بكل محل
    متتالية تحت بعضها مع مجموع لكل محل.
    """
    wb_src = openpyxl.load_workbook(input_path, data_only=True)
    ws_src = wb_src.active
    header_row, col_item, col_client, col_qty = detect_sales_columns(ws_src)

    excluded_list = [kw.strip() for kw in (exclude_keywords or []) if kw and kw.strip()]
    store_items = {}

    for r in range(header_row + 1, ws_src.max_row + 1):
        item_val = str(ws_src.cell(row=r, column=col_item).value or '').strip()
        if not item_val:
            continue

        matched = (keyword in item_val if keyword else True) and not any(ex in item_val for ex in excluded_list)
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
    ws_out.title = report_title
    ws_out.views.sheetView[0].rightToLeft = True
    ws_out.append(['اسم العميل', 'المادة', 'الكمية'])

    row_types = {1: 'header'}
    current_row = 2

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
            sum_clean = int(store_total) if float(store_total).is_integer() else round(store_total, 2)
            ws_out.append([store, f'مجموع {store}', sum_clean])
            row_types[current_row] = 'subtotal'
            current_row += 1

            ws_out.append([])
            row_types[current_row] = 'spacer'
            current_row += 1

    if row_types.get(current_row - 1) == 'spacer':
        ws_out.delete_rows(current_row - 1, 1)
        row_types.pop(current_row - 1, None)
        current_row -= 1

    font_header = Font(name='Arial', size=18, bold=True, color='FFFFFF')
    font_body = Font(name='Arial', size=18, bold=True, color='000000')
    font_total = Font(name='Arial', size=18, bold=True, color='000000')
    fill_header = PatternFill(start_color='000000', end_color='000000', fill_type='solid')
    fill_zebra = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    fill_total = PatternFill(start_color='E2E2E2', end_color='E2E2E2', fill_type='solid')
    thin_side = Side(style='thin', color='000000')
    double_side = Side(style='double', color='000000')
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_side)
    center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    ws_out.row_dimensions[1].height = 36
    for r in range(1, ws_out.max_row + 1):
        rtype = row_types.get(r, 'body')
        if rtype == 'spacer':
            ws_out.row_dimensions[r].height = 12
            continue
        ws_out.row_dimensions[r].height = 34 if r > 1 else 36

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

    ws_out.column_dimensions['A'].width = 24
    ws_out.column_dimensions['B'].width = 24
    ws_out.column_dimensions['C'].width = 12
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
