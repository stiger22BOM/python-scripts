import openpyxl
from openpyxl.styles import Font, Border, Side, Alignment
from datetime import datetime
import os
import re
import traceback

def safe_float(value):
    if value in (None, ""): return 0.0
    val = value.value if hasattr(value, 'value') else value
    if isinstance(val, (int, float)): return float(val)
    only_num = re.sub(r'[^0-9.]', '', str(val))
    try: return float(only_num) if only_num else 0.0
    except: return 0.0

def apply_custom_border(cell, top=True, bottom=True, left=True, right=True):
    thin = Side(border_style="thin", color="000000")
    none = Side(border_style=None)
    cell.border = Border(
        top=thin if top else none,
        bottom=thin if bottom else none,
        left=thin if left else none,
        right=thin if right else none
    )

def safe_write_value(ws, r, c, value, is_bold=False, size=None, num_format=None, align='center', border_dict=None):
    target_cell = ws.cell(row=r, column=c)
    for merged_range in ws.merged_cells.ranges:
        if target_cell.coordinate in merged_range:
            target_cell = ws.cell(row=merged_range.min_row, column=merged_range.min_col)
            break
    target_cell.value = value
    f_name = target_cell.font.name if target_cell.font else 'Arial'
    target_cell.font = Font(name=f_name, size=size if size else 11, bold=is_bold)
    if num_format: target_cell.number_format = num_format
    target_cell.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    if border_dict is None: apply_custom_border(target_cell)
    else: apply_custom_border(target_cell, **border_dict)
    return target_cell

def process_invoice_v62():
    master_file = '진성물류_최종보완_전품목.xlsx'
    trans_file = '전송1_최종결과_S열수정완료.xlsx'
    template_file = '인패킹.xlsx'
    
    # 위안화(￥) 사용 화주 리스트 (필요시 추가)
    YUAN_PARTNERS = ["나무마트", "TREE MART", "소프트룸"]

    now = datetime.now()
    current_date = now.strftime('%Y-%m-%d')
    folder_name = f"인패킹_최종본_{now.strftime('%m%d_%H%M')}"
    if not os.path.exists(folder_name): os.makedirs(folder_name)

    try:
        trans_db = {}
        if os.path.exists(trans_file):
            wb_t = openpyxl.load_workbook(trans_file, data_only=True)
            ws_t = wb_t.active
            for r in range(4, ws_t.max_row + 1):
                bl = str(ws_t.cell(row=r, column=13).value or "").strip()
                if bl:
                    trans_db[bl] = {
                        'shipper': ws_t.cell(row=r, column=32).value,
                        'consignee': ws_t.cell(row=r, column=38).value,
                        'address': ws_t.cell(row=r, column=39).value
                    }

        m_wb = openpyxl.load_workbook(master_file, data_only=True)
        m_ws = m_wb.active
        
        m_merged_ranges = {"D": [], "H": []}
        for m_range in m_ws.merged_cells.ranges:
            if m_range.min_col <= 4 <= m_range.max_col: m_merged_ranges["D"].append((m_range.min_row, m_range.max_row))
            if m_range.min_col <= 8 <= m_range.max_col: m_merged_ranges["H"].append((m_range.min_row, m_range.max_row))

        data_map = {}
        curr_bl, last_box = None, ""

        for r in range(3, m_ws.max_row + 1):
            bl_val = m_ws.cell(row=r, column=1).value
            if bl_val: curr_bl = str(bl_val).strip()
            
            p_name = str(m_ws.cell(row=r, column=3).value or "").strip()
            client_name = str(m_ws.cell(row=r, column=2).value or "").strip()
            if not curr_bl or not p_name or any(x in p_name for x in ["합계", "총계"]): continue

            # 통화 감지 로직 강화
            price_raw = str(m_ws.cell(row=r, column=9).value or "")
            amt_raw = str(m_ws.cell(row=r, column=10).value or "")
            
            # 1. ￥ 기호가 직접 있는 경우 2. 화주명이 위안화 리스트에 있는 경우
            is_yuan = "￥" in price_raw or "￥" in amt_raw or any(p in client_name for p in YUAN_PARTNERS)
            
            if curr_bl not in data_map: 
                data_map[curr_bl] = {'items': [], 'currency': '$'}
            
            if is_yuan: data_map[curr_bl]['currency'] = '￥'
            
            box_no_val = str(m_ws.cell(row=r, column=8).value or "").strip()
            if box_no_val: last_box = box_no_val
            
            d_merge = next((m for m in m_merged_ranges["D"] if m[0] <= r <= m[1]), None)
            h_merge = next((m for m in m_merged_ranges["H"] if m[0] <= r <= m[1]), None)
            
            data_map[curr_bl]['items'].append({
                'box_no': last_box, 'product': p_name,
                'ctns': safe_float(m_ws.cell(row=r, column=4)),
                'pcs': safe_float(m_ws.cell(row=r, column=6)),
                'price': safe_float(m_ws.cell(row=r, column=9)),
                'kgs': safe_float(m_ws.cell(row=r, column=11)),
                'cbm': safe_float(m_ws.cell(row=r, column=7)),
                'd_merge': d_merge, 'h_merge': h_merge
            })

        for bl, group in data_map.items():
            items = group['items']
            curr_sym = group['currency']
            cur_format = f'"{curr_sym}"#,##0.00'
            
            info = trans_db.get(bl, {'shipper': '', 'consignee': bl, 'address': ''})
            safe_name = re.sub(r'[\\/:*?"<>|]', '_', str(info['consignee'] or bl))
            wb = openpyxl.load_workbook(template_file)
            ws = wb.active

            # 상단 및 서식
            safe_write_value(ws, 1, 1, info['shipper'], is_bold=True, size=18, align='center')
            ws.merge_cells('A7:D7')
            safe_write_value(ws, 7, 1, info['consignee'], is_bold=True, align='left', border_dict={'top':False,'bottom':False,'left':True,'right':True})
            ws.merge_cells('A8:D8')
            safe_write_value(ws, 8, 1, info['address'], align='left', border_dict={'top':False,'bottom':False,'left':True,'right':True})
            safe_write_value(ws, 10, 6, current_date, align='center', border_dict={'top':False,'bottom':False,'left':False,'right':False})
            ws['A10'] = None

            start_r = 16
            for m_range in list(ws.merged_cells.ranges):
                if m_range.min_row >= start_r: ws.unmerge_cells(str(m_range))

            t_ctns, t_amt, t_kgs, t_cbm = 0, 0, 0, 0
            merge_trackers = {"C": {}, "A": {}}

            for i, it in enumerate(items):
                curr_r = start_r + i
                amt = round(it['pcs'] * it['price'], 2)
                t_amt += amt; t_kgs += it['kgs']; t_cbm += it['cbm']
                
                row_data = [(1, it['box_no'], None), (2, it['product'], None), (3, it['ctns'], '#,##0'), 
                            (4, it['pcs'], '#,##0'), (5, it['price'], cur_format), (6, amt, cur_format),
                            (7, it['kgs'], '#,##0.00'), (8, it['cbm'], '#,##0.00')]
                
                for c_idx, val, fmt in row_data:
                    if c_idx == 3:
                        if it['d_merge']:
                            m_s = it['d_merge'][0]
                            if m_s not in merge_trackers["C"]:
                                merge_trackers["C"][m_s] = {'s': curr_r, 'e': curr_r}; t_ctns += val
                            else: val = None; merge_trackers["C"][m_s]['e'] = curr_r
                        else: t_ctns += val
                    if c_idx == 1 and it['h_merge']:
                        m_s = it['h_merge'][0]
                        if m_s not in merge_trackers["A"]: merge_trackers["A"][m_s] = {'s': curr_r, 'e': curr_r}
                        else: val = None; merge_trackers["A"][m_s]['e'] = curr_r
                    safe_write_value(ws, curr_r, c_idx, val, num_format=fmt)

            for b in merge_trackers["A"].values():
                if b['s'] != b['e']: ws.merge_cells(start_row=b['s'], start_column=1, end_row=b['e'], end_column=1)
            for b in merge_trackers["C"].values():
                if b['s'] != b['e']: ws.merge_cells(start_row=b['s'], start_column=3, end_row=b['e'], end_column=3)
            
            end_r = start_r + len(items) - 1
            if len(items) > 1:
                for col in [7, 8]:
                    ws.merge_cells(start_row=start_r, start_column=col, end_row=end_r, end_column=col)
                    safe_write_value(ws, start_r, col, t_kgs if col==7 else t_cbm, num_format='#,##0.00')

            total_r = start_r + len(items)
            if ws.max_row > total_r: ws.delete_rows(total_r, ws.max_row - total_r + 1)
            safe_write_value(ws, total_r, 2, "TOTAL", is_bold=True)
            total_vals = {3: t_ctns, 6: t_amt, 7: t_kgs, 8: t_cbm}
            for c_idx in range(1, 9):
                val = total_vals.get(c_idx, "")
                fmt = cur_format if c_idx in [5, 6] else ('#,##0' if c_idx == 3 else ('#,##0.00' if c_idx >= 7 else None))
                safe_write_value(ws, total_r, c_idx, val, is_bold=True, num_format=fmt)

            ws.print_area = f'A1:H{total_r}'
            ws.page_setup.fitToWidth = 1
            wb.save(os.path.join(folder_name, f"{safe_name}.xlsx"))
            print(f"✅ {safe_name} 생성 완료 (통화: {curr_sym})")

    except Exception:
        traceback.print_exc()

if __name__ == "__main__":
    process_invoice_v62()
    input("\n✨ 화주명 기반 통화 감지 보완 완료! 엔터를 눌러 종료하세요.")