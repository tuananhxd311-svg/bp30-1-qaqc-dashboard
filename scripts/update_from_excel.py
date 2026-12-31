import openpyxl, json, os
from collections import Counter, defaultdict
from datetime import datetime, date

scratch = '/Users/maithao/.gemini/antigravity/brain/4b296d17-4003-4c42-8dbd-d0ca79ed7d0b/scratch'

def parse_date(val):
    if isinstance(val, (datetime, date)):
        return val.strftime('%Y-%m-%d')
    if isinstance(val, str):
        s = val.strip()
        for fmt in ('%d/%m/%Y', '%Y-%m-%d', '%d-%m-%Y', '%d/%m/%y'):
            try:
                return datetime.strptime(s[:10], fmt).strftime('%Y-%m-%d')
            except:
                pass
    return None

def week_info(iso_date):
    if not iso_date: return ('Chưa rõ', 'Chưa rõ')
    dt = datetime.strptime(iso_date, '%Y-%m-%d')
    y, w, _ = dt.isocalendar()
    return (f"{y}-W{w:02d}", f"W{w:02d}/{str(y)[2:]}")

# 1. MAT APPROVAL
wb1 = openpyxl.load_workbook(os.path.join(scratch, 'Bang_tong_hop_vat_lieu_ky_duyet_BP30-BP30.1_291226_2.xlsx'), data_only=True, read_only=True)
mat_sheets = {}
for sname, key in [('1 BP30.1 Đại trà', 'bp30_1_dai_tra'), ('2 BP30 Đại trà', 'bp30_dai_tra'), ('3 BP30 Căn mẫu', 'bp30_can_mau')]:
    ws = wb1[sname]
    rows = list(ws.iter_rows(values_only=True))
    items = []
    for r in rows[3:]:
        if r[0] is None: continue
        kd = str(r[7] or '').strip()
        if 'TT: A' in kd: status = 'Approved (A)'
        elif 'TT: P' in kd: status = 'Pending (P)'
        elif 'Chưa có ghi nhận' in kd: status = 'Chưa ký duyệt'
        else: status = 'Khác'
        items.append({
            'stt': str(r[0]),
            'vi_tri': str(r[1] or '').strip(),
            'ten_vat_tu': str(r[2] or '').strip(),
            'ma_vat_tu': str(r[3] or '').strip(),
            'ncc': str(r[6] or '').strip() or 'Chưa rõ',
            'status': status,
            'mat_procore': str(r[8] or '').strip(),
            'dong_nhat': str(r[10] or '').strip(),
            'canh_bao': str(r[11] or '').strip(),
        })
    mat_sheets[key] = items

ws4 = wb1['4 Cảnh báo & Đồng nhất']
alerts = []
for r in list(ws4.iter_rows(values_only=True))[3:]:
    if r[0] is None: continue
    alerts.append({
        'stt': str(r[0]),
        'muc': str(r[1] or '').strip(),
        'vat_tu': str(r[2] or '').strip(),
        'noi_dung': str(r[3] or '').strip(),
        'nguon': str(r[4] or '').strip(),
        'viec_can_lam': str(r[5] or '').strip(),
    })
wb1.close()

# 2. BBNTVL
wb2 = openpyxl.load_workbook(os.path.join(scratch, 'TBP-TB30.1-BBNTVL-RV9.xlsm'), data_only=True, read_only=True)
ws2 = wb2['Data']
rows2 = list(ws2.iter_rows(values_only=True))
bbntvl_batches = []
for r in rows2[6:]:
    stt = r[1]
    if stt is None or str(stt).strip() == '': continue
    stt_s = str(stt).strip()
    if '.' not in stt_s and stt_s.isdigit():
        ngay_nb = parse_date(r[14])
        ngay_yc = parse_date(r[16]) if len(r) > 16 else None
        ngay_tvgs = parse_date(r[21]) if len(r) > 21 else None
        ref_date = ngay_tvgs or ngay_nb or ngay_yc
        wk_sort, wk_lbl = week_info(ref_date)
        
        san_xuat = str(r[27] or '').strip() if len(r) > 27 else ''
        ky_tvgs = str(r[28] or '').strip() if len(r) > 28 else ''
        ky_nhan_bo = str(r[29] or '').strip() if len(r) > 29 else ''
        up_procore = str(r[30] or '').strip() if len(r) > 30 else ''
        nhat_ky = str(r[32] or '').strip() if len(r) > 32 else ''
        scan = str(r[33] or '').strip() if len(r) > 33 else ''
        
        bbntvl_batches.append({
            'stt': int(stt_s),
            'doi_tuong': str(r[2] or '').strip(),
            'so_yc': str(r[3] or '').strip(),
            'so_bbnt_tvgs': str(r[5] or '').strip(),
            'so_mat': str(r[7] or '').strip(),
            'ncc': str(r[8] or '').strip() or 'Chưa rõ',
            'ngay_nb': ngay_nb,
            'ngay_tvgs': ngay_tvgs,
            'week_sort': wk_sort,
            'week_label': wk_lbl,
            'san_xuat': bool(san_xuat),
            'ky_tvgs': ky_tvgs.upper() == 'X' or bool(ky_tvgs),
            'ky_nhan_bo': ky_nhan_bo.upper() == 'X' or bool(ky_nhan_bo),
            'up_procore': up_procore.upper() == 'X' or bool(up_procore),
            'nhat_ky': nhat_ky.upper() == 'X' or bool(nhat_ky),
            'scan': scan.upper() == 'X' or bool(scan),
            'ghi_chu': str(r[31] or '').strip() if len(r) > 31 else '',
        })
wb2.close()

# 3. NTCV
wb3 = openpyxl.load_workbook(os.path.join(scratch, '20261216_-_BP30.1-NTCV-YCNT_-_VR14.xlsx'), data_only=True, read_only=True)
ws3 = wb3['DATA']
rows3 = list(ws3.iter_rows(values_only=True))
ntcv_items = []
for r in rows3[8:]:
    doi_tuong = str(r[2] or '').strip()
    if not doi_tuong: continue
    ngay_nb = parse_date(r[12])
    ngay_yc = parse_date(r[13])
    ngay_bbnt = parse_date(r[16])
    ref_date = ngay_bbnt or ngay_yc or ngay_nb
    wk_sort, wk_lbl = week_info(ref_date)
    
    da_trinh = str(r[21] or '').strip()
    da_ky = str(r[22] or '').strip()
    scan = str(r[23] or '').strip()
    procore = str(r[24] or '').strip()
    nhat_ky = str(r[28] or '').strip() if len(r) > 28 else ''
    
    ntcv_items.append({
        'stt': str(r[1] or '').strip(),
        'doi_tuong': doi_tuong,
        'khu_vuc': str(r[3] or '').strip() or 'Khác',
        'hang_muc': str(r[4] or '').strip() or 'Khác',
        'chi_tiet': str(r[5] or '').strip(),
        'so_wir': str(r[6] or '').strip(),
        'so_bbnt': str(r[7] or '').strip(),
        'ngay_nb': ngay_nb,
        'ngay_bbnt': ngay_bbnt,
        'week_sort': wk_sort,
        'week_label': wk_lbl,
        'tvgs': str(r[17] or '').strip(),
        'da_trinh': da_trinh,
        'da_ky_tvgs': da_ky.upper() == 'X' or bool(da_ky),
        'scan': scan.upper() == 'X' or bool(scan),
        'up_procore': procore.upper() == 'X' or bool(procore),
        'nhat_ky': nhat_ky.upper() == 'X' or bool(nhat_ky),
    })
wb3.close()

print('BBNTVL summary:')
print('  Total batches:', len(bbntvl_batches))
print('  Ký TVGS 1 bộ:', sum(1 for x in bbntvl_batches if x['ky_tvgs']))
print('  Ký nhân bộ:', sum(1 for x in bbntvl_batches if x['ky_nhan_bo']))
print('  Up Procore:', sum(1 for x in bbntvl_batches if x['up_procore']))
print('  Scan:', sum(1 for x in bbntvl_batches if x['scan']))
print('  Nhật ký Procore:', sum(1 for x in bbntvl_batches if x['nhat_ky']))
print('  Weeks count:', len(set(x['week_sort'] for x in bbntvl_batches)))

print('\nNTCV summary:')
print('  Total items:', len(ntcv_items))
print('  Đã ký TVGS:', sum(1 for x in ntcv_items if x['da_ky_tvgs']))
print('  Scan:', sum(1 for x in ntcv_items if x['scan']))
print('  Up Procore:', sum(1 for x in ntcv_items if x['up_procore']))
print('  Nhật ký Procore:', sum(1 for x in ntcv_items if x['nhat_ky']))
print('  Weeks count:', len(set(x['week_sort'] for x in ntcv_items)))

# Save full JSON
data = {
    'generated_at': datetime.now().strftime('%d/%m/%Y %H:%M') + ' (GMT+7)',
    'package': 'BP30.1 - Thi công hoàn thiện nội thất (Tiến Bộ Plaza)',
    'onedrive_folders': [
        {'code': '1.SPEC', 'name': 'Chỉ dẫn kỹ thuật (SPEC)', 'items': 0, 'updated': '2026-12-23'},
        {'code': '2.MAT', 'name': 'Đệ trình & Phê duyệt vật liệu (MAT)', 'items': 7, 'updated': '2026-12-29'},
        {'code': '3.Nghiệm thu vật liệu', 'name': 'Nghiệm thu vật liệu đầu vào (BBNTVL)', 'items': 5, 'updated': '2026-12-31'},
        {'code': '4.Nghiệm thu công việc', 'name': 'Nghiệm thu công việc xây dựng (NTCV)', 'items': 7, 'updated': '2026-12-31'},
        {'code': '5.Thí nghiệm đối chứng', 'name': 'Thí nghiệm đối chứng (KQTN)', 'items': 1, 'updated': '2026-11-18'},
    ],
    'mat_approval': mat_sheets,
    'mat_alerts': alerts,
    'bbntvl': bbntvl_batches,
    'ntcv': ntcv_items,
}
with open(os.path.join(scratch, 'dashboard_data.json'), 'w', encoding='utf-8') as f:
    json.dump(data, f, ensure_ascii=False, indent=2)
print('\nSaved dashboard_data.json')
