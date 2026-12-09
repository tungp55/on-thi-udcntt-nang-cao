#!/usr/bin/env python3
"""Build data/data.js + files/ from the original materials.
Usage: python3 -I tools/build.py <thư mục 'Mức độ nâng cao' đã giải nén> <site dir>
"""
import sys, os, re, json, html, shutil, subprocess, unicodedata, difflib, glob, random
from PIL import Image

SRC, SITE = sys.argv[1], sys.argv[2]
TOOLS = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, TOOLS)
from clean import clean as ocr_clean

def nfc(s): return unicodedata.normalize('NFC', s)
def slug(s):
    s = nfc(s).replace('đ', 'd').replace('Đ', 'D')
    s = unicodedata.normalize('NFD', s)
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn')
    s = re.sub(r'[^A-Za-z0-9.]+', '-', s).strip('-').lower()
    return s
def txt(h):
    t = re.sub(r'<[^>]+>', ' ', h); t = html.unescape(t).replace('\xa0', ' ')
    return re.sub(r'\s+', ' ', nfc(t)).strip()
def fix(s):
    s = ocr_clean(s)
    for a, b in [('->•', ''), (' r vào ', ' và '), ('Hormat', 'Format'), ('-|Á •? • tê', 'tên'), ('Referenrce', 'Reference'),
                 ('Boookmark', 'Bookmark'), ('Conlumns', 'Columns'), ('meresuement', 'measurement'), ('Precendents', 'Precedents')]:
        s = s.replace(a, b)
    return re.sub(r'\s+', ' ', s).strip()

FILES = os.path.join(SITE, 'files')
if os.path.isdir(FILES): shutil.rmtree(FILES)
os.makedirs(FILES)

def put(src, sub, name=None):
    """copy src into files/sub/, downscale big jpgs; return web path"""
    d = os.path.join(FILES, sub); os.makedirs(d, exist_ok=True)
    base = name or slug(os.path.basename(src))
    dst = os.path.join(d, base)
    if src.lower().endswith('.jpg'):
        im = Image.open(src)
        if max(im.size) > 1600: im.thumbnail((1600, 1600))
        im.convert('RGB').save(dst, quality=82, optimize=True)
    else:
        shutil.copyfile(src, dst)
    return 'files/' + sub + '/' + base

def pandoc_md(md):
    return subprocess.run(['pandoc', '-f', 'markdown+pipe_tables+lists_without_preceding_blankline-blank_before_blockquote+fenced_divs', '-t', 'html', '--no-highlight'], input=md, capture_output=True, text=True, check=True).stdout

def split_sections(path):
    """split a content .md by '## ' headers -> list of dict(title, tags, topic, html)"""
    s = open(path, encoding='utf8').read()
    out = []
    for part in re.split(r'^## ', s, flags=re.M)[1:]:
        title, body = part.split('\n', 1)
        tags = re.findall(r'<!--\s*tags:\s*([^>]*)-->', body)
        topic = re.findall(r'<!--\s*topic:\s*(\w+)\s*-->', body)
        body = re.sub(r'<!--.*?-->', '', body)
        out.append({'title': title.strip(), 'tags': [t.strip() for t in tags[0].split(',')] if tags else [],
                    'topic': topic[0] if topic else None, 'html': pandoc_md(body)})
    return out

ROOT = SRC
D1 = os.path.join(ROOT, '01. Đề cương - Hướng dẫn ôn thi')
D2 = os.path.join(ROOT, '02. Lý thuyết')
D3 = os.path.join(ROOT, '03. Đề thi thực hành nâng cao')
D4 = os.path.join(ROOT, '04. Bài tập luyện thêm')
data = {}

# ---------- Phần 1: tài liệu gốc ----------
tmp = '/tmp/udcntt_build'; os.makedirs(tmp, exist_ok=True)
docs = []
for fn, title in [('Đề cương ôn tập chứng chỉ CNTT nâng cao.docx', 'Đề cương ôn tập (theo TT 03/2014/TT-BTTTT)'),
                  ('Hướng dẫn nội dung thực hành môn tin học.doc', 'Hướng dẫn một số nội dung thực hành (Word, Excel, PowerPoint)'),
                  ('Đề thi thử - Phần 1.doc', 'Đề thi thử – Phần 1 (đề)'),
                  ('Đề thi thử - Phần 2.doc', 'Đề thi thử – Phần 2 (văn bản mẫu BMI)')]:
    src = os.path.join(D1, fn)
    conv = src
    if fn.endswith('.doc'):
        subprocess.run(['soffice', '--headless', '--convert-to', 'docx', '--outdir', tmp, src], capture_output=True, check=True)
        conv = os.path.join(tmp, os.path.basename(fn)[:-4] + '.docx')
    mdir = os.path.join(FILES, 'tai-lieu', 'media-' + os.path.splitext(slug(fn))[0])
    h = subprocess.run(['pandoc', conv, '-t', 'html', '--extract-media=' + mdir], capture_output=True, text=True, check=True).stdout
    h = h.replace(SITE.rstrip('/') + '/', '').replace(mdir, 'files/tai-lieu/media-' + os.path.splitext(slug(fn))[0])
    # convert emf/wmf images that browsers can't show
    for m in glob.glob(mdir + '/**/*', recursive=True):
        if m.lower().endswith(('.emf', '.wmf')):
            subprocess.run(['soffice', '--headless', '--convert-to', 'png', '--outdir', os.path.dirname(m), m], capture_output=True)
            h = h.replace(os.path.basename(m), os.path.basename(m).rsplit('.', 1)[0] + '.png')
    h = re.sub(r'\s(width|height)="[^"]*"', '', h)
    h = re.sub(r'style="width:[^"]*"', '', h)
    docs.append({'id': os.path.splitext(slug(fn))[0], 'title': title, 'html': h, 'file': put(src, 'tai-lieu')})
data['docs'] = docs
data['theoryFiles'] = [
    {'title': 'Ngân hàng câu hỏi lý thuyết nâng cao (Word)', 'file': put(os.path.join(D2, 'Ngân hàng câu hỏi lý thuyết nâng cao.docx'), 'ly-thuyet')},
    {'title': 'Tổng hợp câu hỏi lý thuyết (bản in, Excel)', 'file': put(os.path.join(D2, 'Tổng hợp câu hỏi lý thuyết nâng cao (bản in).xlsx'), 'ly-thuyet')},
    {'title': 'Đáp án thi lý thuyết tin học nâng cao (PDF)', 'file': put(os.path.join(D2, 'Đáp án thi lý thuyết tin học nâng cao.pdf'), 'ly-thuyet')},
]

# ---------- Phần 2: trắc nghiệm ----------
quiz_raw = json.load(open(sys.argv[3] if len(sys.argv) > 3 else '/tmp/work/quiz_raw.json'))
bank = json.load(open(sys.argv[4] if len(sys.argv) > 4 else '/tmp/work/bank.json'))
TOPICS = {
 'w1': 'Word · Môi trường làm việc & Template', 'w2': 'Word · Định dạng nâng cao', 'w3': 'Word · Bảng biểu',
 'w4': 'Word · Tham chiếu & liên kết', 'w5': 'Word · Trường, biểu mẫu & trộn thư', 'w6': 'Word · Cộng tác & bảo vệ',
 'w7': 'Word · Section, trang & in ấn',
 'x1': 'Excel · Môi trường, lưu file & bảo mật', 'x2': 'Excel · Định dạng & thao tác', 'x3': 'Excel · Hàm & công thức',
 'x4': 'Excel · Biểu đồ', 'x5': 'Excel · Liên kết & dữ liệu ngoài', 'x6': 'Excel · Phân tích dữ liệu', 'x7': 'Excel · Ghi chú & lần vết',
 'p1': 'PowerPoint · Kế hoạch & thiết kế', 'p2': 'PowerPoint · Slide Master & Template', 'p3': 'PowerPoint · Đồ họa, biểu đồ & hiệu ứng',
 'p4': 'PowerPoint · Liên kết & xuất nhập', 'p5': 'PowerPoint · Điều khiển trình chiếu'}
RANGES = {'IU07': [(16, 'w1'), (54, 'w2'), (73, 'w3'), (101, 'w4'), (119, 'w5'), (134, 'w6'), (150, 'w7')],
          'IU08': [(20, 'x1'), (53, 'x2'), (82, 'x3'), (101, 'x4'), (110, 'x5'), (133, 'x6'), (138, 'x3'), (141, 'x7'), (142, 'x3'), (148, 'x7'), (149, 'x4'), (150, 'x7')],
          'IU09': [(23, 'p1'), (48, 'p2'), (98, 'p3'), (118, 'p4'), (150, 'p5')]}
def topic_of(mod, n):
    for hi, t in RANGES[mod]:
        if n <= hi: return t
LEVEL = {'Dễ': 1, 'Trungbình': 2, 'Khó': 3}
pool = []
for b in bank:
    pool.append({'id': 'B' + b['mod'][-1] + b['n'].zfill(3), 'q': fix(b['q']), 'o': [fix(x) for x in b['opts']], 'a': 0,
                 't': topic_of(b['mod'], int(b['n'])), 'lv': LEVEL.get(b['level'], 0), 'src': 'Ngân hàng ' + b['mod'] + ' câu ' + b['n']})
def norm(s): return re.sub(r'[^0-9a-zà-ỹđ]+', '', s.lower())
bk = [(norm(p['q']), norm(p['o'][0]), p) for p in pool]
KW = [('x', ['excel', 'bảng tính', 'worksheet', 'pivot', 'ô tính', 'cell', 'sheet']), ('p', ['powerpoint', 'slide', 'trình chiếu', 'thuyết trình']), ('w', ['word', 'văn bản', 'mail', 'bookmark', 'template', 'style'])]
exams = []
extra_ids = set()
qmap = {}
for qid, q in quiz_raw['bank'].items():
    qt, opts = txt(q['q']), [txt(o) for o in q['opts']]
    a1, a2 = norm(qt), norm(opts[q['ans']])
    best, bp = 0, None
    for bq, ba, p in bk:
        if difflib.SequenceMatcher(None, a1, bq).quick_ratio() < 0.5: continue
        r = difflib.SequenceMatcher(None, a1, bq).ratio() * 0.7 + difflib.SequenceMatcher(None, a2, ba).ratio() * 0.3
        if r > best: best, bp = r, p
    if bp is not None and best >= 0.45: t = bp['t']
    else:
        low = qt.lower(); t = None
        for pre, kws in KW:
            if any(k in low for k in kws): t = {'x': 'x2', 'p': 'p3', 'w': 'w2'}[pre]; break
        t = t or 'w2'
    item = {'id': 'H' + qid, 'q': qt, 'o': opts, 'a': q['ans'], 't': t, 'lv': 0, 'src': ''}
    qmap[qid] = item
    if best < 0.75: extra_ids.add(qid)
for e in quiz_raw['exams']:
    exams.append({'name': nfc(e['name']), 'qs': ['H' + i for i in e['qs']]})
    for i in e['qs']:
        if qmap[i]['src'] == '': qmap[i]['src'] = nfc(e['name'])
for qid in extra_ids: pool.append(qmap[qid])
data['quiz'] = {'topics': TOPICS, 'pool': pool, 'examQs': {('H' + k): v for k, v in qmap.items()}, 'exams': exams}
print('pool', len(pool), 'exam qs', len(qmap), 'extra', len(extra_ids), file=sys.stderr)

# theory
data['theory'] = {m: split_sections(os.path.join(SITE, 'content', 'theory', m + '.md')) for m in ['word', 'excel', 'powerpoint']}

# ---------- Phần 3: thực hành ----------
EXAMS = [
 ('de01', 'Đề 01', 'Thư mời · Doanh thu bia · Đảo Bali', 'A200227006'),
 ('de02', 'Đề 02', 'Thành phố Phuket · Chấm công tính lương · Du lịch thế giới', 'A200223005'),
 ('de03', 'Đề 03', 'Vịnh Hạ Long · Bảng lương tháng 5/2020 · Địa danh Hà Nội', 'A200731011'),
 ('de04', 'Đề 04', 'Bìa báo cáo HVKTQS · Nhập xuất gạo 2019 · Món ăn ngày Tết', 'A200630010'),
 ('de05', 'Đề 05', 'Biên bản kiểm toán · Chấm công tuần · Danh lam thắng cảnh', 'A191228003'),
 ('de06', 'Đề 06', 'Nhịp sinh học · Thanh toán giảng dạy · Tổng kết đào tạo', 'A1905001'),
 ('de07', 'Đề 07', 'Loài hổ · Kết quả tuyển sinh · Di tích lịch sử', 'A200314008'),
 ('de08', 'Đề 08', 'Coronavirus · Lương tuần nhân viên · Đặc sản Hà Nội', 'A200205004'),
 ('de09', 'Đề 09', 'Tài liệu có mục lục · Điểm TB & học bổng · Slide báo cáo (+ Vũ Hán)', 'A190610002'),
 ('de10', 'Đề 10', 'Bookmark & mật khẩu · Xuất khẩu gạo quý IV · Vòng quanh thế giới', 'A200302007'),
 ('de11', 'Đề 11', 'Italia · Kết quả thi thử lớp 12E · Các loài hoa', 'A200330009')]
folders = sorted(os.listdir(D3))
prac = []
for (eid, name, title, code), folder in zip(EXAMS, folders):
    fp = os.path.join(D3, folder)
    imgs = [put(f, 'thuc-hanh/' + eid, 'anh-%02d.jpg' % (i + 1)) for i, f in enumerate(sorted(glob.glob(fp + '/Ảnh chụp đề/*.jpg')))]
    pdfs = [put(f, 'thuc-hanh/' + eid) for f in sorted(glob.glob(fp + '/*.pdf'))]
    samples = [{'name': nfc(os.path.basename(f)), 'file': put(f, 'thuc-hanh/' + eid + '/bai-mau')} for f in sorted(glob.glob(fp + '/Bài mẫu/*'))]
    prac.append({'id': eid, 'name': name, 'title': title, 'code': code, 'folder': nfc(folder), 'images': imgs, 'pdfs': pdfs, 'samples': samples,
                 'sections': split_sections(os.path.join(SITE, 'content', 'practice', eid + '.md')),
                 'exam': split_sections(os.path.join(SITE, 'content', 'exam', eid + '.md')) if os.path.exists(os.path.join(SITE, 'content', 'exam', eid + '.md')) else []})
data['practice'] = prac
data['tags'] = {
 'w-page': 'Định dạng trang, lề, viền trang', 'w-mailmerge': 'Trộn thư (Mail Merge)', 'w-wordart': 'WordArt / chữ nghệ thuật',
 'w-columns': 'Chia cột', 'w-dropcap': 'Drop Cap', 'w-bullet': 'Bullet tùy chỉnh', 'w-list': 'Danh sách nhiều cấp',
 'w-caption': 'Caption ảnh/bảng', 'w-crossref': 'Cross-reference', 'w-hyperlink': 'Hyperlink', 'w-bookmark': 'Bookmark',
 'w-protect': 'Mật khẩu / bảo vệ', 'w-tab': 'Tab & dấu chấm dẫn', 'w-style': 'Tạo/sửa Style', 'w-heading': 'Heading',
 'w-toc': 'Mục lục tự động', 'w-equation': 'Equation (công thức)', 'w-watermark': 'Watermark', 'w-footnote': 'Footnote',
 'w-section': 'Section break', 'w-pagenum': 'Số trang', 'w-table': 'Bảng (gộp ô…)', 'w-shape': 'Shape / Text Box',
 'x-input': 'Nhập liệu theo quy tắc mã', 'x-format': 'Định dạng, kẻ khung', 'x-pagesetup': 'Thiết lập trang in',
 'x-vlookup': 'VLOOKUP', 'x-hlookup': 'HLOOKUP', 'x-text': 'LEFT / RIGHT / MID', 'x-intmod': 'INT / MOD',
 'x-sumif': 'SUMIF / SUMIFS', 'x-countif': 'COUNTIF / COUNTBLANK', 'x-if': 'IF lồng nhau', 'x-and': 'AND', 'x-or': 'OR',
 'x-round': 'ROUND (làm tròn)', 'x-cf': 'Conditional Formatting', 'x-choose': 'CHOOSE', 'x-date': 'Hàm ngày (DATEDIF, TODAY)',
 'x-absref': 'Địa chỉ tuyệt đối', 'x-filter': 'Rút trích (Advanced Filter)', 'x-chart': 'Biểu đồ', 'x-sort': 'Sắp xếp',
 'x-dfunc': 'Hàm CSDL (DMAX, DMIN…)', 'x-time': 'Hàm giờ (HOUR, MINUTE…)', 'x-sum': 'SUM',
 'p-master': 'Slide Master', 'p-headerfooter': 'Số trang, ngày, footer', 'p-anim': 'Animation & Transition',
 'p-chart': 'Biểu đồ (Chart)', 'p-smartart': 'SmartArt', 'p-layout': 'Bố cục slide', 'p-customlayout': 'Tạo Layout mới',
 'p-table': 'Bảng trong slide'}

# ---------- Phần 4: luyện thêm ----------
extra = []
for key, sub, md, pat in [('excel', 'Excel cơ bản - 10 đề', 'excel', 'Đề *.pdf'), ('powerpoint', 'PowerPoint cơ bản - 10 đề', 'powerpoint', 'Đề *.pdf'), ('word', 'Word cơ bản - 4 đề', 'word', 'Đề *.pdf')]:
    fp = os.path.join(D4, sub)
    secs = split_sections(os.path.join(SITE, 'content', 'extra', md + '.md'))
    items = []
    for f in sorted(glob.glob(os.path.join(fp, pat))):
        n = int(re.findall(r'\d+', os.path.basename(f))[0])
        sample = glob.glob(os.path.join(fp, 'Đề %02d - bài mẫu.xlsx' % n))
        items.append({'n': n, 'pdf': put(f, 'luyen-them/' + key), 'sample': put(sample[0], 'luyen-them/' + key) if sample else None})
    extra.append({'key': key, 'name': nfc(sub), 'intro': secs[0], 'sections': secs[1:], 'items': items})
data['extra'] = extra

js = 'window.DATA=' + json.dumps(data, ensure_ascii=False, separators=(',', ':')) + ';\n'
os.makedirs(os.path.join(SITE, 'data'), exist_ok=True)
open(os.path.join(SITE, 'data', 'data.js'), 'w', encoding='utf8').write(js)
print('data.js', len(js) // 1024, 'KB', file=sys.stderr)
