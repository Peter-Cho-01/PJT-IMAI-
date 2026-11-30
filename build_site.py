"""[v7 부서 Master] master.xlsx → 비밀번호로 암호화된 현황판 site/index.html (+ site/hash.txt)
- 현황판에 필요한 시트 5개의 저장값만 뽑아(수식·다른 시트 제외) AES-256-GCM으로 암호화한다.
- 키 = PBKDF2-SHA256(비밀번호, salt, 600,000회). salt는 저장소마다 고정 → '7일 기억'이 갱신 후에도 유지됨.
usage: python build_site.py master.xlsx template/viewer.html site   (환경변수 DASH_PASSWORD 필수)
"""
import base64, datetime, hashlib, html, io, json, os, re, sys, zipfile
from cryptography.hazmat.primitives import hashes
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC

MASTER, TPL, OUTDIR = sys.argv[1:4]
PW = os.environ.get("DASH_PASSWORD", "")
if len(PW) < 8:
    sys.exit("실패: 저장소 Secrets에 DASH_PASSWORD(8자 이상, 12자 이상 권장)가 없습니다.")
ITER = 600_000
NEED = ['Html 전용', 'Dry Powder', '월별 Dry Powder', 'DP_현황판', 'Dash Board', 'S3~G2 배분', '국내 딜 인벤토리', '해외 딜 인벤토리']
IMA_SHEET = re.compile(r'^[SG]\d{1,2}$')
ASIS_SHEET = re.compile(r'^AsIs_[SG]\d{1,2}$')
CASH_SHEET = re.compile(r'^AsIs_(거래내역|지급주기|지급일정)$')   # 원장 수령 이력 (v7은 거래내역만 있음. 지급주기·지급일정은 예전 구조용)
# v7: 지급일정(AM~CC)·딜 연결표(AM~AW)·지급 주기 입력(AY~BA)·배분 정리(CE~DB)는 시리즈 시트 안, 배분 딜 보정은 S3~G2 배분 BA~BD → 아래 규칙으로 그대로 포함
IMA_ROWS = set(range(1, 64)) | set(range(95, 116)) | set(range(185, 196))   # 제원·Snapshot(22~63)·기표예정 목록(95~115)·재투자금리(189~190)
IMA_MAXCOL = 53                                       # A~BA열만 (오른쪽 계산용 열 제외)


def slim(path):
    z = zipfile.ZipFile(path)
    R = lambda n: z.read(n).decode('utf-8')
    wbx, rels = R('xl/workbook.xml'), R('xl/_rels/workbook.xml.rels')
    relmap = {}
    for m in re.finditer(r'<Relationship\b[^>]*>', rels):
        el = m.group(0); i = re.search(r'Id="([^"]+)"', el); t = re.search(r'Target="([^"]+)"', el)
        if i and t: relmap[i.group(1)] = t.group(1)
    keep, found = [], []
    v3 = bool(re.search(r'name="[SG]\d{1,2}\(구\)"', wbx))   # v3 Master: S1 = 엔진, 'S1(구)' = 기존 모델
    is_eng = lambda nm: bool(ASIS_SHEET.match(nm)) or (v3 and bool(IMA_SHEET.match(nm)))
    is_ima = lambda nm: (not v3 and bool(IMA_SHEET.match(nm))) or bool(re.match(r'^[SG]\d{1,2}\(구\)$', nm))
    for m in re.finditer(r'<sheet\b[^>]*/>', wbx):
        el = m.group(0); nm = html.unescape(re.search(r'name="([^"]+)"', el).group(1)); rid = re.search(r'r:id="([^"]+)"', el).group(1)
        if nm in NEED or is_ima(nm) or is_eng(nm) or CASH_SHEET.match(nm):
            t = relmap[rid]; t = t.lstrip('/') if t.startswith('/') else 'xl/' + t
            keep.append((nm, rid, t, el)); found.append(nm)
    if not any(n in found for n in ('Html 전용', 'Dry Powder', '월별 Dry Powder', 'DP_현황판')):
        sys.exit('실패: Master에 Html 전용(또는 Dry Powder) 시트가 없습니다.')
    sst = re.findall(r'<si>.*?</si>|<si/>', R('xl/sharedStrings.xml'), flags=re.S) if 'xl/sharedStrings.xml' in z.namelist() else []
    remap, used = {}, []

    def fix(m):
        attrs, inner = m.group(1), m.group(2)
        if not re.search(r'\bt="s"', attrs): return m.group(0)
        v = re.search(r'<v>(\d+)</v>', inner)
        if not v: return m.group(0)
        i = int(v.group(1))
        if i not in remap: remap[i] = len(used); used.append(sst[i] if i < len(sst) else '<si/>')
        return f'<c{attrs}>' + inner.replace(v.group(0), f'<v>{remap[i]}</v>', 1) + '</c>'

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as o:
        def put(n, data):  # 고정 시각 → 내용이 같으면 결과도 같음 (변경 감지용)
            zi = zipfile.ZipInfo(n, (2000, 1, 1, 0, 0, 0)); zi.compress_type = zipfile.ZIP_DEFLATED; o.writestr(zi, data)
        put('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        put('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' + ''.join(el for *_, el in keep) + '</sheets></workbook>')
        put('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + ''.join(f'<Relationship Id="{rid}" Target="/{t}"/>' for _, rid, t, _ in keep) + '</Relationships>')
        for nm, rid, t, _ in keep:
            x = R(t)
            x = re.sub(r'<f\b[^>]*/>|<f\b[^>]*>.*?</f>', '', x, flags=re.S)
            x = re.sub(r'<(conditionalFormatting|dataValidations|extLst)\b.*?</\1>', '', x, flags=re.S)
            if is_eng(nm):   # 엔진 시리즈 시트: 저장값 전체 (A~AK 엔진 + AM~DB 지급일정·연결표·입력표·배분 정리)
                x = re.sub(r'<(mergeCells|hyperlinks|rowBreaks|colBreaks|cols)\b.*?</\1>', '', x, flags=re.S)
            if nm == 'AsIs_거래내역':   # 날짜·거래유형·펀드·딜·종목 코드·금액 열만 (B F G J L P)
                x = re.sub(r'<(mergeCells|hyperlinks|rowBreaks|colBreaks|cols)\b.*?</\1>', '', x, flags=re.S)
                x = re.sub(r'<c\b[^>]*?\br="([A-Z]+)\d+"[^>]*?(?:/>|>.*?</c>)', lambda m: m.group(0) if m.group(1) in ('B', 'F', 'G', 'J', 'L', 'P') else '', x, flags=re.S)
            if is_ima(nm):   # 큰 현금흐름 표(196행~)는 빼고 필요한 행만
                x = re.sub(r'<row\b[^>]*?\br="(\d+)"[^>]*?(?:/>|>.*?</row>)', lambda m: m.group(0) if int(m.group(1)) in IMA_ROWS else '', x, flags=re.S)
                x = re.sub(r'<(mergeCells|hyperlinks|rowBreaks|colBreaks)\b.*?</\1>', '', x, flags=re.S)
                def _col(ref):
                    n = 0
                    for ch in re.match(r'[A-Z]+', ref).group(0): n = n * 26 + ord(ch) - 64
                    return n
                x = re.sub(r'<c\b[^>]*?\br="([A-Z]+)\d+"[^>]*?(?:/>|>.*?</c>)', lambda m: m.group(0) if _col(m.group(1)) <= IMA_MAXCOL else '', x, flags=re.S)
            x = re.sub(r'<c(\s[^>]*?[^/])>(.*?)</c>', fix, x, flags=re.S)
            put(t, x)
        put('xl/sharedStrings.xml', '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + ''.join(used) + '</sst>')
    return buf.getvalue(), found


data, found = slim(MASTER)
digest = hashlib.sha256(data + PW.encode() + open(TPL, 'rb').read()).hexdigest()  # 데이터·비밀번호·화면(viewer.html)이 바뀌면 달라짐 → 예약 실행도 배포
repo = os.environ.get("GITHUB_REPOSITORY", "local")
salt = hashlib.sha256(("ima-dp-salt:" + repo).encode()).digest()[:16]
key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=ITER).derive(PW.encode())
iv = os.urandom(12)
ct = AESGCM(key).encrypt(iv, data, None)
built = datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds')
payload = {"v": 1, "name": "IMA Master", "built": built, "iter": ITER,
           "salt": base64.b64encode(salt).decode(), "iv": base64.b64encode(iv).decode(), "ct": base64.b64encode(ct).decode()}
tpl = open(TPL, encoding='utf-8').read()
ph = '<script type="application/json" id="embedded-enc"></script>'
if ph not in tpl: sys.exit('실패: 템플릿에 암호화 데이터 자리(embedded-enc)가 없습니다.')
out = tpl.replace(ph, '<script type="application/json" id="embedded-enc">' + json.dumps(payload) + '</script>', 1)
out = out.replace('<head>', '<head>\n<meta name="robots" content="noindex,nofollow">', 1)
os.makedirs(OUTDIR, exist_ok=True)
open(os.path.join(OUTDIR, 'index.html'), 'w', encoding='utf-8').write(out)
open(os.path.join(OUTDIR, 'hash.txt'), 'w').write(digest)
open(os.path.join(OUTDIR, 'robots.txt'), 'w').write('User-agent: *\nDisallow: /\n')
open(os.environ.get('GITHUB_OUTPUT', os.devnull), 'a').write(f'hash={digest}\n')
print(f"현황판 생성: 시트 {len(found)}개, 데이터 {len(data)/1e6:.2f}MB(암호화), index.html {os.path.getsize(os.path.join(OUTDIR, 'index.html'))/1e6:.2f}MB")
