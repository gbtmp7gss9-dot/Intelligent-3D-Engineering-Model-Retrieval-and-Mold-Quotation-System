"""
模具报价检索系统 - 读取单个Excel汇总表，提供筛选搜索功能
"""
import os
import re
import sys
import sqlite3
import json
import zipfile
import shutil
import xml.etree.ElementTree as ET
from datetime import datetime
from flask import Flask, render_template, request, jsonify, send_file, send_from_directory, session, redirect, url_for
from functools import wraps
import pandas as pd
from io import BytesIO
from werkzeug.utils import secure_filename

# ============ PyInstaller 路径处理 ============
def _get_base_dir():
    """获取应用基础目录（兼容开发环境和PyInstaller打包）"""
    if getattr(sys, 'frozen', False):
        # PyInstaller 打包后，可写数据放在 exe 所在目录
        return os.path.dirname(sys.executable)
    else:
        return os.path.dirname(os.path.abspath(__file__))

def _get_resource_dir():
    """获取只读资源目录（templates/static/Excel等）"""
    if getattr(sys, 'frozen', False):
        # PyInstaller 打包后，资源在 _MEIPASS 临时目录
        return sys._MEIPASS
    else:
        return os.path.dirname(os.path.abspath(__file__))

# ============ Flask 应用 ============
_RESOURCE_DIR = _get_resource_dir()
_BASE_DIR = _get_base_dir()

# 静态文件目录：优先使用可写目录（exe同级），确保提取的Excel图片可被Flask服务
_STATIC_DIR = os.path.join(_BASE_DIR, 'static')
_RESOURCE_STATIC_DIR = os.path.join(_RESOURCE_DIR, 'static')
if not os.path.exists(_STATIC_DIR) and os.path.exists(_RESOURCE_STATIC_DIR):
    # 首次运行：从打包资源中复制 static 目录到可写位置
    shutil.copytree(_RESOURCE_STATIC_DIR, _STATIC_DIR, dirs_exist_ok=True)
elif not os.path.exists(_STATIC_DIR):
    os.makedirs(_STATIC_DIR, exist_ok=True)

app = Flask(__name__,
            template_folder=os.path.join(_RESOURCE_DIR, 'templates'),
            static_folder=_STATIC_DIR)
app.secret_key = 'mold_quotation_secret_2026'

# ============ 配置 ============
BASE_DIR = _BASE_DIR               # 可写文件目录（exe同级）
RESOURCE_DIR = _RESOURCE_DIR        # 只读资源目录（打包内）

DB_PATH = os.path.join(BASE_DIR, 'quotation.db')
IMAGE_CACHE_FILE = os.path.join(BASE_DIR, 'image_cache.json')
DATA_DIR = os.path.join(BASE_DIR, 'DATA')

# 【核心配置】要读取的Excel汇总文件
# 优先使用 exe 同目录下的 Excel（用户可替换），否则用打包内置的
_EXCEL_USER_PATH = os.path.join(BASE_DIR, '汇总表', '2026年研发模具报价汇总表.xlsx')
_EXCEL_BUNDLED_PATH = os.path.join(RESOURCE_DIR, '汇总表', '2026年研发模具报价汇总表.xlsx')
EXCEL_FILE = _EXCEL_USER_PATH if os.path.exists(_EXCEL_USER_PATH) else _EXCEL_BUNDLED_PATH
EXCEL_SHEET = '2026报价信息表'
EXCEL_HEADER_ROW = 0      # 表头行(0-based)，第1行=0

UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
AUTOQUOTE_MODEL_FOLDER = os.path.join(BASE_DIR, 'uploads', 'models')
AUTOQUOTE_DFM_FOLDER = os.path.join(BASE_DIR, 'uploads', 'dfm')

# 用户账号Excel文件
_USERS_EXCEL_USER_PATH = os.path.join(BASE_DIR, 'users.xlsx')
_USERS_EXCEL_BUNDLED_PATH = os.path.join(RESOURCE_DIR, 'users.xlsx')
USERS_EXCEL = _USERS_EXCEL_USER_PATH if os.path.exists(_USERS_EXCEL_USER_PATH) else _USERS_EXCEL_BUNDLED_PATH

TABLE_NAME = 'quotations'

# 图片扩展名
IMAGE_EXTS = {'.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp'}

# 全局图片索引 {mold_no_or_row: [image_path, ...]}
_image_index = {}
# Excel嵌入图片映射 {row_number: [local_image_urls]}
_excel_image_map = {}
EXCEL_IMAGE_DIR = os.path.join(BASE_DIR, 'static', 'excel_images')

# ============ 图片索引 ============
def build_image_index(force=False):
    """扫描DATA目录，建立模具号到图片路径的映射"""
    global _image_index
    import json
    
    # 尝试从缓存加载
    if not force and os.path.exists(IMAGE_CACHE_FILE):
        try:
            with open(IMAGE_CACHE_FILE, 'r', encoding='utf-8') as f:
                cached = json.load(f)
                # 验证缓存中的文件是否存在
                valid = {}
                for mold, paths in cached.items():
                    valid_paths = [p for p in paths if os.path.exists(p)]
                    if valid_paths:
                        valid[mold] = valid_paths
                if valid:
                    _image_index = valid
                    print(f"  [图片] 从缓存加载，{len(valid)} 个模具有图片")
                    return len(valid)
        except:
            pass
    
    if not os.path.exists(DATA_DIR):
        return 0
    
    _image_index = {}
    
    # 递归扫描所有图片
    for root, dirs, files in os.walk(DATA_DIR):
        for fname in files:
            ext = os.path.splitext(fname)[1].lower()
            if ext not in IMAGE_EXTS:
                continue
            
            full_path = os.path.join(root, fname)
            # 尝试从路径中提取模具号 (如 JY5646-1, JY4471-A 等)
            # 模具号格式: JY开头 + 数字 + 可能的后缀
            mold_patterns = []
            
            # 从文件名提取
            fname_noext = os.path.splitext(fname)[0]
            mold_patterns.append(fname_noext)
            
            # 从父目录名提取（目录名通常包含模具号）
            parent_dir = os.path.basename(root)
            mold_patterns.append(parent_dir)
            
            # 从完整路径中匹配 JYxxxx 模式
            path_text = root + ' ' + fname
            jy_matches = re.findall(r'JY\d{2,6}[\s\-_]?[A-Za-z0-9\-]*', path_text, re.IGNORECASE)
            for m in jy_matches:
                clean = re.sub(r'[\s_]', '-', m.strip())
                mold_patterns.append(clean)
            
            # 也匹配其他模具号格式
            other_matches = re.findall(r'[A-Z]\d{3,6}[\-]?[A-Za-z0-9]*', path_text)
            for m in other_matches:
                if m not in mold_patterns:
                    mold_patterns.append(m)
            
            # 去重并建立映射
            for pattern in set(mold_patterns):
                pattern = pattern.strip().upper()
                if len(pattern) < 4:
                    continue
                if pattern not in _image_index:
                    _image_index[pattern] = []
                if full_path not in _image_index[pattern]:
                    _image_index[pattern].append(full_path)
    
    # 保存缓存
    try:
        with open(IMAGE_CACHE_FILE, 'w', encoding='utf-8') as f:
            json.dump(_image_index, f, ensure_ascii=False)
    except:
        pass
    
    print(f"  [图片] 扫描完成，{len(_image_index)} 个模具号有图片")
    return len(_image_index)

def get_images_for_mold(mold_no):
    """根据模具号获取图片路径列表"""
    if not mold_no:
        return []
    global _image_index
    
    # 精确匹配
    key = str(mold_no).strip().upper()
    if key in _image_index:
        return _image_index[key]
    
    # 模糊匹配：模具号可能包含在 key 中或反之
    results = []
    for k, v in _image_index.items():
        if key in k or k in key:
            results.extend(v)
    
    return list(set(results))[:5]  # 最多5张

def get_image_urls_for_mold(mold_no):
    """返回图片的URL路径列表"""
    paths = get_images_for_mold(mold_no)
    urls = []
    for p in paths:
        if p.startswith('/static/'):
            urls.append(p)
        else:
            rel = os.path.relpath(p, DATA_DIR)
            urls.append(f'/image/{rel.replace(os.sep, "/")}')
    return urls

def extract_excel_images(filepath, sheet_name):
    """从Excel中提取嵌入图片(DISPIMG)，建立行号→图片URL映射"""
    global _excel_image_map
    _excel_image_map = {}
    
    if not os.path.exists(filepath):
        return 0
    
    try:
        if os.path.exists(EXCEL_IMAGE_DIR):
            # 逐文件删除，跳过被锁定的文件，避免 WinError 1450
            for fname in os.listdir(EXCEL_IMAGE_DIR):
                fpath = os.path.join(EXCEL_IMAGE_DIR, fname)
                try:
                    if os.path.isfile(fpath) or os.path.islink(fpath):
                        os.unlink(fpath)
                    elif os.path.isdir(fpath):
                        shutil.rmtree(fpath, ignore_errors=True)
                except OSError:
                    pass  # 文件被占用，跳过
        os.makedirs(EXCEL_IMAGE_DIR, exist_ok=True)
        
        zf = zipfile.ZipFile(filepath, 'r')
        
        # 1. 用正则解析 cellimages.xml 获取 (image_id, rId, y_offset)
        img_info = []  # [(name_id, rid, y_off)]
        ci_path = 'xl/cellimages.xml'
        if ci_path in zf.namelist():
            ci_xml = zf.read(ci_path).decode('utf-8', errors='ignore')
            
            # 每个 cellImage 块
            blocks = re.split(r'<etc:cellImage[>\s]', ci_xml)[1:]
            for block in blocks:
                name_m = re.search(r'name="(ID_[A-F0-9]+)"', block)
                embed_m = re.search(r'embed="(rId\d+)"', block)
                y_m = re.search(r'<a:off[^>]*y="(\d+)"', block)
                
                if name_m and embed_m:
                    y_off = int(y_m.group(1)) if y_m else 0
                    img_info.append((name_m.group(1), embed_m.group(1), y_off))
        
        # 2. 用正则解析 cellimages.xml.rels 获取 rId→image文件
        rid_to_file = {}
        rels_path = 'xl/_rels/cellimages.xml.rels'
        if rels_path in zf.namelist():
            rels_xml = zf.read(rels_path).decode('utf-8', errors='ignore')
            for m in re.finditer(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels_xml):
                rid_to_file[m.group(1)] = m.group(2)
        
        # 3. 构建 image_id → 文件URL 映射
        img_id_to_url = {}
        extracted = set()
        for name_id, rid, y_off in img_info:
            if rid not in rid_to_file:
                continue
            target = rid_to_file[rid]
            img_name = os.path.basename(target)
            img_path_in_zip = 'xl/media/' + img_name
            
            if img_path_in_zip not in zf.namelist():
                continue
            
            # 提取图片
            if img_name not in extracted:
                cache_path = os.path.join(EXCEL_IMAGE_DIR, img_name)
                with zf.open(img_path_in_zip) as src:
                    with open(cache_path, 'wb') as dst:
                        dst.write(src.read())
                extracted.add(img_name)
            
            url = f'/static/excel_images/{img_name}'
            img_id_to_url[name_id] = url
        
        zf.close()
        
        # 4. 读取Excel数据，将DISPIMG公式映射到行号
        import openpyxl
        wb = openpyxl.load_workbook(filepath, data_only=False)
        ws = wb[sheet_name]
        
        # 找到包含DISPIMG的列
        header_row = EXCEL_HEADER_ROW + 1  # 1-based
        img_cols = []
        for col in range(1, ws.max_column + 1):
            for row in range(header_row, min(header_row + 3, ws.max_row + 1)):
                cell_val = str(ws.cell(row=row, column=col).value or '')
                if 'DISPIMG' in cell_val:
                    img_cols.append(col)
                    break
        
        # 建立行号映射
        row_images = {}
        for col in img_cols:
            for data_row in range(header_row + 1, ws.max_row + 1):
                cell_val = str(ws.cell(row=data_row, column=col).value or '')
                dispimg_ids = re.findall(r'ID_[A-F0-9]+', cell_val)
                for img_id in dispimg_ids:
                    if img_id in img_id_to_url:
                        row_idx = data_row - header_row - 1  # 0-based数据行
                        if row_idx not in row_images:
                            row_images[row_idx] = []
                        url = img_id_to_url[img_id]
                        if url not in row_images[row_idx]:
                            row_images[row_idx].append(url)
        
        wb.close()
        _excel_image_map = row_images
        total_imgs = sum(len(v) for v in row_images.values())
        print(f"  [图片] 从Excel提取了 {total_imgs} 张嵌入图片，覆盖 {len(row_images)} 行")
        return total_imgs
    except Exception as e:
        print(f"  [图片] 提取Excel图片失败: {e}")
        import traceback
        traceback.print_exc()
        return 0

def get_excel_images_for_row(row_num):
    """根据数据行号获取Excel嵌入图片URL"""
    if not _excel_image_map:
        return []
    # row_num 是数据行(从0开始), 加上表头行偏移
    for offset in [0, 1, 2, -1, -2]:
        key = row_num + offset
        if key in _excel_image_map:
            return _excel_image_map[key]
    return []

# ============ 数据库 ============
def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    return conn

def init_db():
    conn = get_db()
    conn.execute(f'''
        CREATE TABLE IF NOT EXISTS {TABLE_NAME} (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            _row_num INTEGER
        )
    ''')
    conn.execute('''
        CREATE TABLE IF NOT EXISTS table_meta (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            column_name TEXT UNIQUE,
            column_order INTEGER
        )
    ''')
    conn.commit()
    conn.close()

def get_all_columns():
    conn = get_db()
    cols = [r[0] for r in conn.execute(
        "SELECT column_name FROM table_meta ORDER BY column_order"
    ).fetchall()]
    conn.close()
    return cols

def sanitize_col(name):
    if name is None or (isinstance(name, float) and pd.isna(name)):
        return None
    s = str(name).strip()
    if not s or s.lower().startswith('unnamed'):
        return None
    s = re.sub(r'[\n\r\t]+', '', s)
    s = re.sub(r'[.\s]+', '_', s)
    s = re.sub(r'[^\w\u4e00-\u9fff]', '', s)
    if not s or s[0].isdigit():
        s = 'col_' + s
    return s[:80]

def load_excel_to_db(filepath=None, sheet=None):
    if filepath is None:
        filepath = EXCEL_FILE
    if sheet is None:
        sheet = EXCEL_SHEET

    if not os.path.exists(filepath):
        return False, f"文件不存在: {filepath}"

    try:
        df = pd.read_excel(filepath, sheet_name=sheet, header=EXCEL_HEADER_ROW)
        if df.empty:
            return False, "Excel为空"

        clean_cols = []
        for c in df.columns:
            safe = sanitize_col(c)
            clean_cols.append(safe if safe else f'col_{len(clean_cols)}')
        df.columns = clean_cols
        df = df.dropna(how='all')

        conn = get_db()
        cur = conn.cursor()
        cur.execute(f"DELETE FROM {TABLE_NAME}")
        cur.execute("DELETE FROM table_meta")

        existing = set()
        for c in clean_cols:
            if c not in existing:
                try:
                    cur.execute(f"ALTER TABLE {TABLE_NAME} ADD COLUMN \"{c}\" TEXT")
                except:
                    pass
                existing.add(c)

        for i, c in enumerate(clean_cols):
            cur.execute("INSERT OR REPLACE INTO table_meta (column_name, column_order) VALUES (?, ?)", (c, i))

        for idx, (_, row) in enumerate(df.iterrows()):
            cols = ['_row_num'] + clean_cols
            vals = [idx + 1]
            for c in clean_cols:
                v = row.get(c)
                vals.append(None if pd.isna(v) else str(v))
            ph = ','.join(['?' for _ in cols])
            cn = ','.join([f'"{c}"' for c in cols])
            cur.execute(f"INSERT INTO {TABLE_NAME} ({cn}) VALUES ({ph})", vals)

        conn.commit()
        count = len(df)
        conn.close()
        return True, f"成功加载 {os.path.basename(filepath)}，{count}条记录，{len(clean_cols)}列"
    except Exception as e:
        return False, f"加载失败: {str(e)}"

# ============ 用户认证 ============

def load_users_from_excel():
    """从Excel文件读取用户账号密码"""
    users = {}
    if not os.path.exists(USERS_EXCEL):
        # 默认内置测试账号
        users['123'] = '123'
        return users
    try:
        df = pd.read_excel(USERS_EXCEL)
        # 兼容多种列名
        user_col = None
        pass_col = None
        for c in df.columns:
            cl = str(c).lower().strip()
            if 'user' in cl or '账号' in cl or 'username' in cl:
                user_col = c
            if 'pass' in cl or '密码' in cl or 'password' in cl:
                pass_col = c
        if user_col is None or pass_col is None:
            # 取前两列
            cols = list(df.columns)
            if len(cols) >= 2:
                user_col, pass_col = cols[0], cols[1]
            else:
                users['123'] = '123'
                return users
        for _, row in df.iterrows():
            u = str(row[user_col]).strip()
            p = str(row[pass_col]).strip()
            if u and u != 'nan':
                users[u] = p
    except Exception as e:
        print(f"  加载用户表失败: {e}，使用默认账号")
        users['123'] = '123'
    return users

def verify_user(username, password):
    """验证用户名密码"""
    users = load_users_from_excel()
    if username in users:
        return users[username] == password
    return False

def login_required(f):
    """登录验证装饰器 - 未登录时携带当前页面地址，登录后自动回调"""
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('logged_in'):
            next_url = request.full_path
            if next_url:
                return redirect(url_for('login_page', next=next_url))
            return redirect(url_for('login_page'))
        return f(*args, **kwargs)
    return decorated

# ============ 页面路由 ============
@app.route('/login')
def login_page():
    """登录页面 - 支持 next 参数，登录后自动跳回目标页"""
    if session.get('logged_in'):
        next_url = request.args.get('next', '')
        if next_url:
            return redirect(next_url)
        return redirect(url_for('home'))
    next_url = request.args.get('next', '')
    return render_template('login.html', next_url=next_url)

@app.route('/api/login', methods=['POST'])
def api_login():
    """登录API - 支持回调地址"""
    data = request.get_json() or {}
    username = data.get('username', '').strip()
    password = data.get('password', '')
    next_url = data.get('next', '/')
    
    if not username or not password:
        return jsonify({'success': False, 'message': '请输入账号和密码'})
    
    if verify_user(username, password):
        session['logged_in'] = True
        session['username'] = username
        session.permanent = True
        return jsonify({'success': True, 'redirect': next_url, 'message': '登录成功'})
    else:
        return jsonify({'success': False, 'message': '账号或密码错误，请重试'})

@app.route('/api/logout', methods=['POST'])
def api_logout():
    """登出"""
    session.clear()
    return jsonify({'success': True, 'redirect': '/login'})

@app.route('/logout')
def logout():
    """登出页面跳转"""
    session.clear()
    return redirect(url_for('login_page'))

@app.route('/')
@login_required
def home():
    """首页 - 导航入口"""
    return render_template('home.html', username=session.get('username', ''))

@app.route('/search')
@login_required
def search_page():
    """常规检索页面（原首页功能）"""
    columns = get_all_columns()
    return render_template('index.html', columns=columns, username=session.get('username', ''))

@app.route('/similarity')
@login_required
def similarity_page():
    """相似度检索页面（占位）"""
    return render_template('similarity.html', username=session.get('username', ''))

@app.route('/autoquote')
@login_required
def autoquote_page():
    """分析模型自动报价页面"""
    return render_template('autoquote.html', username=session.get('username', ''))

# ============ API ============

@app.route('/api/status')
@login_required
def status():
    conn = get_db()
    try:
        total = conn.execute(f"SELECT COUNT(*) FROM {TABLE_NAME}").fetchone()[0]
    except:
        total = 0
    cols = get_all_columns()
    conn.close()
    return jsonify({
        'total': total,
        'columns': cols,
        'source': os.path.basename(EXCEL_FILE)
    })

@app.route('/api/search', methods=['POST'])
@login_required
def search():
    data = request.get_json() or {}
    keyword = data.get('keyword', '').strip()
    filters = data.get('filters', {})
    page = max(1, data.get('page', 1))
    per_page = data.get('per_page', 20)

    conn = get_db()
    cur = conn.cursor()
    all_cols = get_all_columns()

    where = []
    params = []

    if keyword:
        key_cols = [c for c in all_cols if any(
            k in c for k in ['模具','项目','编号','客户','产品','报价','日期','名称','材料','材质','备注','描述','流道','穴数','尺寸']
        )]
        if not key_cols:
            key_cols = all_cols[:15]
        kw = [f'"{c}" LIKE ?' for c in key_cols if c]
        if kw:
            where.append(f"({' OR '.join(kw)})")
            params.extend([f'%{keyword}%'] * len(kw))

    for col, val in filters.items():
        if not val or col not in all_cols:
            continue
        vals = [v.strip() for v in val.split(',') if v.strip()]
        if len(vals) == 1:
            where.append(f'"{col}" LIKE ?')
            params.append(f'%{vals[0]}%')
        elif len(vals) > 1:
            where.append(f"({' OR '.join([f'\"{col}\" LIKE ?' for _ in vals])})")
            params.extend([f'%{v}%' for v in vals])

    where_sql = ' AND '.join(where) if where else '1=1'

    cur.execute(f"SELECT COUNT(*) FROM {TABLE_NAME} WHERE {where_sql}", params)
    total = cur.fetchone()[0]

    offset = (page - 1) * per_page
    cols = ['id', '_row_num'] + all_cols
    col_str = ','.join([f'"{c}"' for c in cols])
    sql = f"SELECT {col_str} FROM {TABLE_NAME} WHERE {where_sql} ORDER BY _row_num LIMIT ? OFFSET ?"
    cur.execute(sql, params + [per_page, offset])

    rows = []
    for row in cur.fetchall():
        d = {}
        for i, c in enumerate(cols):
            d[c] = row[i]
        rows.append(d)

    # 统计所有匹配记录的OA价格总和（不只是当前页）
    try:
        price_col = 'OA价格' if 'OA价格' in all_cols else ('OA_price' if 'OA_price' in all_cols else None)
        if price_col:
            cur.execute(
                f'SELECT SUM(CAST("{price_col}" AS REAL)), COUNT("{price_col}") FROM {TABLE_NAME} WHERE {where_sql} AND "{price_col}" IS NOT NULL AND "{price_col}" != ""',
                params
            )
            srow = cur.fetchone()
            price_sum = round(srow[0], 2) if srow and srow[0] else 0
            price_count = srow[1] if srow and srow[1] else 0
        else:
            price_sum, price_count = 0, 0
    except:
        price_sum, price_count = 0, 0

    conn.close()
    
    # 为每条记录附加图片URL（文件系统图片 + Excel嵌入图片）
    for row in rows:
        row_num = int(row.get('_row_num', 0)) - 1  # 转0-based
        mold = row.get('模具号') or row.get('模具编号') or ''
        file_imgs = get_image_urls_for_mold(mold)
        excel_imgs = get_excel_images_for_row(row_num)
        all_imgs = file_imgs + [im for im in excel_imgs if im not in file_imgs]
        row['_images'] = all_imgs[:5]
    
    return jsonify({
        'success': True,
        'data': rows,
        'total': total,
        'page': page,
        'total_pages': max(1, (total + per_page - 1) // per_page),
        'stats': {
            'price_sum': price_sum,
            'price_avg': round(price_sum / price_count, 2) if price_count else 0
        },
        'all_columns': all_cols
    })

@app.route('/api/autocomplete', methods=['GET'])
@login_required
def autocomplete():
    term = request.args.get('term', '').strip()
    column = request.args.get('column', '').strip()
    if not term or len(term) < 1:
        return jsonify([])
    conn = get_db()
    cur = conn.cursor()
    all_cols = get_all_columns()
    results = []
    search_cols = [column] if column and column in all_cols else all_cols[:10]
    for c in search_cols:
        if not c:
            continue
        try:
            cur.execute(
                f'SELECT DISTINCT "{c}" FROM {TABLE_NAME} WHERE "{c}" LIKE ? AND "{c}" IS NOT NULL AND "{c}" != "" LIMIT 10',
                (f'%{term}%',)
            )
            for r in cur.fetchall():
                if r[0] not in results:
                    results.append(r[0])
                if len(results) >= 20:
                    break
        except:
            continue
        if len(results) >= 20:
            break
    conn.close()
    return jsonify(results[:20])

@app.route('/api/column_values', methods=['GET'])
@login_required
def column_values():
    column = request.args.get('column', '').strip()
    search = request.args.get('search', '').strip()
    conn = get_db()
    cur = conn.cursor()
    all_cols = get_all_columns()
    if column not in all_cols:
        conn.close()
        return jsonify([])
    try:
        if search:
            cur.execute(
                f'SELECT DISTINCT "{column}" FROM {TABLE_NAME} WHERE "{column}" LIKE ? AND "{column}" IS NOT NULL AND "{column}" != "" LIMIT 100',
                (f'%{search}%',)
            )
        else:
            cur.execute(
                f'SELECT DISTINCT "{column}" FROM {TABLE_NAME} WHERE "{column}" IS NOT NULL AND "{column}" != "" LIMIT 100'
            )
        vals = [r[0] for r in cur.fetchall()]
    except:
        vals = []
    conn.close()
    return jsonify(vals)

@app.route('/api/export', methods=['POST'])
@login_required
def export():
    data = request.get_json() or {}
    keyword = data.get('keyword', '').strip()
    filters = data.get('filters', {})

    conn = get_db()
    all_cols = get_all_columns()
    where = []
    params = []

    if keyword:
        key_cols = [c for c in all_cols if any(
            k in c for k in ['模具','项目','编号','客户','产品','报价','日期','名称','材料','材质','备注','描述']
        )]
        if not key_cols:
            key_cols = all_cols[:15]
        kw = [f'"{c}" LIKE ?' for c in key_cols if c]
        if kw:
            where.append(f"({' OR '.join(kw)})")
            params.extend([f'%{keyword}%'] * len(kw))

    for col, val in filters.items():
        if not val or col not in all_cols:
            continue
        vals = [v.strip() for v in val.split(',') if v.strip()]
        if len(vals) == 1:
            where.append(f'"{col}" LIKE ?')
            params.append(f'%{vals[0]}%')
        elif len(vals) > 1:
            where.append(f"({' OR '.join([f'\"{col}\" LIKE ?' for _ in vals])})")
            params.extend([f'%{v}%' for v in vals])

    where_sql = ' AND '.join(where) if where else '1=1'
    cols = ['_row_num'] + all_cols
    col_str = ','.join([f'"{c}"' for c in cols])
    sql = f"SELECT {col_str} FROM {TABLE_NAME} WHERE {where_sql} ORDER BY _row_num"

    df = pd.read_sql_query(sql, conn, params=params)
    conn.close()
    df.columns = ['行号'] + all_cols

    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as w:
        df.to_excel(w, index=False, sheet_name='检索结果')
    output.seek(0)
    return send_file(
        BytesIO(output.getvalue()),
        download_name=f'报价检索_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx',
        as_attachment=True
    )

@app.route('/api/reload', methods=['POST'])
@login_required
def reload_excel():
    data = request.get_json() or {}
    filepath = data.get('filepath', EXCEL_FILE)
    sheet = data.get('sheet', EXCEL_SHEET)
    ok, msg = load_excel_to_db(filepath, sheet)
    if ok:
        extract_excel_images(filepath, sheet)
    return jsonify({'success': ok, 'message': msg})

@app.route('/api/import_excel', methods=['POST'])
@login_required
def import_excel():
    """上传Excel文件并导入"""
    if 'file' not in request.files:
        return jsonify({'success': False, 'message': '未选择文件'})
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'success': False, 'message': '文件名为空'})
    
    ext = os.path.splitext(file.filename)[1].lower()
    if ext not in ('.xlsx', '.xls'):
        return jsonify({'success': False, 'message': '仅支持 .xlsx / .xls 格式'})
    
    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    save_path = os.path.join(UPLOAD_FOLDER, secure_filename(file.filename))
    file.save(save_path)
    
    # 自动检测sheet和表头
    try:
        xl = pd.ExcelFile(save_path)
        sheets = xl.sheet_names
        # 选择第一个非空sheet
        sheet = sheets[0]
        for s in sheets:
            if any(k in s for k in ['报价', '信息', '汇总', '数据']):
                sheet = s
                break
        
        # 检测表头行
        df_test = pd.read_excel(save_path, sheet_name=sheet, header=None, nrows=5)
        header_row = 0
        for i in range(min(5, len(df_test))):
            row_vals = [str(v)[:20] for v in df_test.iloc[i] if pd.notna(v)]
            if any(k in str(v) for v in row_vals for k in ['日期', '客户', '产品', '模具', '项目', '报价']):
                header_row = i
                break
        
        global EXCEL_FILE, EXCEL_SHEET, EXCEL_HEADER_ROW
        EXCEL_FILE = save_path
        EXCEL_SHEET = sheet
        EXCEL_HEADER_ROW = header_row
        
        ok, msg = load_excel_to_db(save_path, sheet)
        if ok:
            extract_excel_images(save_path, sheet)
        
        return jsonify({
            'success': ok,
            'message': msg + f' (Sheet: {sheet}, 表头行: {header_row+1})',
            'source': os.path.basename(save_path)
        })
    except Exception as e:
        return jsonify({'success': False, 'message': f'导入失败: {str(e)}'})

@app.route('/image/<path:subpath>')
@login_required
def serve_image(subpath):
    """提供图片文件访问"""
    return send_from_directory(DATA_DIR, subpath)

@app.route('/api/images/<mold_no>')
@login_required
def get_mold_images(mold_no):
    """获取指定模具号的图片URL"""
    urls = get_image_urls_for_mold(mold_no)
    return jsonify({'images': urls})

# ============ 表格总览页面 ============
@app.route('/detail')
@login_required
def detail_page():
    """独立详情页 - 外部程序通过 /detail?project_no=XXX 直达个体数据信息"""
    project_no = request.args.get('project_no', '').strip()
    return render_template('detail.html', project_no=project_no)

@app.route('/api/item')
@login_required
def api_item():
    """根据项目编号/模具号获取单条记录完整详情（供外部程序调用）"""
    project_no = request.args.get('project_no', '').strip()
    if not project_no:
        return jsonify({'success': False, 'message': '请提供 project_no 参数'})
    
    conn = get_db()
    cur = conn.cursor()
    all_cols = get_all_columns()
    
    # 在多个可能的项目编号列中搜索
    search_cols = []
    for c in all_cols:
        if any(k in c for k in ['项目号', '项目编号', '模具号', '模具编号', '研发号']):
            search_cols.append(c)
    if not search_cols:
        search_cols = all_cols[:5]
    
    where_parts = [f'"{c}" = ?' for c in search_cols]
    where_sql = ' OR '.join(where_parts)
    params = [project_no] * len(search_cols)
    
    cols = ['id', '_row_num'] + all_cols
    col_str = ','.join([f'"{c}"' for c in cols])
    sql = f"SELECT {col_str} FROM {TABLE_NAME} WHERE {where_sql} LIMIT 1"
    cur.execute(sql, params)
    row = cur.fetchone()
    conn.close()
    
    if not row:
        return jsonify({'success': False, 'message': f'未找到项目编号为 "{project_no}" 的记录'})
    
    d = {}
    for i, c in enumerate(cols):
        d[c] = row[i]
    
    # 附加图片
    row_num = int(d.get('_row_num', 0)) - 1
    mold = d.get('模具号') or d.get('模具编号') or project_no
    file_imgs = get_image_urls_for_mold(mold)
    excel_imgs = get_excel_images_for_row(row_num)
    all_imgs = file_imgs + [im for im in excel_imgs if im not in file_imgs]
    d['_images'] = all_imgs[:20]
    
    return jsonify({'success': True, 'data': d, 'all_columns': all_cols})

@app.route('/table')
@login_required
def table_view():
    """独立的数据表格总览页面"""
    columns = get_all_columns()
    conn = get_db()
    total = conn.execute(f"SELECT COUNT(*) FROM {TABLE_NAME}").fetchone()[0]
    conn.close()
    return render_template('table.html', columns=columns, total=total)

@app.route('/api/table_data')
@login_required
def table_data():
    """获取全部数据供表格页面使用"""
    page = request.args.get('page', 1, type=int)
    per_page = request.args.get('per_page', 50, type=int)
    keyword = request.args.get('keyword', '').strip()
    
    conn = get_db()
    cur = conn.cursor()
    all_cols = get_all_columns()
    
    where = '1=1'
    params = []
    if keyword:
        key_cols = [c for c in all_cols if any(
            k in c for k in ['模具','项目','编号','客户','产品','报价','日期','名称','材料','材质','备注','描述','流道','穴数','尺寸']
        )]
        if not key_cols:
            key_cols = all_cols[:15]
        kw = [f'"{c}" LIKE ?' for c in key_cols if c]
        if kw:
            where = f"({' OR '.join(kw)})"
            params.extend([f'%{keyword}%'] * len(kw))
    
    cur.execute(f"SELECT COUNT(*) FROM {TABLE_NAME} WHERE {where}", params)
    total = cur.fetchone()[0]
    
    offset = (page - 1) * per_page
    cols = ['id', '_row_num'] + all_cols
    col_str = ','.join([f'"{c}"' for c in cols])
    sql = f"SELECT {col_str} FROM {TABLE_NAME} WHERE {where} ORDER BY _row_num LIMIT ? OFFSET ?"
    cur.execute(sql, params + [per_page, offset])
    
    rows = []
    for row in cur.fetchall():
        d = {}
        for i, c in enumerate(cols):
            d[c] = row[i]
        rows.append(d)
    
    conn.close()
    
    # 附加图片
    for row in rows:
        row_num = int(row.get('_row_num', 0)) - 1
        mold = row.get('模具号') or row.get('模具编号') or ''
        file_imgs = get_image_urls_for_mold(mold)
        excel_imgs = get_excel_images_for_row(row_num)
        all_imgs = file_imgs + [im for im in excel_imgs if im not in file_imgs]
        row['_images'] = all_imgs[:5]
    
    return jsonify({
        'data': rows,
        'total': total,
        'page': page,
        'total_pages': max(1, (total + per_page - 1) // per_page),
        'all_columns': all_cols
    })

# ============ 分析模型自动报价 API ============

@app.route('/api/autoquote/upload_model', methods=['POST'])
@login_required
def upload_model():
    """上传模型文件（STP/STEP/STL）"""
    if 'file' not in request.files:
        return jsonify({'success': False, 'message': '未选择文件'})

    file = request.files['file']
    if file.filename == '':
        return jsonify({'success': False, 'message': '文件名为空'})

    ext = os.path.splitext(file.filename)[1].lower()
    if ext not in ('.stp', '.step', '.stl'):
        return jsonify({'success': False, 'message': '仅支持 STP / STEP / STL 格式'})

    os.makedirs(AUTOQUOTE_MODEL_FOLDER, exist_ok=True)
    save_path = os.path.join(AUTOQUOTE_MODEL_FOLDER, secure_filename(file.filename))
    file.save(save_path)

    file_size = os.path.getsize(save_path)
    return jsonify({
        'success': True,
        'message': f'模型文件上传成功',
        'filename': file.filename,
        'size': file_size,
        'path': save_path
    })

@app.route('/api/autoquote/upload_dfm', methods=['POST'])
@login_required
def upload_dfm():
    """上传DFM报告文件（PPT/PPTX）"""
    if 'file' not in request.files:
        return jsonify({'success': False, 'message': '未选择文件'})

    file = request.files['file']
    if file.filename == '':
        return jsonify({'success': False, 'message': '文件名为空'})

    ext = os.path.splitext(file.filename)[1].lower()
    if ext not in ('.ppt', '.pptx'):
        return jsonify({'success': False, 'message': '仅支持 PPT / PPTX 格式'})

    os.makedirs(AUTOQUOTE_DFM_FOLDER, exist_ok=True)
    save_path = os.path.join(AUTOQUOTE_DFM_FOLDER, secure_filename(file.filename))
    file.save(save_path)

    file_size = os.path.getsize(save_path)
    return jsonify({
        'success': True,
        'message': f'DFM报告上传成功',
        'filename': file.filename,
        'size': file_size,
        'path': save_path
    })

@app.route('/api/autoquote/analyze', methods=['POST'])
@login_required
def autoquote_analyze():
    """触发报价分析（占位接口，后续接入解析算法）"""
    data = request.get_json() or {}
    model_filename = data.get('model_filename', '')
    dfm_filename = data.get('dfm_filename', '')

    # TODO: 后续在此接入模型解析、DFM提取、报价计算等算法

    return jsonify({
        'success': True,
        'message': '分析完成（占位结果）',
        'model_file': model_filename,
        'dfm_file': dfm_filename,
        'parameters': {},
        'quote': None
    })

# ============ 启动 ============
if __name__ == '__main__':
    # 首次运行：如果exe目录下没有Excel，从打包资源中复制过去
    if not os.path.exists(_EXCEL_USER_PATH) and os.path.exists(_EXCEL_BUNDLED_PATH):
        os.makedirs(os.path.dirname(_EXCEL_USER_PATH), exist_ok=True)
        shutil.copy2(_EXCEL_BUNDLED_PATH, _EXCEL_USER_PATH)
        EXCEL_FILE = _EXCEL_USER_PATH
        print(f"  已复制Excel到: {_EXCEL_USER_PATH}")
    
    # 确保上传和图片缓存目录存在
    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    os.makedirs(AUTOQUOTE_MODEL_FOLDER, exist_ok=True)
    os.makedirs(AUTOQUOTE_DFM_FOLDER, exist_ok=True)
    os.makedirs(EXCEL_IMAGE_DIR, exist_ok=True)
    
    # 首次运行：如果exe目录下没有users.xlsx，从打包资源中复制过去
    if not os.path.exists(_USERS_EXCEL_USER_PATH) and os.path.exists(_USERS_EXCEL_BUNDLED_PATH):
        shutil.copy2(_USERS_EXCEL_BUNDLED_PATH, _USERS_EXCEL_USER_PATH)
        USERS_EXCEL = _USERS_EXCEL_USER_PATH
        print(f"  已复制用户表到: {_USERS_EXCEL_USER_PATH}")
    
    init_db()
    print("=" * 55)
    print("  模具报价检索系统")
    print("=" * 55)
    print(f"  数据源: {os.path.basename(EXCEL_FILE)}")
    print(f"  工作表: {EXCEL_SHEET}")
    print(f"  地址: http://127.0.0.1:4099")
    ok, msg = load_excel_to_db()
    print(f"  {msg}")
    extract_excel_images(EXCEL_FILE, EXCEL_SHEET)
    build_image_index()
    print("=" * 55)
    app.run(debug=False, host='0.0.0.0', port=4099)
