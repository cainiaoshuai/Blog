from flask import Flask, render_template_string, request, redirect, url_for, session, flash, send_from_directory, jsonify
from datetime import datetime
from werkzeug.utils import secure_filename
import os
import hashlib
import markdown
import re
from functools import wraps
import html
import json

# 文件转换库导入
try:
    import mammoth  # Word 转 HTML
except ImportError:
    mammoth = None

try:
    import pdfplumber  # PDF 处理
except ImportError:
    pdfplumber = None

try:
    from pptx import Presentation  # PPT 处理
except ImportError:
    Presentation = None

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'dev-secret-key-change-in-production')

# 注册全局模板函数
app.jinja_env.globals.update(
    get_category_name=lambda category_id: next((c['name'] for c in categories if c['id'] == category_id), '未分类')
)

# 安全配置：Content-Security-Policy
@app.after_request
def set_security_headers(response):
    """设置安全响应头"""
    # Content-Security-Policy: 限制资源加载来源，防止XSS
    response.headers['Content-Security-Policy'] = (
        "default-src 'self'; "
        "script-src 'self' 'unsafe-inline' https://cdn.jsdelivr.net https://cdn.quilljs.com https://cdnjs.cloudflare.com https://unpkg.com; "
        "style-src 'self' 'unsafe-inline' https://cdn.jsdelivr.net https://cdn.quilljs.com https://cdnjs.cloudflare.com https://unpkg.com; "
        "img-src 'self' data: https:; "
        "font-src 'self' https://cdn.jsdelivr.net https://cdnjs.cloudflare.com; "
        "connect-src 'self' https://cdn.quilljs.com https://cdnjs.cloudflare.com;"
    )
    # X-Content-Type-Options: 防止MIME类型嗅探
    response.headers['X-Content-Type-Options'] = 'nosniff'
    # X-Frame-Options: 防止点击劫持
    response.headers['X-Frame-Options'] = 'SAMEORIGIN'
    # X-XSS-Protection: 启用浏览器XSS过滤器
    response.headers['X-XSS-Protection'] = '1; mode=block'
    return response

# 配置上传文件夹
UPLOAD_FOLDER = 'uploads'
ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif', 'webp'}
DOCUMENT_EXTENSIONS = {'doc', 'docx', 'pdf', 'ppt', 'pptx'}  # 文档文件扩展名
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 55 * 1024 * 1024  # 最大55MB，与文档上传50MB限制一致

# Session 安全配置
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', 'dev-secret-key-change-in-production')
app.config['SESSION_COOKIE_SECURE'] = False  # 生产环境应设为 True (HTTPS)
app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'
app.config['WTF_CSRF_ENABLED'] = True

# CSRF Token 生成
def generate_csrf_token():
    """生成 CSRF Token"""
    if 'csrf_token' not in session:
        import secrets
        session['csrf_token'] = secrets.token_hex(16)
    return session['csrf_token']

# 将 CSRF Token 添加到模板全局变量
app.jinja_env.globals['csrf_token'] = generate_csrf_token

# 验证 CSRF Token 的装饰器
def csrf_required(f):
    """CSRF 验证装饰器"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if request.method == 'POST':
            token = request.form.get('csrf_token') or request.headers.get('X-CSRFToken')
            if not token or token != session.get('csrf_token'):
                flash('CSRF 验证失败，请刷新页面重试', 'danger')
                return redirect(request.referrer or url_for('index'))
        return f(*args, **kwargs)
    return decorated_function

# 创建上传目录
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(os.path.join(UPLOAD_FOLDER, 'images'), exist_ok=True)
os.makedirs(os.path.join(UPLOAD_FOLDER, 'qrcode'), exist_ok=True)

# 数据持久化文件路径
DATA_FILE = 'blog_data.json'

# ==================== 数据持久化函数 ====================

def save_data():
    """保存所有数据到JSON文件"""
    data = {
        'admin_user': admin_user,
        'categories': categories,
        'posts': posts,
        'comments': comments,
        'tip_config': tip_config,
        'about_config': about_config,
        'last_save_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    }
    try:
        with open(DATA_FILE, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        print(f'✅ 数据已保存到 {DATA_FILE}')
    except Exception as e:
        print(f'❌ 数据保存失败: {e}')

def load_data():
    """从JSON文件加载数据"""
    global admin_user, categories, posts, comments, tip_config, about_config
    
    if not os.path.exists(DATA_FILE):
        print('📝 未找到数据文件，使用默认数据')
        return
    
    try:
        with open(DATA_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
        
        # 加载数据
        if 'admin_user' in data:
            admin_user.update(data['admin_user'])
        if 'categories' in data:
            categories.clear()
            categories.extend(data['categories'])
        if 'posts' in data:
            posts.clear()
            posts.extend(data['posts'])
        if 'comments' in data:
            comments.clear()
            comments.extend(data['comments'])
        if 'tip_config' in data:
            tip_config.update(data['tip_config'])
        if 'about_config' in data:
            about_config.update(data['about_config'])
        
        print(f'✅ 数据已从 {DATA_FILE} 加载')
        print(f'   - 文章数: {len(posts)}')
        print(f'   - 评论数: {len(comments)}')
        print(f'   - 分类数: {len(categories)}')
        if 'last_save_time' in data:
            print(f'   - 上次保存时间: {data["last_save_time"]}')
    except Exception as e:
        print(f'❌ 数据加载失败: {e}，使用默认数据')

# ==================== 数据模型 ====================

# 管理员账户（生产环境应使用数据库和加密密码）
admin_user = {
    'username': 'admin',
    'password_hash': hashlib.sha256('admin123'.encode()).hexdigest()  # 默认密码: admin123
}

# 文章分类
categories = [
    {'id': 1, 'name': '技术分享', 'description': '编程和技术相关文章'},
    {'id': 2, 'name': '生活随笔', 'description': '日常生活感悟'},
]

# 博客文章（支持Markdown、分类、阅读量统计）
posts = [
    {
        'id': 1,
        'title': '欢迎来到我的博客',
        'content': '# 欢迎\n\n这是我的第一篇博客文章。在这里，我将分享我的想法、经验和知识。\n\n## 关于本站\n\n- 支持 **Markdown** 语法\n- 响应式设计\n- 简洁优雅\n\n希望你能喜欢这里的内容！',
        'author': '博主',
        'category_id': 2,
        'created_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'updated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'view_count': 0,
        'is_published': True,
        'cover_image': None,
        'tags': ['博客', '生活'],
        'post_type': 'rich_text',  # 文章类型：rich_text(富文本) 或 file(文件)
        'file_path': None,  # 文件路径（如果是文件类型）
        'file_type': None,  # 文件类型：word/pdf/ppt
        'html_content': None  # 转换后的HTML内容（用于缓存）
    },
    {
        'id': 2,
        'title': 'Python编程之美',
        'content': '# Python编程之美\n\nPython是一门优雅而强大的编程语言。\n\n## 特性\n\n1. 简洁的语法\n2. 丰富的库支持\n3. 跨平台兼容\n\n```python\nprint("Hello, World!")\n```\n\n无论是Web开发、数据分析还是人工智能，Python都能胜任。',
        'author': '博主',
        'category_id': 1,
        'created_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'updated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'view_count': 0,
        'is_published': True,
        'cover_image': None,
        'tags': ['Python', '编程', '技术'],
        'post_type': 'rich_text',
        'file_path': None,
        'file_type': None,
        'html_content': None
    }
]

# 评论系统
comments = [
    {
        'id': 1,
        'post_id': 1,
        'nickname': '访客A',
        'content': '很棒的博客！期待更多内容。',
        'created_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'is_approved': True,
        'parent_id': None  # 支持回复功能
    }
]

# 打赏配置（支持微信和支付宝双二维码）
tip_config = {
    'enabled': True,
    'wechat_qrcode': None,  # 微信二维码
    'alipay_qrcode': None,  # 支付宝二维码
    'tip_text': '如果文章对您有帮助，欢迎打赏支持！'
}

# 网站配置
class Config:
    SITE_NAME = '我的博客'
    SITE_DESCRIPTION = '分享技术与生活的个人博客'
    AUTHOR_NAME = '博主'
    TIP_ENABLED = tip_config['enabled']
    TIP_QRCODE = tip_config.get('wechat_qrcode') or tip_config.get('alipay_qrcode')
    PERSONAL_HOMEPAGE = '/about'

config = Config()

# 已上传的图片列表（用于选择）
uploaded_images = []

# 个人主页配置
about_config = {
    'name': '博主',
    'title': '全栈开发者 | 技术博主',
    'avatar': None,  # 头像图片路径
    'bio': '热爱编程，喜欢分享。专注于Web开发、Python编程和人工智能领域。希望通过博客记录学习历程，分享技术心得。',
    'location': '中国',
    'email': 'admin@example.com',
    'github': 'https://github.com',
    'twitter': 'https://twitter.com',
    'skills': ['Python', 'Flask', 'JavaScript', 'HTML/CSS', 'MySQL', 'Git']
}

# 阅读量统计（防刷机制）
# 格式: {post_id: {ip_address: last_view_time}}
view_records = {}
VIEW_COOLDOWN = 300  # 同一IP查看同一文章的冷却时间（秒），默认5分钟

# ==================== 辅助函数 ====================

def allowed_file(filename):
    """检查文件扩展名是否允许"""
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def sanitize_html(text):
    """
    XSS防护：转义HTML特殊字符
    防止用户输入中注入恶意脚本
    """
    if not text:
        return ''
    # 使用html.escape进行HTML实体编码
    return html.escape(str(text), quote=True)

def sanitize_input(text):
    """
    清理用户输入：去除危险字符和标签
    注意：不再进行HTML转义，由Jinja2模板自动处理
    """
    if not text:
        return ''
    # 只去除首尾空白，不进行HTML转义
    text = str(text).strip()
    
    # 检测并阻止明显的XSS攻击模式（但不转义）
    xss_patterns = [
        r'<script',
        r'javascript:',
        r'on\w+\s*=',  # onclick=, onerror=等
        r'<iframe',
        r'<object',
        r'<embed',
    ]
    
    import re
    for pattern in xss_patterns:
        if re.search(pattern, text, re.IGNORECASE):
            # 如果发现危险模式，移除危险标签但保留文本内容
            text = re.sub(r'<[^>]+>', '', text)
    
    return text

def strip_markdown(text):
    """
    去除Markdown语法符号，返回纯文本用于搜索
    """
    if not text:
        return ''
    # 去除标题符号
    text = re.sub(r'^#{1,6}\s+', '', text, flags=re.MULTILINE)
    # 去除粗体和斜体
    text = re.sub(r'\*{1,2}([^*]+)\*{1,2}', r'\1', text)
    text = re.sub(r'_{1,2}([^_]+)_{1,2}', r'\1', text)
    # 去除链接，保留文本
    text = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', text)
    # 去除图片
    text = re.sub(r'!\[([^\]]*)\]\([^)]+\)', r'\1', text)
    # 去除代码块
    text = re.sub(r'```[^`]*```', '', text, flags=re.DOTALL)
    # 去除行内代码
    text = re.sub(r'`([^`]+)`', r'\1', text)
    # 去除列表符号
    text = re.sub(r'^\s*[-*+]\s+', '', text, flags=re.MULTILINE)
    text = re.sub(r'^\s*\d+\.\s+', '', text, flags=re.MULTILINE)
    # 去除引用符号
    text = re.sub(r'^\s*>\s+', '', text, flags=re.MULTILINE)
    # 去除水平线
    text = re.sub(r'^\s*[-*_]{3,}\s*$', '', text, flags=re.MULTILINE)
    return text.strip()

def generate_id(item_list):
    """
    生成唯一ID：使用最大ID+1，避免删除后ID冲突
    """
    if not item_list:
        return 1
    max_id = max(item['id'] for item in item_list)
    return max_id + 1

def clean_html(html):
    """清理 HTML，防止 XSS 攻击"""
    if not html:
        return ''
    # 移除危险标签和属性
    dangerous_tags = ['script', 'iframe', 'object', 'embed', 'form', 'input', 'button', 'textarea', 'select', 'option']
    dangerous_attrs = ['onerror', 'onload', 'onclick', 'onmouseover', 'onfocus', 'onblur', 'onsubmit']
    
    for tag in dangerous_tags:
        html = re.sub(r'<\/?' + tag + r'[^>]*>', '', html, flags=re.IGNORECASE)
    
    for attr in dangerous_attrs:
        html = re.sub(r'\s+' + attr + r'\s*=\s*["\x27][^"\x27]*["\x27]', '', html, flags=re.IGNORECASE)
        html = re.sub(r'\s+' + attr + r'\s*=\s*[^\s>]+', '', html, flags=re.IGNORECASE)
    
    return html

def html_summary(html, length=150):
    """从 HTML 内容中提取纯文本摘要"""
    if not html:
        return ''
    
    # 使用正则表达式移除所有 HTML 标签
    text = re.sub(r'<[^>]+>', '', html)
    
    # 解码 HTML 实体
    text = text.replace('&nbsp;', ' ')
    text = text.replace('&amp;', '&')
    text = text.replace('&lt;', '<')
    text = text.replace('&gt;', '>')
    text = text.replace('&quot;', '"')
    text = text.replace('&#39;', "'")
    
    # 移除多余的空白字符
    text = re.sub(r'\s+', ' ', text)
    text = text.strip()
    
    # 截取指定长度
    if len(text) > length:
        return text[:length] + '...'
    
    return text

# 注册 html_summary 到 Jinja2 全局函数
app.jinja_env.globals['html_summary'] = html_summary

def convert_word_to_html(filepath):
    """将 Word 文档转换为 HTML"""
    if not mammoth:
        return '<p style="color: red;">错误：mammoth 库未安装，无法转换 Word 文档</p>'
    
    try:
        with open(filepath, "rb") as docx_file:
            result = mammoth.convert_to_html(docx_file)
            # 清理转换后的 HTML
            return clean_html(result.value)
    except Exception as e:
        return f'<p style="color: red;">Word \u6587\u6863\u8f6c\u6362\u5931\u8d25\uff0c\u8bf7\u68c0\u67e5\u6587\u4ef6\u683c\u5f0f</p>'

def convert_pdf_to_html(filepath):
    """将 PDF 转换为 HTML"""
    if not pdfplumber:
        return '<p style="color: red;">错误：pdfplumber 库未安装，无法转换 PDF 文档</p>'
    
    try:
        html_content = "<div class='pdf-content'>"
        with pdfplumber.open(filepath) as pdf:
            for page_num, page in enumerate(pdf.pages, 1):
                text = page.extract_text()
                if text:
                    # 将文本转换为 HTML 段落
                    paragraphs = text.split('\n\n')
                    for para in paragraphs:
                        if para.strip():
                            html_content += f"<div class='pdf-page'><p>{html.escape(para.strip())}</p></div>"
        html_content += "</div>"
        return clean_html(html_content)
    except Exception as e:
        return f'<p style="color: red;">PDF \u6587\u6863\u8f6c\u6362\u5931\u8d25\uff0c\u8bf7\u68c0\u67e5\u6587\u4ef6\u683c\u5f0f</p>'

def convert_ppt_to_images(filepath, output_dir):
    """将 PPT 转换为图片序列（简化版）"""
    if not Presentation:
        return None
    
    try:
        prs = Presentation(filepath)
        image_paths = []
        
        # 注意：python-pptx 不直接支持渲染为图片
        # 这里返回幻灯片信息，前端可以使用其他方式展示
        slide_info = []
        for i, slide in enumerate(prs.slides, 1):
            slide_info.append({
                'index': i,
                'title': f'幻灯片 {i}'
            })
        
        return slide_info
    except Exception as e:
        return None

def render_markdown(text):
    """渲染Markdown文本为HTML"""
    if not text:
        return ''
    
    # 预处理：将 Windows 换行符转换为标准格式
    text = text.replace('\r\n', '\n').replace('\r', '\n')
    
    # 如果内容中没有 Markdown 标记（#、*、- 等），则按纯文本处理
    # 将连续的文本按换行符分段
    if not re.search(r'^[\s]*[#\*\->\`\[\!\|]', text, re.MULTILINE):
        # 简单的纯文本，按换行符分段
        paragraphs = text.split('\n\n')
        if len(paragraphs) == 1:
            # 如果只有一个段落，尝试按单个换行符分割
            paragraphs = text.split('\n')
        text = '\n\n'.join(p.strip() for p in paragraphs if p.strip())
    
    html = markdown.markdown(text, extensions=[
        'extra', 
        'tables',
        'codehilite',
        'fenced_code'  # 支持 ``` 代码块
    ], extension_configs={
        'codehilite': {
            'linenums': False,
            'noclasses': True,  # 使用内联样式，确保代码块正确显示
            'pygments_style': 'monokai',
            'guess_lang': True  # 自动检测语言
        }
    })
    
    # 安全：清理 HTML，防止 XSS 攻击
    return clean_html(html)

def login_required(f):
    """登录装饰器"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get('admin_logged_in'):
            flash('请先登录', 'warning')
            return redirect(url_for('admin_login'))
        return f(*args, **kwargs)
    return decorated_function

def get_category_name(category_id):
    """根据分类ID获取分类名称"""
    category = next((c for c in categories if c['id'] == category_id), None)
    return category['name'] if category else '未分类'

def get_uploaded_images():
    """获取已上传的图片列表"""
    images_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'images')
    if not os.path.exists(images_dir):
        return []
    files = [f for f in os.listdir(images_dir) if allowed_file(f)]
    return sorted(files, reverse=True)

def should_count_view(post_id, ip_address):
    """
    判断是否应该计数（防刷机制）
    返回: (should_count, is_new_visitor)
    - should_count: 是否应该增加PV
    - is_new_visitor: 是否是新的UV（首次访问）
    """
    import time
    current_time = time.time()
    
    # 初始化该文章的记录
    if post_id not in view_records:
        view_records[post_id] = {}
    
    post_views = view_records[post_id]
    
    # 检查该IP是否在冷却时间内
    if ip_address in post_views:
        last_view_time = post_views[ip_address]
        if current_time - last_view_time < VIEW_COOLDOWN:
            # 在冷却时间内，不计数
            return False, False
    
    # 更新访问时间
    post_views[ip_address] = current_time
    
    # 判断是否是首次访问（UV）
    is_new_visitor = len([t for t in post_views.values() if current_time - t < 86400]) == 1
    
    return True, is_new_visitor

# ==================== CSS样式 ====================

BASE_CSS = '''
<style>
    * {
        margin: 0;
        padding: 0;
        box-sizing: border-box;
    }
    body {
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
        background: #f5f7fa;
        min-height: 100vh;
        line-height: 1.6;
    }
    .container {
        max-width: 1200px;
        margin: 0 auto;
        padding: 20px;
    }
    /* 导航栏 */
    .navbar {
        background: white;
        box-shadow: 0 2px 4px rgba(0,0,0,0.1);
        padding: 15px 0;
        position: sticky;
        top: 0;
        z-index: 100;
    }
    .navbar .container {
        display: flex;
        justify-content: space-between;
        align-items: center;
    }
    .logo {
        font-size: 24px;
        font-weight: bold;
        color: #4a90e2;
        text-decoration: none;
    }
    .nav-links a {
        color: #333;
        text-decoration: none;
        margin-left: 20px;
        transition: color 0.3s;
    }
    .nav-links a:hover {
        color: #4a90e2;
    }
    /* 卡片样式 */
    .card {
        background: white;
        border-radius: 8px;
        box-shadow: 0 2px 8px rgba(0,0,0,0.1);
        padding: 20px;
        margin-bottom: 20px;
        transition: transform 0.3s, box-shadow 0.3s;
    }
    .card:hover {
        transform: translateY(-2px);
        box-shadow: 0 4px 12px rgba(0,0,0,0.15);
    }
    /* 按钮样式 */
    .btn {
        display: inline-block;
        padding: 10px 20px;
        background: #4a90e2;
        color: white;
        text-decoration: none;
        border-radius: 5px;
        border: none;
        cursor: pointer;
        transition: background 0.3s;
        font-size: 14px;
    }
    .btn:hover {
        background: #357abd;
    }
    .btn-success {
        background: #28a745;
    }
    .btn-success:hover {
        background: #218838;
    }
    .btn-danger {
        background: #dc3545;
    }
    .btn-danger:hover {
        background: #c82333;
    }
    .btn-secondary {
        background: #6c757d;
    }
    .btn-secondary:hover {
        background: #5a6268;
    }
    /* 表单样式 */
    .form-group {
        margin-bottom: 20px;
    }
    .form-group label {
        display: block;
        margin-bottom: 8px;
        font-weight: 600;
        color: #333;
    }
    .form-group input,
    .form-group textarea,
    .form-group select {
        width: 100%;
        padding: 10px;
        border: 1px solid #ddd;
        border-radius: 5px;
        font-size: 14px;
        transition: border-color 0.3s;
    }
    .form-group input:focus,
    .form-group textarea:focus,
    .form-group select:focus {
        outline: none;
        border-color: #4a90e2;
    }
    .form-group textarea {
        min-height: 200px;
        resize: vertical;
        font-family: monospace;
    }
    /* 消息提示 */
    .alert {
        padding: 12px 20px;
        border-radius: 5px;
        margin-bottom: 20px;
    }
    .alert-success {
        background: #d4edda;
        color: #155724;
        border: 1px solid #c3e6cb;
    }
    .alert-warning {
        background: #fff3cd;
        color: #856404;
        border: 1px solid #ffeaa7;
    }
    .alert-danger {
        background: #f8d7da;
        color: #721c24;
        border: 1px solid #f5c6cb;
    }
    /* Markdown内容样式 */
    .markdown-body {
        line-height: 1.8;
        color: #333;
    }
    .markdown-body h1,
    .markdown-body h2,
    .markdown-body h3 {
        margin-top: 24px;
        margin-bottom: 16px;
        font-weight: 600;
    }
    .markdown-body h1 { font-size: 2em; border-bottom: 2px solid #eee; padding-bottom: 10px; }
    .markdown-body h2 { font-size: 1.5em; border-bottom: 1px solid #eee; padding-bottom: 8px; }
    .markdown-body h3 { font-size: 1.25em; }
    .markdown-body p { margin-bottom: 16px; }
    .markdown-body ul, .markdown-body ol {
        margin-bottom: 16px;
        padding-left: 2em;
    }
    .markdown-body li { margin-bottom: 8px; }
    .markdown-body code {
        background: #f6f8fa;
        padding: 2px 6px;
        border-radius: 3px;
        font-family: monospace;
        font-size: 0.9em;
    }
    .markdown-body pre {
        background: #272822;
        padding: 16px;
        border-radius: 5px;
        overflow-x: auto;
        margin-bottom: 16px;
        line-height: 1.5;
    }
    .markdown-body pre code {
        background: none;
        padding: 0;
        color: #F8F8F2;
        font-size: 14px;
    }
    /* Pygments 代码高亮样式 (Monokai主题) */
    .codehilite { background: #272822; color: #F8F8F2; border-radius: 5px; padding: 16px; overflow-x: auto; }
    .codehilite pre { background: transparent; padding: 0; margin: 0; }
    .codehilite .hll { background-color: #49483e }
    .codehilite .c { color: #959077 } /* Comment */
    .codehilite .err { color: #ED007E; background-color: #1E0010 } /* Error */
    .codehilite .esc { color: #F8F8F2 } /* Escape */
    .codehilite .g { color: #F8F8F2 } /* Generic */
    .codehilite .k { color: #66D9EF } /* Keyword */
    .codehilite .l { color: #AE81FF } /* Literal */
    .codehilite .n { color: #F8F8F2 } /* Name */
    .codehilite .o { color: #FF4689 } /* Operator */
    .codehilite .x { color: #F8F8F2 } /* Other */
    .codehilite .p { color: #F8F8F2 } /* Punctuation */
    .codehilite .ch { color: #959077 } /* Comment.Hashbang */
    .codehilite .cm { color: #959077 } /* Comment.Multiline */
    .codehilite .cp { color: #959077 } /* Comment.Preproc */
    .codehilite .cpf { color: #959077 } /* Comment.PreprocFile */
    .codehilite .c1 { color: #959077 } /* Comment.Single */
    .codehilite .cs { color: #959077 } /* Comment.Special */
    .codehilite .gd { color: #FF4689 } /* Generic.Deleted */
    .codehilite .ge { color: #F8F8F2; font-style: italic } /* Generic.Emph */
    .codehilite .ges { color: #F8F8F2; font-weight: bold; font-style: italic } /* Generic.EmphStrong */
    .codehilite .gr { color: #F8F8F2 } /* Generic.Error */
    .codehilite .gh { color: #F8F8F2 } /* Generic.Heading */
    .codehilite .gi { color: #A6E22E } /* Generic.Inserted */
    .codehilite .go { color: #66D9EF } /* Generic.Output */
    .codehilite .gp { color: #FF4689; font-weight: bold } /* Generic.Prompt */
    .codehilite .gs { color: #F8F8F2; font-weight: bold } /* Generic.Strong */
    .codehilite .gu { color: #959077 } /* Generic.Subheading */
    .codehilite .gt { color: #F8F8F2 } /* Generic.Traceback */
    .codehilite .kc { color: #66D9EF } /* Keyword.Constant */
    .codehilite .kd { color: #66D9EF } /* Keyword.Declaration */
    .codehilite .kn { color: #FF4689 } /* Keyword.Namespace */
    .codehilite .kp { color: #66D9EF } /* Keyword.Pseudo */
    .codehilite .kr { color: #66D9EF } /* Keyword.Reserved */
    .codehilite .kt { color: #66D9EF } /* Keyword.Type */
    .codehilite .ld { color: #E6DB74 } /* Literal.Date */
    .codehilite .m { color: #AE81FF } /* Literal.Number */
    .codehilite .s { color: #E6DB74 } /* Literal.String */
    .codehilite .na { color: #A6E22E } /* Name.Attribute */
    .codehilite .nb { color: #F8F8F2 } /* Name.Builtin */
    .codehilite .nc { color: #A6E22E } /* Name.Class */
    .codehilite .no { color: #66D9EF } /* Name.Constant */
    .codehilite .nd { color: #A6E22E } /* Name.Decorator */
    .codehilite .ni { color: #F8F8F2 } /* Name.Entity */
    .codehilite .ne { color: #A6E22E } /* Name.Exception */
    .codehilite .nf { color: #A6E22E } /* Name.Function */
    .codehilite .nl { color: #F8F8F2 } /* Name.Label */
    .codehilite .nn { color: #F8F8F2 } /* Name.Namespace */
    .codehilite .nx { color: #A6E22E } /* Name.Other */
    .codehilite .py { color: #F8F8F2 } /* Name.Property */
    .codehilite .nt { color: #FF4689 } /* Name.Tag */
    .codehilite .nv { color: #F8F8F2 } /* Name.Variable */
    .codehilite .ow { color: #FF4689 } /* Operator.Word */
    .codehilite .pm { color: #F8F8F2 } /* Punctuation.Marker */
    .codehilite .w { color: #F8F8F2 } /* Text.Whitespace */
    .codehilite .mb { color: #AE81FF } /* Literal.Number.Bin */
    .codehilite .mf { color: #AE81FF } /* Literal.Number.Float */
    .codehilite .mh { color: #AE81FF } /* Literal.Number.Hex */
    .codehilite .mi { color: #AE81FF } /* Literal.Number.Integer */
    .codehilite .mo { color: #AE81FF } /* Literal.Number.Oct */
    .codehilite .sa { color: #E6DB74 } /* Literal.String.Affix */
    .codehilite .sb { color: #E6DB74 } /* Literal.String.Backtick */
    .codehilite .sc { color: #E6DB74 } /* Literal.String.Char */
    .codehilite .dl { color: #E6DB74 } /* Literal.String.Delimiter */
    .codehilite .sd { color: #E6DB74 } /* Literal.String.Doc */
    .codehilite .s2 { color: #E6DB74 } /* Literal.String.Double */
    .codehilite .se { color: #AE81FF } /* Literal.String.Escape */
    .codehilite .sh { color: #E6DB74 } /* Literal.String.Heredoc */
    .codehilite .si { color: #E6DB74 } /* Literal.String.Interpol */
    .codehilite .sx { color: #E6DB74 } /* Literal.String.Other */
    .codehilite .sr { color: #E6DB74 } /* Literal.String.Regex */
    .codehilite .s1 { color: #E6DB74 } /* Literal.String.Single */
    .codehilite .ss { color: #E6DB74 } /* Literal.String.Symbol */
    .codehilite .bp { color: #F8F8F2 } /* Name.Builtin.Pseudo */
    .codehilite .fm { color: #A6E22E } /* Name.Function.Magic */
    .codehilite .vc { color: #F8F8F2 } /* Name.Variable.Class */
    .codehilite .vg { color: #F8F8F2 } /* Name.Variable.Global */
    .codehilite .vi { color: #F8F8F2 } /* Name.Variable.Instance */
    .codehilite .vm { color: #F8F8F2 } /* Name.Variable.Magic */
    .codehilite .il { color: #AE81FF } /* Literal.Number.Integer.Long */
    .markdown-body img {
        max-width: 100%;
        height: auto;
        border-radius: 5px;
        margin: 16px 0;
    }
    .markdown-body blockquote {
        border-left: 4px solid #4a90e2;
        padding-left: 16px;
        margin: 16px 0;
        color: #666;
    }
    .markdown-body table {
        border-collapse: collapse;
        width: 100%;
        margin-bottom: 16px;
    }
    .markdown-body th,
    .markdown-body td {
        border: 1px solid #ddd;
        padding: 8px 12px;
        text-align: left;
    }
    .markdown-body th {
        background: #f6f8fa;
        font-weight: 600;
    }
    /* 首页布局 */
    .home-layout {
        display: grid;
        grid-template-columns: 1fr 320px;
        gap: 20px;
        align-items: start;
    }
    @media (max-width: 1024px) {
        .home-layout {
            grid-template-columns: 1fr;
        }
    }
    /* 侧边栏样式 */
    .sidebar {
        position: sticky;
        top: 80px;
    }
    .rank-item {
        display: flex;
        align-items: center;
        padding: 12px 0;
        border-bottom: 1px solid #eee;
        transition: background 0.3s;
    }
    .rank-item:last-child {
        border-bottom: none;
    }
    .rank-item:hover {
        background: #f8f9fa;
        margin: 0 -10px;
        padding-left: 10px;
        padding-right: 10px;
        border-radius: 5px;
    }
    .rank-number {
        width: 30px;
        height: 30px;
        border-radius: 50%;
        display: flex;
        align-items: center;
        justify-content: center;
        font-weight: bold;
        font-size: 14px;
        margin-right: 12px;
        flex-shrink: 0;
    }
    .rank-1 { background: linear-gradient(135deg, #FFD700, #FFA500); color: white; }
    .rank-2 { background: linear-gradient(135deg, #C0C0C0, #A0A0A0); color: white; }
    .rank-3 { background: linear-gradient(135deg, #CD7F32, #A0522D); color: white; }
    .rank-other { background: #f0f0f0; color: #666; }
    .rank-content {
        flex: 1;
        min-width: 0;
    }
    .rank-title {
        font-size: 14px;
        color: #333;
        text-decoration: none;
        display: block;
        margin-bottom: 4px;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
    }
    .rank-title:hover {
        color: #4a90e2;
    }
    .rank-meta {
        font-size: 12px;
        color: #999;
    }
    /* 响应式 */
    @media (max-width: 768px) {
        .container {
            padding: 10px;
        }
        .navbar .container {
            flex-direction: column;
            gap: 10px;
        }
        .nav-links a {
            margin-left: 10px;
            font-size: 14px;
        }
    }
    /* 工具栏按钮样式 */
    .toolbar-btn {
        padding: 6px 12px;
        border: 1px solid transparent;
        background: white;
        cursor: pointer;
        border-radius: 3px;
        font-size: 13px;
        transition: all 0.2s;
        color: #333;
    }
    .toolbar-btn:hover {
        background: #4a90e2;
        color: white;
        border-color: #4a90e2;
    }
    .toolbar-btn:active {
        transform: scale(0.95);
    }
</style>
'''

# ==================== HTML模板 ====================

# 首页模板
INDEX_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{{ config.SITE_NAME }} - 分享技术与生活</title>
    <!-- SEO优化 -->
    <meta name="description" content="{{ config.SITE_NAME }} - 专注于技术分享、编程教程和生活感悟的个人博客">
    <meta name="keywords" content="博客, 技术分享, Python, Flask, 编程教程">
    ''' + BASE_CSS + '''
</head>
<body>
    <!-- 导航栏 -->
    <nav class="navbar">
        <div class="container">
            <a href="/" class="logo">{{ config.SITE_NAME }}</a>
            <div class="nav-links">
                <a href="/">首页</a>
                <a href="/about">关于我</a>
                {% if session.get('admin_logged_in') %}
                    <a href="/admin">后台管理</a>
                    <a href="/admin/logout">退出</a>
                {% else %}
                    <a href="/admin/login">管理员登录</a>
                {% endif %}
            </div>
        </div>
    </nav>

    <div class="container">
        <!-- 消息提示 -->
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="alert alert-{{ category }}">{{ message }}</div>
                {% endfor %}
            {% endif %}
        {% endwith %}

        <!-- 搜索框 -->
        <div class="card">
            <form method="GET" action="/" style="display: flex; gap: 10px;">
                <input type="text" name="search" placeholder="🔍 搜索文章标题或内容..." 
                       value="{{ search_keyword or '' }}"
                       style="flex: 1; padding: 10px; border: 1px solid #ddd; border-radius: 5px;">
                <button type="submit" class="btn">搜索</button>
                {% if search_keyword %}
                    <a href="/" class="btn btn-secondary">清除</a>
                {% endif %}
            </form>
        </div>

        <!-- 分类筛选 -->
        <div class="card">
            <div style="display: flex; gap: 10px; flex-wrap: wrap;">
                <a href="/" class="btn {% if not current_category %}btn-secondary{% endif %}">全部</a>
                {% for cat in categories %}
                    <a href="/?category={{ cat.id }}{% if search_keyword %}&search={{ search_keyword }}{% endif %}" 
                       class="btn {% if current_category == cat.id %}btn-secondary{% endif %}">
                        {{ cat.name }}
                    </a>
                {% endfor %}
            </div>
        </div>

        <!-- 首页布局：左侧文章列表 + 右侧侧边栏 -->
        <div class="home-layout">
            <!-- 左侧：文章列表 -->
            <div class="main-content">
                {% if posts %}
            {% for post in posts %}
            <div class="card">
                <div style="display: flex; gap: 20px; margin-bottom: 15px;">
                    <!-- 封面图（左侧） -->
                    <div style="flex-shrink: 0; width: 180px; max-height: 240px; overflow: hidden; border-radius: 8px; background: #fafafa; display: flex; align-items: center; justify-content: center; min-height: 120px;">
                        {% if post.cover_image %}
                        <img src="/uploads/images/{{ post.cover_image }}" alt="{{ post.title }}"
                             style="width: 100%; height: auto; max-width: 100%; max-height: 100%; object-fit: contain; display: block; transition: transform 0.3s;"
                             onmouseover="this.style.transform='scale(1.05)'"
                             onmouseout="this.style.transform='scale(1)'">
                        {% else %}
                        <span style="color: white; font-size: 36px; font-weight: bold; opacity: 0.6;">{{ post.title[:1] }}</span>
                        {% endif %}
                    </div>
                    
                    <!-- 文章内容（右侧） -->
                    <div style="flex: 1; min-width: 0;">
                        <h2 style="margin: 0 0 10px 0;">
                            <a href="/post/{{ post.id }}" style="color: #333; text-decoration: none;">
                                {{ post.title }}
                            </a>
                        </h2>
                        <div style="color: #999; font-size: 14px; margin-bottom: 12px;">
                            <span>📁 {{ get_category_name(post.category_id) }}</span> |
                            <span>✍️ {{ post.author }}</span> |
                            <span>👁️ {{ post.view_count }} 次阅读</span> |
                            <span>🕒 {{ post.created_at[:10] }}</span>
                        </div>
                        <!-- 标签 -->
                        {% if post.tags %}
                        <div style="margin-bottom: 12px; display: flex; gap: 8px; flex-wrap: wrap;">
                            {% for tag in post.tags %}
                            <span style="background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 4px 12px; border-radius: 15px; font-size: 12px;">#{{ tag }}</span>
                            {% endfor %}
                        </div>
                        {% endif %}
                        <div class="markdown-body" style="color: #666; margin-bottom: 0;">
                            {% if post.post_type == 'file' and post.file_type %}
                            📄 {{ post.file_type | upper }} 文档
                            {% elif post.content %}
                            {{ html_summary(post.content, 150) }}
                            {% elif post.html_content %}
                            {{ html_summary(post.html_content, 150) }}
                            {% endif %}
                        </div>
                    </div>
                </div>
                <a href="/post/{{ post.id }}" class="btn" style="display: inline-block;">阅读全文 →</a>
            </div>
            {% endfor %}
                {% else %}
                    <div class="card">
                        <p style="text-align: center; color: #999; padding: 40px;">暂无文章</p>
                    </div>
                {% endif %}
            </div>

            <!-- 右侧：侧边栏 -->
            <aside class="sidebar">
                <!-- 阅读排行榜 -->
                <div class="card">
                    <h3 style="margin-bottom: 15px; padding-bottom: 10px; border-bottom: 2px solid #4a90e2;">
                        🔥 阅读排行
                    </h3>
                    {% if top_posts %}
                        {% for post in top_posts %}
                        <div class="rank-item">
                            <span class="rank-number {% if loop.index <= 3 %}top-3{% endif %}">{{ loop.index }}</span>
                            <div style="flex: 1; min-width: 0;">
                                <a href="/post/{{ post.id }}" class="rank-title" title="{{ post.title }}">
                                    {{ post.title }}
                                </a>
                                <div class="rank-meta">
                                    👁️ {{ post.view_count }} 次阅读
                                </div>
                            </div>
                        </div>
                        {% endfor %}
                    {% else %}
                        <p style="text-align: center; color: #999; padding: 20px 0;">暂无数据</p>
                    {% endif %}
                </div>
            </aside>
        </div>

        <!-- 分页控件 -->
        {% if total_pages > 1 %}
        <div class="card" style="text-align: center;">
            <div style="display: inline-flex; gap: 8px; align-items: center;">
                {% if page > 1 %}
                    <a href="/?page={{ page - 1 }}{% if current_category %}&category={{ current_category }}{% endif %}{% if search_keyword %}&search={{ search_keyword }}{% endif %}" 
                       class="btn btn-secondary">上一页</a>
                {% endif %}
                
                {% for p in range(1, total_pages + 1) %}
                    {% if p == page %}
                        <span class="btn btn-secondary" style="cursor: default;">{{ p }}</span>
                    {% elif p == 1 or p == total_pages or (p >= page - 2 and p <= page + 2) %}
                        <a href="/?page={{ p }}{% if current_category %}&category={{ current_category }}{% endif %}{% if search_keyword %}&search={{ search_keyword }}{% endif %}" 
                           class="btn">{{ p }}</a>
                    {% elif p == page - 3 or p == page + 3 %}
                        <span style="padding: 8px 12px;">...</span>
                    {% endif %}
                {% endfor %}
                
                {% if page < total_pages %}
                    <a href="/?page={{ page + 1 }}{% if current_category %}&category={{ current_category }}{% endif %}{% if search_keyword %}&search={{ search_keyword }}{% endif %}" 
                       class="btn btn-secondary">下一页</a>
                {% endif %}
            </div>
            <p style="margin-top: 10px; color: #999; font-size: 14px;">
                共 {{ total_posts }} 篇文章，第 {{ page }}/{{ total_pages }} 页
            </p>
        </div>
        {% endif %}
    </div>
</body>
</html>
'''

# 文章详情模板
POST_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{{ post.title }} - {{ config.SITE_NAME }}</title>
    <!-- SEO优化 -->
    <meta name="description" content="{{ post.content[:200] | replace('#', '') | replace('*', '') | replace('`', '') | trim }}">
    <meta name="keywords" content="{{ get_category_name(post.category_id) }}, 博客, {{ config.SITE_NAME }}">
    {% if post.cover_image %}
    <meta property="og:image" content="/uploads/images/{{ post.cover_image }}">
    {% endif %}
    ''' + BASE_CSS + '''
</head>
<body>
    <!-- 导航栏 -->
    <nav class="navbar">
        <div class="container">
            <a href="/" class="logo">{{ config.SITE_NAME }}</a>
            <div class="nav-links">
                <a href="/">首页</a>
                <a href="/about">关于我</a>
                {% if session.get('admin_logged_in') %}
                    <a href="/admin">后台管理</a>
                    <a href="/admin/logout">退出</a>
                {% else %}
                    <a href="/admin/login">管理员登录</a>
                {% endif %}
            </div>
        </div>
    </nav>

    <div class="container">
        <!-- 消息提示 -->
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="alert alert-{{ category }}">{{ message }}</div>
                {% endfor %}
            {% endif %}
        {% endwith %}

        <a href="/" class="btn btn-secondary" style="margin-bottom: 20px;">← 返回首页</a>

        <!-- 文章内容 - CSDN 风格 -->
        <div class="card post-detail-card">
            <!-- 文章头部信息 -->
            <div class="post-header">
                <h1 class="post-title-main">{{ post.title }}</h1>
                
                <!-- 文章元信息 -->
                <div class="post-meta" style="display: flex; gap: 20px; color: #666; font-size: 14px; margin-top: 10px;">
                    <span class="meta-item">👤 {{ post.author }}</span>
                    <span class="meta-item">📁 {{ get_category_name(post.category_id) }}</span>
                    <span class="meta-item">👁️ {{ post.view_count }} 阅读</span>
                    <span class="meta-item">🕒 {{ post.created_at }}</span>
                </div>
            </div>
            
            <!-- 标签 -->
            {% if post.tags %}
            <div class="post-tags">
                {% for tag in post.tags %}
                <span class="tag-item">#{{ tag }}</span>
                {% endfor %}
            </div>
            {% endif %}
            
            <!-- 文章内容 -->
            <div class="markdown-body">
                {{ rendered_content | safe }}
            </div>
        </div>

        <!-- 打赏区域 -->
        {% if tip_config.enabled %}
        <div class="card" style="text-align: center;">
            <h3 style="margin-bottom: 15px;">💝 打赏支持</h3>
            <p style="color: #666; margin-bottom: 20px;">{{ tip_config.tip_text }}</p>
            <div style="display: flex; justify-content: center; gap: 30px; flex-wrap: wrap;">
                {% if tip_config.wechat_qrcode %}
                    <div>
                        <p style="margin-bottom: 10px; color: #07c160; font-weight: bold;">💚 微信支付</p>
                        <img src="{{ tip_config.wechat_qrcode }}" alt="微信打赏"
                             style="max-width: 250px; border-radius: 10px; box-shadow: 0 4px 8px rgba(0,0,0,0.1);">
                    </div>
                {% endif %}
                {% if tip_config.alipay_qrcode %}
                    <div>
                        <p style="margin-bottom: 10px; color: #1677ff; font-weight: bold;">💙 支付宝</p>
                        <img src="{{ tip_config.alipay_qrcode }}" alt="支付宝打赏"
                             style="max-width: 250px; border-radius: 10px; box-shadow: 0 4px 8px rgba(0,0,0,0.1);">
                    </div>
                {% endif %}
                {% if not tip_config.wechat_qrcode and not tip_config.alipay_qrcode %}
                    <p style="color: #999;">暂未配置打赏二维码</p>
                {% endif %}
            </div>
        </div>
        {% endif %}

        <!-- 文章分享功能 -->
        <div class="card" style="text-align: center; padding: 20px;">
            <h3 style="margin-bottom: 15px; font-size: 16px;"> 分享这篇文章</h3>
            <div style="display: flex; justify-content: center; gap: 15px; flex-wrap: wrap;">
                <!-- 复制链接按钮 -->
                <button type="button" onclick="copyLink()" class="btn" style="background: #4a90e2; color: white; padding: 12px 30px; font-size: 16px; border-radius: 25px;">
                    🔗 复制链接
                </button>
            </div>
        </div>

        <!-- 评论区 -->
        <div class="card">
            <h3 style="margin-bottom: 20px;">💬 评论 ({{ post_comments|length }})</h3>
            
            <!-- 评论表单 -->
            <form method="POST" action="/post/{{ post.id }}/comment" style="margin-bottom: 30px;">
                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                <input type="hidden" id="parent_id" name="parent_id" value="">
                <div class="form-group">
                    <label for="nickname">昵称</label>
                    <input type="text" id="nickname" name="nickname" required placeholder="请输入您的昵称">
                </div>
                <div class="form-group">
                    <label for="content">评论内容</label>
                    <textarea id="content" name="content" required placeholder="写下您的评论..." rows="4"></textarea>
                    <!-- 表情选择器 -->
                    <div style="margin-top: 10px;">
                        <button type="button" onclick="toggleEmojiPicker()" class="btn btn-secondary" style="padding: 5px 10px; font-size: 12px;">
                            😊 插入表情
                        </button>
                        <div id="emojiPicker" style="display: none; margin-top: 10px; padding: 10px; background: #f8f9fa; border-radius: 5px; flex-wrap: wrap; gap: 5px;">
                            <!-- 常用表情 -->
                        </div>
                    </div>
                </div>
                <button type="submit" class="btn">提交评论</button>
                <span id="replyHint" style="color: #4a90e2; margin-left: 10px; display: none;">正在回复中... <button type="button" onclick="cancelReply()" style="background: none; border: none; color: #999; cursor: pointer; text-decoration: underline;">取消</button></span>
            </form>

            <!-- 评论列表 -->
            {% if post_comments %}
                {# 递归宏：渲染评论及其子评论 #}
                {% macro render_comment(comment, depth=0) %}
                <div style="border-bottom: 1px solid #eee; padding: 15px 0; margin-left: {{ depth * 30 }}px; {% if depth > 0 %}background: #f8f9fa; padding: 10px; border-radius: 5px;{% endif %}">
                    <div style="display: flex; justify-content: space-between; margin-bottom: 8px;">
                        <strong style="color: #4a90e2;">{{ comment.nickname | e }}</strong>
                        <span style="color: #999; font-size: 12px;">{{ comment.created_at }}</span>
                    </div>
                    {# 如果是回复，显示@被回复人 #}
                    {% if comment.reply_to %}
                    <p style="color: #666; white-space: pre-wrap;"><span style="color: #4a90e2; font-weight: bold;">@{{ comment.reply_to | e }}</span> {{ comment.content | e }}</p>
                    {% else %}
                    <p style="color: #666; white-space: pre-wrap;">{{ comment.content | e }}</p>
                    {% endif %}
                    <button type="button" onclick="replyTo({{ comment.id }}, '{{ comment.nickname | e | replace("'", "\\'") }}')" 
                            style="background: none; border: none; color: #4a90e2; cursor: pointer; font-size: 13px; margin-top: 8px;">
                        ↩️ 回复
                    </button>
                    
                    {# 递归渲染子评论 #}
                    {% if comment.children %}
                        {% for child in comment.children %}
                            {{ render_comment(child, depth + 1) }}
                        {% endfor %}
                    {% endif %}
                </div>
                {% endmacro %}
                
                {# 渲染根评论 #}
                {% for comment in post_comments %}
                    {{ render_comment(comment, 0) }}
                {% endfor %}
            {% else %}
                <p style="color: #999; text-align: center; padding: 20px;">暂无评论，快来抢沙发吧！</p>
            {% endif %}
        </div>

        <!-- 相关文章推荐 -->
        {% if related_posts %}
        <div class="card">
            <h3 style="margin-bottom: 15px; padding-bottom: 10px; border-bottom: 2px solid #4a90e2;">
                📚 相关文章推荐
            </h3>
            <div style="display: grid; gap: 10px;">
                {% for related in related_posts %}
                <div style="padding: 12px; background: #f8f9fa; border-radius: 8px; transition: all 0.3s;">
                    <a href="/post/{{ related.id }}" style="text-decoration: none; color: #333; display: block;">
                        <div style="font-weight: 600; margin-bottom: 5px;">{{ related.title }}</div>
                        <div style="font-size: 12px; color: #999;">
                            <span>👁️ {{ related.view_count }} 次阅读</span> | 
                            <span>🕒 {{ related.created_at[:10] }}</span>
                        </div>
                    </a>
                </div>
                {% endfor %}
            </div>
        </div>
        {% endif %}
    </div>

    <script>
        // ===== 文章分享功能 =====
        
        // 复制到剪贴板
        function copyLink() {
            const url = window.location.href;
            console.log('点击复制链接按钮');
            
            if (navigator.clipboard && navigator.clipboard.writeText) {
                navigator.clipboard.writeText(url).then(function() {
                    showNotification('✅ 链接已复制到剪贴板！', 'success');
                }).catch(function(err) {
                    console.error('复制失败:', err);
                    fallbackCopy(url);
                });
            } else {
                fallbackCopy(url);
            }
        }
        
        function fallbackCopy(text) {
            // 备用复制方法
            const textarea = document.createElement('textarea');
            textarea.value = text;
            textarea.style.position = 'fixed';
            textarea.style.opacity = '0';
            document.body.appendChild(textarea);
            textarea.select();
            try {
                document.execCommand('copy');
                showNotification('✅ 链接已复制到剪贴板！', 'success');
            } catch (err) {
                console.error('复制失败:', err);
                prompt('请手动复制链接：', text);
            }
            document.body.removeChild(textarea);
        }
        

        // ===== 评论功能 =====
        const emojis = [
            '😀', '😃', '😄', '😁', '😆', '😅', '🤣', '😂',
            '🙂', '🙃', '😉', '😊', '😇', '🥰', '😍', '🤩',
            '😘', '😗', '😚', '😙', '😋', '😛', '😜', '🤪',
            '😝', '🤑', '🤗', '🤭', '🤫', '🤔', '🤐', '🤨',
            '😐', '😑', '😶', '😏', '😒', '🙄', '😬', '🤥',
            '😌', '😔', '😪', '🤤', '😴', '😷', '🤒', '🤕',
            '🤢', '🤮', '🤧', '🥵', '🥶', '🥴', '😵', '🤯',
            '🤠', '🥳', '😎', '🤓', '🧐', '😕', '😟', '🙁',
            '☹️', '😮', '😯', '😲', '😳', '🥺', '😦', '😧',
            '😨', '😰', '😥', '😢', '😭', '😱', '😖', '😣',
            '😞', '😓', '😩', '😫', '🥱', '😤', '😡', '😠',
            '👍', '👎', '👏', '🙌', '🤝', '💪', '❤️', '💔',
            '💯', '💢', '💥', '💫', '💦', '💨', '🔥', '⭐'
        ];

        function toggleEmojiPicker() {
            const picker = document.getElementById('emojiPicker');
            if (picker.style.display === 'none') {
                // 生成表情按钮
                if (picker.innerHTML.trim() === '<!-- 常用表情 -->') {
                    picker.innerHTML = '';
                    emojis.forEach(emoji => {
                        const btn = document.createElement('button');
                        btn.type = 'button';  // 关键：设置为普通按钮，避免触发表单提交
                        btn.textContent = emoji;
                        btn.style.cssText = 'padding: 5px 10px; font-size: 20px; border: none; background: white; cursor: pointer; border-radius: 5px; transition: transform 0.2s;';
                        btn.onmouseover = () => btn.style.transform = 'scale(1.2)';
                        btn.onmouseout = () => btn.style.transform = 'scale(1)';
                        btn.onclick = () => insertEmoji(emoji);
                        picker.appendChild(btn);
                    });
                }
                picker.style.display = 'flex';
            } else {
                picker.style.display = 'none';
            }
        }

        function insertEmoji(emoji) {
            const textarea = document.getElementById('content');
            const start = textarea.selectionStart;
            const end = textarea.selectionEnd;
            const text = textarea.value;
            textarea.value = text.substring(0, start) + emoji + text.substring(end);
            textarea.focus();
            textarea.selectionStart = textarea.selectionEnd = start + emoji.length;
        }

        // 回复功能
        function replyTo(commentId, nickname) {
            document.getElementById('parent_id').value = commentId;
            document.getElementById('replyHint').style.display = 'inline';
            document.getElementById('content').placeholder = '回复 @' + nickname + '...';
            document.getElementById('content').focus();
        }

        function cancelReply() {
            document.getElementById('parent_id').value = '';
            document.getElementById('replyHint').style.display = 'none';
            document.getElementById('content').placeholder = '写下您的评论...';
        }
    </script>
</body>
</html>
'''

# 管理员登录模板
LOGIN_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>管理员登录 - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
</head>
<body>
    <div class="container" style="max-width: 400px; margin-top: 100px;">
        <div class="card">
            <h2 style="text-align: center; margin-bottom: 30px;">管理员登录</h2>
            
            {% with messages = get_flashed_messages(with_categories=true) %}
                {% if messages %}
                    {% for category, message in messages %}
                        <div class="alert alert-{{ category }}">{{ message }}</div>
                    {% endfor %}
                {% endif %}
            {% endwith %}

            <form method="POST">
                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                <div class="form-group">
                    <label for="username">用户名</label>
                    <input type="text" id="username" name="username" required autofocus>
                </div>
                <div class="form-group">
                    <label for="password">密码</label>
                    <input type="password" id="password" name="password" required>
                </div>
                <div class="form-group">
                    <label for="captcha">验证码</label>
                    <div style="display: flex; gap: 10px; align-items: center;">
                        <input type="text" id="captcha" name="captcha" required style="flex: 1;" placeholder="请输入验证码" maxlength="4">
                        <img id="captchaImage" src="/admin/captcha" alt="验证码" 
                             style="height: 40px; cursor: pointer; border: 1px solid #ddd; border-radius: 4px;"
                             onclick="this.src='/admin/captcha?' + Math.random()" title="点击刷新">
                    </div>
                    <small style="color: #999;">点击图片可刷新验证码</small>
                </div>
                <button type="submit" class="btn" style="width: 100%;">登录</button>
            </form>
            <p style="text-align: center; margin-top: 20px; color: #999;">
                <a href="/">返回首页</a>
            </p>
        </div>
    </div>
</body>
</html>
'''

# 后台管理主页模板
ADMIN_DASHBOARD_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>后台管理 - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
</head>
<body>
    <nav class="navbar">
        <div class="container">
            <a href="/" class="logo">{{ config.SITE_NAME }}  后台管理</a>
            <div class="nav-links">
                <a href="/">前台首页</a>
                <a href="/admin/logout">退出登录</a>
            </div>
        </div>
    </nav>

    <div class="container">
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="alert alert-{{ category }}">{{ message }}</div>
                {% endfor %}
            {% endif %}
        {% endwith %}

        <div class="card">
            <h2 style="margin-bottom: 20px;">管理面板</h2>
            <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 15px;">
                <a href="/admin/posts/new" class="btn btn-success" style="text-align: center; padding: 20px; font-size: 18px;">
                    ✍️ 写文章
                </a>
                <a href="/admin/posts" class="btn" style="text-align: center; padding: 20px;">
                    📝 文章管理 ({{ posts|length }})
                </a>
                <a href="/admin/categories" class="btn" style="text-align: center; padding: 20px;">
                    📁 分类管理 ({{ categories|length }})
                </a>
                <a href="/admin/comments" class="btn btn-secondary" style="text-align: center; padding: 20px;">
                    💬 评论管理 ({{ comments|length }})
                </a>
                <a href="/admin/settings" class="btn" style="text-align: center; padding: 20px;">
                    ⚙️ 系统设置
                </a>
            </div>
        </div>

        <!-- 统计信息 -->
        <div class="card">
            <h3 style="margin-bottom: 15px;">📊 数据统计</h3>
            <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 15px;">
                <div style="text-align: center; padding: 20px; background: #f8f9fa; border-radius: 5px;">
                    <div style="font-size: 32px; font-weight: bold; color: #4a90e2;">{{ posts|length }}</div>
                    <div style="color: #666; margin-top: 5px;">文章总数</div>
                </div>
                <div style="text-align: center; padding: 20px; background: #f8f9fa; border-radius: 5px;">
                    <div style="font-size: 32px; font-weight: bold; color: #28a745;">{{ comments|length }}</div>
                    <div style="color: #666; margin-top: 5px;">评论总数</div>
                </div>
                <div style="text-align: center; padding: 20px; background: #f8f9fa; border-radius: 5px;">
                    <div style="font-size: 32px; font-weight: bold; color: #dc3545;">{{ total_views }}</div>
                    <div style="color: #666; margin-top: 5px;">总阅读量</div>
                </div>
            </div>
        </div>
    </div>
</body>
</html>
'''

# 文章管理模板
ADMIN_POSTS_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>文章管理 - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
</head>
<body>
    <nav class="navbar">
        <div class="container">
            <a href="/admin" class="logo">返回管理面板</a>
            <div class="nav-links">
                <a href="/">前台首页</a>
            </div>
        </div>
    </nav>

    <div class="container">
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="alert alert-{{ category }}">{{ message }}</div>
                {% endfor %}
            {% endif %}
        {% endwith %}

        <div class="card">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 20px;">
                <div style="display: flex; align-items: center; gap: 15px;">
                    <h2 style="margin: 0;">文章管理</h2>
                    <a href="/admin/drafts" class="btn" style="background: #6c757d;">📝 草稿箱 ({{ drafts_count }})</a>
                </div>
                <div style="display: flex; gap: 10px;">
                    <a href="/admin/posts/new" class="btn btn-success">+ 新建文章</a>
                </div>
            </div>

            <!-- 搜索框 -->
            <form method="GET" action="/admin/posts" style="margin-bottom: 20px; display: flex; gap: 10px;">
                <input type="text" name="search" placeholder="🔍 搜索文章标题..." 
                       value="{{ search_keyword or '' }}"
                       style="flex: 1; padding: 10px; border: 1px solid #ddd; border-radius: 5px;">
                <button type="submit" class="btn">搜索</button>
                {% if search_keyword %}
                    <a href="/admin/posts" class="btn btn-secondary">清除</a>
                {% endif %}
            </form>

            <!-- 批量操作栏 -->
            <div style="margin-bottom: 15px; padding: 10px; background: #f8f9fa; border-radius: 5px; display: flex; justify-content: space-between; align-items: center;">
                <div style="display: flex; align-items: center; gap: 10px;">
                    <input type="checkbox" id="selectAllPosts" onclick="toggleAllPosts(this)" style="width: auto; margin: 0;">
                    <label for="selectAllPosts" style="margin: 0; cursor: pointer;">全选</label>
                    <span id="selectedCount" style="color: #666; font-size: 14px;">已选择 0 篇</span>
                </div>
                <div style="display: flex; gap: 10px;">
                    <button type="button" onclick="batchAction('publish')" class="btn btn-success" style="padding: 5px 15px; font-size: 12px;">✅ 批量发布</button>
                    <button type="button" onclick="batchAction('draft')" class="btn" style="padding: 5px 15px; font-size: 12px; background: #ffc107; color: #000;">📝 批量草稿</button>
                    <button type="button" onclick="batchAction('delete')" class="btn btn-danger" style="padding: 5px 15px; font-size: 12px;">🗑️ 批量删除</button>
                </div>
            </div>

            <form id="batchForm" method="POST" action="/admin/posts/batch-action">
                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                <input type="hidden" name="action" id="batchActionInput" value="">

            <table style="width: 100%; border-collapse: collapse;">
                <thead>
                    <tr style="background: #f8f9fa; border-bottom: 2px solid #dee2e6;">
                        <th style="padding: 12px; width: 40px;"><input type="checkbox" id="selectAllHeader" onclick="toggleAllPosts(this)"></th>
                        <th style="padding: 12px; text-align: left;">标题</th>
                        <th style="padding: 12px; text-align: left;">分类</th>
                        <th style="padding: 12px; text-align: center;">阅读量</th>
                        <th style="padding: 12px; text-align: center;">状态</th>
                        <th style="padding: 12px; text-align: center;">操作</th>
                    </tr>
                </thead>
                <tbody>
                    {% for post in posts %}
                    <tr style="border-bottom: 1px solid #dee2e6;">
                        <td style="padding: 12px; text-align: center;"><input type="checkbox" name="post_ids" value="{{ post.id }}" class="post-checkbox" onchange="updateSelectedCount()"></td>
                        <td style="padding: 12px;">{{ post.title }}</td>
                        <td style="padding: 12px;">{{ get_category_name(post.category_id) }}</td>
                        <td style="padding: 12px; text-align: center;">{{ post.view_count }}</td>
                        <td style="padding: 12px; text-align: center;">
                            {% if post.is_published %}
                                <span style="color: #28a745;">✓ 已发布</span>
                            {% else %}
                                <span style="color: #dc3545;">✗ 草稿</span>
                            {% endif %}
                        </td>
                        <td style="padding: 12px; text-align: center;">
                            <a href="/post/{{ post.id }}" class="btn" style="padding: 5px 10px; font-size: 12px; background: #28a745;">查看</a>
                            <a href="/admin/posts/{{ post.id }}/edit" class="btn" style="padding: 5px 10px; font-size: 12px;">编辑</a>
                            {% if post.is_published %}
                                <a href="/admin/posts/toggle/{{ post.id }}" class="btn" 
                                   style="padding: 5px 10px; font-size: 12px; background: #ffc107; color: #000;"
                                   onclick="return confirm('确定要下线这篇文章吗？下线后前台将不可见。')">下线</a>
                            {% else %}
                                <a href="/admin/posts/toggle/{{ post.id }}" class="btn" 
                                   style="padding: 5px 10px; font-size: 12px; background: #28a745;"
                                   onclick="return confirm('确定要发布这篇文章吗？')">发布</a>
                            {% endif %}
                            <form method="POST" action="/admin/posts/delete/{{ post.id }}" style="display: inline;" onsubmit="return confirm('确定要删除这篇文章吗？此操作不可恢复。')">
                                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                                <button type="submit" class="btn btn-danger" style="padding: 5px 10px; font-size: 12px;">删除</button>
                            </form>
                        </td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
            </form>
        </div>
    </div>

    <script>
        // 全选/取消全选
        function toggleAllPosts(checkbox) {
            var checkboxes = document.querySelectorAll('.post-checkbox');
            checkboxes.forEach(function(cb) {
                cb.checked = checkbox.checked;
            });
            updateSelectedCount();
        }

        // 更新已选择数量
        function updateSelectedCount() {
            var checked = document.querySelectorAll('.post-checkbox:checked').length;
            document.getElementById('selectedCount').textContent = '已选择 ' + checked + ' 篇';
            
            // 同步表头和顶部复选框状态
            var allCheckboxes = document.querySelectorAll('.post-checkbox');
            var allChecked = allCheckboxes.length > 0 && Array.from(allCheckboxes).every(cb => cb.checked);
            document.getElementById('selectAllPosts').checked = allChecked;
            document.getElementById('selectAllHeader').checked = allChecked;
        }

        // 批量操作
        function batchAction(action) {
            var checked = document.querySelectorAll('.post-checkbox:checked');
            if (checked.length === 0) {
                alert('请先选择要操作的文章');
                return;
            }

            var actionNames = {
                'publish': '发布',
                'draft': '设为草稿',
                'delete': '删除'
            };

            if (!confirm('确定要' + actionNames[action] + '选中的 ' + checked.length + ' 篇文章吗？')) {
                return;
            }

            document.getElementById('batchActionInput').value = action;
            document.getElementById('batchForm').submit();
        }
    </script>
</body>
</html>
'''

# 文章编辑/新建模板
ADMIN_POST_EDIT_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>{{ '编辑文章' if post else '新建文章' }} - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
    <link href="https://cdn.jsdelivr.net/npm/quill@1.3.6/dist/quill.snow.css" rel="stylesheet" onerror="this.onerror=null;this.href='https://cdnjs.cloudflare.com/ajax/libs/quill/1.3.6/quill.snow.css'">
    <style>
        /* Quill 编辑器样式覆盖，防止基础样式影响工具栏 */
        .form-group .ql-toolbar select,
        .form-group .ql-toolbar input {
            width: auto;
            padding: initial;
            border: none;
            border-radius: initial;
            font-size: 14px;
            transition: none;
            height: auto;
            line-height: normal;
        }
        .form-group .ql-toolbar button {
            width: auto;
            padding: 3px;
            border: none;
            border-radius: initial;
        }
        .form-group .ql-editor {
            min-height: 400px;
        }
        .form-group .ql-editor img {
            max-width: 100%;
            height: auto;
            border-radius: 5px;
            margin: 10px 0;
            display: block;
        }
        .form-group .ql-container.ql-snow {
            font-family: inherit;
            font-size: 15px;
        }
        #editor .ql-tooltip {
            z-index: 1000;
        }
    </style>
    <script src="https://cdn.jsdelivr.net/npm/marked/marked.min.js"></script>
</head>
<body>
    <nav class="navbar">
        <div class="container">
            <a href="/admin/posts" class="logo">返回文章管理</a>
        </div>
    </nav>

    <div class="container" style="display: grid; grid-template-columns: 1fr 300px; gap: 20px;">
        <!-- 左侧主内容区 -->
        <div>
            {% with messages = get_flashed_messages(with_categories=true) %}
                {% if messages %}
                    {% for category, message in messages %}
                        <div class="alert alert-{{ category }}">{{ message }}</div>
                    {% endfor %}
                {% endif %}
            {% endwith %}

            <div class="card">
                <h2 style="margin-bottom: 20px;">{{ '编辑文章' if post else '新建文章' }}</h2>
                
                <form method="POST" enctype="multipart/form-data">
                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                <div class="form-group">
                    <label for="title">文章标题</label>
                    <input type="text" id="title" name="title" value="{{ post.title if post else '' }}" required>
                </div>
                
                <div class="form-group">
                    <label for="author">作者</label>
                    <input type="text" id="author" name="author" value="{{ post.author if post else session.get('admin_username', '') }}" readonly style="background: #f5f5f5; cursor: not-allowed;">
                    <small style="color: #666; font-size: 12px;">* 作者为当前登录的管理员账号，不可修改</small>
                </div>
                
                <div class="form-group">
                    <label for="category_id">文章分类</label>
                    <select id="category_id" name="category_id" required>
                        <option value="">请选择分类</option>
                        {% for cat in categories %}
                            <option value="{{ cat.id }}" {% if post and post.category_id == cat.id %}selected{% endif %}>
                                {{ cat.name }}
                            </option>
                        {% endfor %}
                    </select>
                </div>
                
                <div class="form-group">
                    <label>封面图片（可选）</label>
                    <input type="file" id="cover_image_file" name="cover_image_file" accept="image/*">
                    <input type="hidden" id="cover_image" name="cover_image" value="{{ post.cover_image if post and post.cover_image else '' }}">
                    
                    <!-- 从已上传图片中选择 -->
                    <div style="margin-top: 10px;">
                        <button type="button" onclick="toggleImageSelector()" class="btn btn-secondary" style="padding: 5px 10px; font-size: 12px;">
                            🖼️ 从已上传图片选择
                        </button>
                        <div id="imageSelector" style="display: none; margin-top: 10px; padding: 15px; background: #f8f9fa; border-radius: 5px;">
                            <h4 style="margin-bottom: 10px;">选择封面图片：</h4>
                            <div id="imageGrid" style="display: grid; grid-template-columns: repeat(auto-fill, minmax(120px, 1fr)); gap: 10px;">
                                <!-- 图片将在这里动态加载 -->
                            </div>
                        </div>
                    </div>
                    
                    <div id="coverPreview" style="margin-top: 10px;">
                        {% if post and post.cover_image %}
                        <p style="color: #666;">
                            当前封面: <img src="/uploads/images/{{ post.cover_image }}" 
                                         style="max-width: 200px; border-radius: 5px;">
                        </p>
                        {% endif %}
                    </div>
                </div>
                
                <div class="form-group">
                    <label for="tags">标签（可选，用逗号分隔）</label>
                    <input type="text" id="tags" name="tags" 
                           placeholder="例如：Python, Flask, Web开发"
                           value="{% if post and post.tags %}{{ post.tags | join(', ') }}{% endif %}">
                    <small style="color: #999;">多个标签请用逗号分隔</small>
                </div>
                
                <div class="form-group">
                    <label>文章类型</label>
                    <div style="display: flex; gap: 15px; margin-bottom: 15px;">
                        <label style="cursor: pointer; padding: 10px 20px; border: 2px solid {% if post and post.post_type == 'file' %}#ddd{% else %}#4a90e2{% endif %}; border-radius: 5px; {% if post and post.post_type == 'file' %}background: white;{% else %}background: #f0f7ff;{% endif %}">
                            <input type="radio" name="post_type" value="rich_text" {% if not post or post.post_type != 'file' %}checked{% endif %} onchange="switchEditor('rich')" style="margin-right: 8px;">
                            📝 富文本编辑
                        </label>
                        <label style="cursor: pointer; padding: 10px 20px; border: 2px solid {% if post and post.post_type == 'file' %}#4a90e2{% else %}#ddd{% endif %}; border-radius: 5px; {% if post and post.post_type == 'file' %}background: #f0f7ff;{% else %}background: white;{% endif %}">
                            <input type="radio" name="post_type" value="file" {% if post and post.post_type == 'file' %}checked{% endif %} onchange="switchEditor('file')" style="margin-right: 8px;">
                            📄 上传文件
                        </label>
                    </div>
                </div>
                
                <!-- 富文本编辑器区域 -->
                <div id="richEditorArea" style="display: block;">
                    <div class="form-group">
                        <label for="content">文章内容</label>
                        
                        <!-- Quill 编辑器容器 -->
                        <div id="editor" style="height: 500px; background: white;"></div>
                        <input type="hidden" name="content" id="contentInput" value="{{ post.content if post else '' }}">
                        
                        <small style="color: #999; display: block; margin-top: 8px;">
                            💡 提示：支持格式化、图片、表格等常见 Word 功能
                        </small>
                    </div>
                </div>
                
                <!-- 文件上传区域 -->
                <div id="fileUploadArea" style="display: none;">
                    <div class="form-group">
                        <label>上传文档文件</label>
                        <div style="border: 2px dashed #4a90e2; border-radius: 10px; padding: 40px; text-align: center; background: #f0f7ff; cursor: pointer; transition: all 0.3s;" 
                             onmouseover="this.style.borderColor='#2d6fd4'; this.style.background='#e5f0ff'" 
                             onmouseout="this.style.borderColor='#4a90e2'; this.style.background='#f0f7ff'"
                             onclick="document.getElementById('documentFile').click()">
                            <div style="font-size: 48px; margin-bottom: 10px;">📄</div>
                            <div style="font-size: 16px; color: #333; margin-bottom: 10px; font-weight: bold;">点击此处选择文件</div>
                            <div style="font-size: 14px; color: #666; margin-bottom: 5px;">支持拖拽文件到此处</div>
                            <div style="font-size: 13px; color: #999;">支持 .doc, .docx, .pdf, .ppt, .pptx 格式（最大 50MB）</div>
                            <input type="file" id="documentFile" name="document_file" accept=".doc,.docx,.pdf,.ppt,.pptx" style="display: none;" onchange="uploadDocument(this)">
                        </div>
                        <input type="hidden" name="file_path" id="filePathInput" value="{{ post.file_path if post and post.file_path else '' }}">
                        <input type="hidden" name="file_type" id="fileTypeInput" value="{{ post.file_type if post and post.file_type else '' }}">
                        <div id="uploadStatus" style="margin-top: 10px;">
                            {% if post and post.file_path %}
                            <p style="color: #28a745;">✅ 已上传文件：{{ post.file_path }}（{{ post.file_type }}格式）</p>
                            {% endif %}
                        </div>
                    </div>
                </div>
                
                <div style="display: flex; gap: 10px;">
                    <button type="submit" name="action" value="publish" class="btn btn-success">🚀 发布文章</button>
                    <button type="submit" name="action" value="draft" class="btn" style="background: #6c757d;"> 保存草稿</button>
                    <a href="/admin/posts" class="btn btn-secondary">取消</a>
                </div>
            </form>
            </div>
        </div>
    </div>

    <!-- 隐藏的文件上传输入 -->
    <input type="file" id="qrcodeUploadInput" accept="image/*" style="display: none;" onchange="handleQRCodeUpload(this)">
    
    <!-- 二维码生成库（异步加载，不阻塞编辑器初始化） -->
    <script async src="https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js"></script>
    <script>
        // 显示友好提示
        function showNotification(message, type) {
            var notification = document.createElement('div');
            notification.style.position = 'fixed';
            notification.style.top = '20px';
            notification.style.right = '20px';
            notification.style.padding = '15px 25px';
            notification.style.borderRadius = '8px';
            notification.style.color = 'white';
            notification.style.fontSize = '14px';
            notification.style.zIndex = '10000';
            notification.style.boxShadow = '0 4px 12px rgba(0,0,0,0.15)';
            notification.style.animation = 'slideIn 0.3s ease';
            notification.style.maxWidth = '400px';
            
            if (type === 'success') {
                notification.style.background = '#28a745';
            } else if (type === 'error') {
                notification.style.background = '#dc3545';
            } else {
                notification.style.background = '#4a90e2';
            }
            
            notification.textContent = message;
            document.body.appendChild(notification);
            
            setTimeout(function() {
                notification.style.animation = 'slideOut 0.3s ease';
                setTimeout(function() {
                    document.body.removeChild(notification);
                }, 300);
            }, 3000);
        }
        
        // 添加动画样式
        var style = document.createElement('style');
        style.textContent = '@keyframes slideIn { from { transform: translateX(400px); opacity: 0; } to { transform: translateX(0); opacity: 1; } } @keyframes slideOut { from { transform: translateX(0); opacity: 1; } to { transform: translateX(400px); opacity: 0; } }';
        document.head.appendChild(style);
        
        // ===== Quill 富文本编辑器初始化 =====
        var quill;
        var currentQRType = ''; // 当前上传的二维码类型

        // Quill CDN 加载列表（按优先级）
        var QUILL_CDNS = [
            'https://cdn.jsdelivr.net/npm/quill@1.3.6/dist/quill.min.js',
            'https://cdnjs.cloudflare.com/ajax/libs/quill/1.3.6/quill.min.js',
            'https://unpkg.com/quill@1.3.6/dist/quill.min.js'
        ];

        function loadScriptWithFallback(urls, index, onSuccess, onAllFailed) {
            if (index >= urls.length) {
                onAllFailed();
                return;
            }
            var s = document.createElement('script');
            s.src = urls[index];
            s.onload = function() {
                console.log('CDN 加载成功:', urls[index]);
                onSuccess();
            };
            s.onerror = function() {
                console.warn('CDN 加载失败:', urls[index], '，尝试下一个...');
                loadScriptWithFallback(urls, index + 1, onSuccess, onAllFailed);
            };
            document.head.appendChild(s);
        }

        function initQuill() {
            console.log('=== 开始初始化 Quill 编辑器 ===');
            var editorElement = document.getElementById('editor');
            if (!editorElement) {
                console.error('Quill 编辑器容器 #editor 未找到');
                return;
            }

            // 检查 Quill 库是否已加载（可能从 head 中同步加载成功）
            if (typeof Quill !== 'undefined') {
                console.log('Quill 已在 head 中加载');
                doInitQuill(editorElement);
                return;
            }

            // 动态加载 Quill JS，按优先级尝试多个 CDN
            loadScriptWithFallback(QUILL_CDNS, 0,
                function() { doInitQuill(editorElement); },
                function() {
                    console.error('所有 Quill CDN 均加载失败，使用纯文本编辑器');
                    editorElement.innerHTML = '<textarea name="content" id="fallbackEditor" style="width:100%;min-height:400px;padding:10px;border:1px solid #ddd;border-radius:5px;font-size:14px;font-family:inherit;" placeholder="在这里编写文章内容...">' + (document.getElementById('contentInput').value || '') + '</textarea>';
                    // 确保表单提交也能获取 textarea 内容
                    var form = document.querySelector('form');
                    if (form) {
                        form.addEventListener('submit', function() {
                            var fb = document.getElementById('fallbackEditor');
                            if (fb) document.getElementById('contentInput').value = fb.value;
                        });
                    }
                    showNotification('富文本编辑器加载失败，已切换为纯文本模式', 'error');
                }
            );
        }

        function doInitQuill(editorElement) {
                    
            console.log('✓ Quill 库已加载');
                    
            // 先获取现有内容（在初始化前）
            var existingContent = document.getElementById('contentInput').value;
            console.log('现有内容长度:', existingContent ? existingContent.length : 0);
                    
            try {
                // 初始化 Quill 编辑器（不要清空容器，Quill 会自动处理）
                quill = new Quill('#editor', {
                    theme: 'snow',
                    formats: [
                        'header', 'bold', 'italic', 'underline', 'strike',
                        'color', 'background', 'list', 'bullet', 'align',
                        'link', 'image', 'blockquote', 'code-block',
                        'size'
                    ],
                    modules: {
                        toolbar: [
                            [{ 'header': [1, 2, 3, false] }],
                            [{ 'size': ['small', false, 'large', 'huge'] }],
                            ['bold', 'italic', 'underline', 'strike'],
                            [{ 'color': [] }, { 'background': [] }],
                            [{ 'list': 'ordered'}, { 'list': 'bullet' }],
                            [{ 'align': [] }],
                            ['link', 'image'],
                            ['blockquote', 'code-block'],
                            ['clean']
                        ]
                    },
                    placeholder: '在这里编写文章内容...'
                });
                        
                console.log('✓ Quill 编辑器初始化成功');
                console.log('编辑器实例:', quill);
                
                // 翻译下拉菜单选项的函数
                function translateDropdown(selector, translations) {
                    var select = document.querySelector(selector);
                    if (select) {
                        var options = select.querySelectorAll('option');
                        options.forEach(function(option) {
                            var value = option.value;
                            if (translations.hasOwnProperty(value)) {
                                option.textContent = translations[value];
                            }
                        });
                    }
                }
                
                // 定义翻译映射
                var sizeTranslations = {
                    'small': '小',
                    '': '正常',
                    'large': '大',
                    'huge': '超大'
                };
                
                var headerTranslations = {
                    '1': '标题 1',
                    '2': '标题 2',
                    '3': '标题 3',
                    '': '正文'
                };
                
                // 立即翻译一次
                setTimeout(function() {
                    translateDropdown('.ql-size select', sizeTranslations);
                    translateDropdown('.ql-header select', headerTranslations);
                    translateToolbarTooltips();
                    console.log('✓ 下拉菜单已翻译为中文');
                    
                    // 使用 MutationObserver 监听 DOM 变化，确保持续中文化
                    var observer = new MutationObserver(function(mutations) {
                        mutations.forEach(function(mutation) {
                            if (mutation.addedNodes.length > 0) {
                                translateToolbarTooltips();
                            }
                        });
                    });
                    
                    var toolbarElement = document.querySelector('.ql-toolbar');
                    if (toolbarElement) {
                        observer.observe(toolbarElement, { childList: true, subtree: true });
                        console.log('✓ 已启动 DOM 监听，确保持续中文化');
                    }
                }, 500);
                
                // 翻译工具栏按钮的 tooltip
                function translateToolbarTooltips() {
                    var tooltipMap = {
                        'ql-bold': '粗体',
                        'ql-italic': '斜体',
                        'ql-underline': '下划线',
                        'ql-strike': '删除线',
                        'ql-link': '插入链接',
                        'ql-image': '插入图片',
                        'ql-blockquote': '引用',
                        'ql-code-block': '代码块',
                        'ql-list': '列表',
                        'ql-align': '对齐方式',
                        'ql-color': '字体颜色',
                        'ql-background': '背景颜色',
                        'ql-clean': '清除格式'
                    };
                    
                    for (var className in tooltipMap) {
                        var buttons = document.querySelectorAll('.' + className);
                        buttons.forEach(function(button) {
                            button.setAttribute('title', tooltipMap[className]);
                        });
                    }
                }
                
                // 监听点击事件，当用户点击下拉按钮时翻译
                setTimeout(function() {
                    var sizeButton = document.querySelector('.ql-size');
                    var headerButton = document.querySelector('.ql-header');
                    
                    if (sizeButton) {
                        sizeButton.addEventListener('click', function() {
                            setTimeout(function() {
                                translateDropdown('.ql-size select', sizeTranslations);
                            }, 50);
                        });
                    }
                    
                    if (headerButton) {
                        headerButton.addEventListener('click', function() {
                            setTimeout(function() {
                                translateDropdown('.ql-header select', headerTranslations);
                            }, 50);
                        });
                    }
                }, 500);
                        
                // 如果有现有内容，使用 Quill API 加载到编辑器中
                if (existingContent) {
                    console.log('加载现有内容到编辑器');
                    // 使用 Quill 的 clipboard.dangerouslyPasteHTML 方法，更安全
                    quill.clipboard.dangerouslyPasteHTML(existingContent);
                    console.log('✓ 内容加载成功');
                }
                
                // 自定义图片上传处理器：点击图片按钮时弹出文件选择框
                function imageHandler() {
                    var input = document.createElement('input');
                    input.setAttribute('type', 'file');
                    input.setAttribute('accept', 'image/png,image/jpeg,image/gif,image/webp');
                    input.click();
                    
                    input.onchange = function() {
                        var file = input.files[0];
                        if (!file) return;
                        
                        // 验证文件大小（最大5MB）
                        if (file.size > 5 * 1024 * 1024) {
                            alert('图片大小不能超过5MB');
                            return;
                        }
                        
                        var formData = new FormData();
                        formData.append('image', file);
                        
                        // 添加 CSRF token
                        var csrfToken = document.querySelector('input[name="csrf_token"]');
                        if (csrfToken) {
                            formData.append('csrf_token', csrfToken.value);
                        }
                        
                        // 显示上传提示
                        var range = quill.getSelection(true);
                        quill.insertText(range.index, '正在上传图片...');
                        quill.disable();
                        
                        fetch('/admin/api/upload-image', {
                            method: 'POST',
                            body: formData
                        })
                        .then(function(response) { return response.json(); })
                        .then(function(result) {
                            quill.enable();
                            // 删除上传提示文字
                            quill.deleteText(range.index, 8);
                            if (result.success) {
                                // 插入图片到编辑器，使用服务器返回的文件名构造URL
                                var imageUrl = '/uploads/images/' + result.filename;
                                quill.insertEmbed(range.index, 'image', imageUrl);
                                quill.setSelection(range.index + 1);
                            } else {
                                alert('图片上传失败：' + (result.error || '未知错误'));
                            }
                        })
                        .catch(function(error) {
                            quill.enable();
                            quill.deleteText(range.index, 8);
                            alert('图片上传失败，请重试');
                            console.error('Upload error:', error);
                        });
                    };
                }
                
                // 注册自定义图片处理器
                var toolbar = quill.getModule('toolbar');
                toolbar.addHandler('image', imageHandler);
                console.log('✓ 自定义图片上传处理器已注册');
                        
                // 表单提交前将 Quill 内容复制到隐藏字段
                var form = document.querySelector('form');
                if (form) {
                    form.addEventListener('submit', function() {
                        document.getElementById('contentInput').value = quill.root.innerHTML;
                        console.log('已保存富文本内容');
                    });
                }
            } catch (error) {
                console.error('❌ Quill 初始化失败:', error);
                editorElement.innerHTML = '<p style="color: red; text-align: center; padding: 50px;">❌ 编辑器初始化失败：' + error.message + '</p>';
            }
        }
        
        // 编辑器切换功能（全局函数，必须在 DOMContentLoaded 之前定义）
        window.switchEditor = function(type) {
            console.log('switchEditor 被调用，type =', type);
            
            var richArea = document.getElementById('richEditorArea');
            var fileArea = document.getElementById('fileUploadArea');
            
            if (!richArea || !fileArea) {
                console.error('编辑器区域元素未找到！');
                console.log('richArea:', richArea);
                console.log('fileArea:', fileArea);
                return;
            }
            
            console.log('richArea 当前 display:', richArea.style.display);
            console.log('fileArea 当前 display:', fileArea.style.display);
            
            // 更新单选按钮样式
            var radios = document.querySelectorAll('input[name="post_type"]');
            radios.forEach(function(radio) {
                var label = radio.parentElement;
                if (radio.value === type) {
                    label.style.borderColor = '#4a90e2';
                    label.style.background = '#f0f7ff';
                } else {
                    label.style.borderColor = '#ddd';
                    label.style.background = 'white';
                }
            });
            
            if (type === 'rich') {
                console.log('显示富文本编辑器，隐藏文件上传');
                richArea.style.display = 'block';
                fileArea.style.display = 'none';
            } else {
                console.log('显示文件上传，隐藏富文本编辑器');
                richArea.style.display = 'none';
                fileArea.style.display = 'block';
            }
            
            console.log('切换后 - richArea display:', richArea.style.display);
            console.log('切换后 - fileArea display:', fileArea.style.display);
        };
        
        // 确保页面加载时正确显示默认编辑器
        function initEditorDisplay() {
            console.log('初始化编辑器显示状态...');
            var defaultType = document.querySelector('input[name="post_type"]:checked');
            if (defaultType) {
                console.log('默认选中的类型:', defaultType.value);
                var editorType = defaultType.value === 'rich_text' ? 'rich' : 'file';
                console.log('将调用 switchEditor("' + editorType + '")');
                switchEditor(editorType);
            } else {
                console.error('未找到选中的文章类型单选按钮！');
            }
        }
        
        // 在 DOM 加载完成后立即执行
        if (document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', function() {
                console.log('DOM 加载完成，初始化编辑器');
                initEditorDisplay();
                initQuill();
            });
        } else {
            console.log('DOM 已加载，立即初始化');
            initEditorDisplay();
            initQuill();
        }
        
        // 封面图片选择功能
        function toggleImageSelector() {
            var selector = document.getElementById('imageSelector');
            if (selector.style.display === 'none') {
                selector.style.display = 'block';
                loadUploadedImages();
            } else {
                selector.style.display = 'none';
            }
        }
        
        function loadUploadedImages() {
            fetch('/admin/api/images')
                .then(function(response) { return response.json(); })
                .then(function(images) {
                    var grid = document.getElementById('imageGrid');
                    grid.innerHTML = '';
                    images.forEach(function(img) {
                        var div = document.createElement('div');
                        div.style.cssText = 'cursor: pointer; border: 2px solid #ddd; border-radius: 5px; overflow: hidden; transition: border-color 0.2s;';
                        div.innerHTML = '<img src="/uploads/images/' + img + '" style="width: 100%; height: 80px; object-fit: cover;">';
                        div.onmouseover = function() { this.style.borderColor = '#4a90e2'; };
                        div.onmouseout = function() { this.style.borderColor = '#ddd'; };
                        div.onclick = function() {
                            document.getElementById('cover_image').value = img;
                            document.getElementById('coverPreview').innerHTML = '<p style="color: #666;">当前封面: <img src="/uploads/images/' + img + '" style="max-width: 200px; border-radius: 5px;"></p>';
                            document.getElementById('imageSelector').style.display = 'none';
                        };
                        grid.appendChild(div);
                    });
                    if (images.length === 0) {
                        grid.innerHTML = '<p style="color: #999; grid-column: 1 / -1;">暂无已上传图片</p>';
                    }
                });
        }
        
        // 当选择文件上传封面时，更新预览
        document.getElementById('cover_image_file').addEventListener('change', function() {
            if (this.files && this.files[0]) {
                var reader = new FileReader();
                reader.onload = function(e) {
                    document.getElementById('coverPreview').innerHTML = '<p style="color: #666;">当前封面: <img src="' + e.target.result + '" style="max-width: 200px; border-radius: 5px;"></p>';
                };
                reader.readAsDataURL(this.files[0]);
                // 清空已选择图片名称，因为新上传会覆盖
                document.getElementById('cover_image').value = '';
            }
        });
        
        // 文档上传功能
        function uploadDocument(input) {
            var file = input.files[0];
            if (!file) return;
                    
            var statusDiv = document.getElementById('uploadStatus');
            statusDiv.innerHTML = '<p style="color: #4a90e2;"> 正在上传...</p>';
                    
            var formData = new FormData();
            formData.append('document', file);
                    
            // 添加 CSRF token
            var csrfToken = document.querySelector('input[name="csrf_token"]');
            if (csrfToken) {
                formData.append('csrf_token', csrfToken.value);
            }
                    
            fetch('/admin/api/upload-document', {
                method: 'POST',
                body: formData
            })
            .then(response => {
                if (!response.ok) {
                    throw new Error('HTTP error! status: ' + response.status);
                }
                return response.json();
            })
            .then(data => {
                if (data.success) {
                    document.getElementById('filePathInput').value = data.filename;
                    document.getElementById('fileTypeInput').value = data.file_type;
                    statusDiv.innerHTML = '<p style="color: #28a745;">✅ 文件上传成功：' + file.name + '</p>';
                } else {
                    statusDiv.innerHTML = '<p style="color: #dc3545;">❌ 上传失败：' + data.error + '</p>';
                }
            })
            .catch(err => {
                statusDiv.innerHTML = '<p style="color: #dc3545;">❌ 网络错误，请重试</p>';
                console.error('Upload error:', err);
            });
        }
        
        // 打赏二维码上传功能
        function uploadQRCode(type) {
            currentQRType = type;
            document.getElementById('qrcodeUploadInput').click();
        }
        
        function handleQRCodeUpload(input) {
            var file = input.files[0];
            if (!file) return;
            
            // 验证文件类型
            if (!file.type.startsWith('image/')) {
                alert('请上传图片文件！');
                return;
            }
            
            var formData = new FormData();
            formData.append('qrcode', file);
            
            // 添加 CSRF token
            var csrfToken = document.querySelector('input[name="csrf_token"]');
            if (csrfToken) {
                formData.append('csrf_token', csrfToken.value);
            }
            
            fetch('/admin/api/upload-qrcode', {
                method: 'POST',
                body: formData
            })
            .then(response => {
                if (!response.ok) {
                    throw new Error('HTTP error! status: ' + response.status);
                }
                return response.json();
            })
            .then(data => {
                if (data.success) {
                    var inputId = currentQRType === 'wechat' ? 'wechat_qrcode' : 'alipay_qrcode';
                    var previewId = currentQRType === 'wechat' ? 'wechat_preview' : 'alipay_preview';
                    
                    document.getElementById(inputId).value = data.path;
                    document.getElementById(previewId).innerHTML = '<img src="' + data.path + '" style="max-width: 200px; border-radius: 5px; box-shadow: 0 2px 4px rgba(0,0,0,0.1);">';
                    
                    alert('✅ 二维码上传成功！');
                } else {
                    alert('❌ 上传失败：' + data.error);
                }
            })
            .catch(err => {
                alert('❌ 网络错误，请重试');
                console.error('QR code upload error:', err);
            });
        }
        
        // 预览已有的二维码
        window.addEventListener('load', function() {
            var wechatQR = document.getElementById('wechat_qrcode').value;
            var alipayQR = document.getElementById('alipay_qrcode').value;
            
            if (wechatQR) {
                document.getElementById('wechat_preview').innerHTML = '<img src="' + wechatQR + '" style="max-width: 200px; border-radius: 5px; box-shadow: 0 2px 4px rgba(0,0,0,0.1);">';
            }
            if (alipayQR) {
                document.getElementById('alipay_preview').innerHTML = '<img src="' + alipayQR + '" style="max-width: 200px; border-radius: 5px; box-shadow: 0 2px 4px rgba(0,0,0,0.1);">';
            }
        });
        
        // 已清理：insertTemplate (Quill editor 不需要)
        
        // 已清理：拖拽上传 IIFE (Quill editor 不需要)
        
        // 已清理：doWrap, doInsertImage, doUploadImage (Quill editor 不需要)
        // 已清理：旧的 textarea 自动保存 (Quill editor 不需要)
    </script>
</body>
</html>
'''

# 关于页面模板
ABOUT_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>关于我 - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
</head>
<body>
    <nav class="navbar">
        <div class="container">
            <a href="/" class="logo">{{ config.SITE_NAME }}</a>
            <div class="nav-links">
                <a href="/">首页</a>
                <a href="/about" style="color: #4a90e2;">关于我</a>
                {% if session.get('admin_logged_in') %}
                    <a href="/admin">后台管理</a>
                    <a href="/admin/logout">退出</a>
                {% else %}
                    <a href="/admin/login">管理员登录</a>
                {% endif %}
            </div>
        </div>
    </nav>

    <div class="container">
        <div class="card">
            <h1 style="margin-bottom: 20px; padding-bottom: 15px; border-bottom: 2px solid #4a90e2;">👤 关于我</h1>
            <div class="markdown-body">
                <h2>欢迎来到我的博客！</h2>
                <p>这是一个使用 Flask 构建的个人博客系统。</p>
                
                <h3>技术栈</h3>
                <ul>
                    <li><strong>后端：</strong>Python Flask</li>
                    <li><strong>前端：</strong>HTML5 + CSS3 + JavaScript</li>
                    <li><strong>数据存储：</strong>JSON 文件</li>
                    <li><strong>Markdown：</strong>marked.js + CodeHilite</li>
                </ul>
                
                <h3>功能特点</h3>
                <ul>
                    <li>✅ Markdown 编辑器（支持实时预览）</li>
                    <li>✅ 评论系统（支持楼中楼回复）</li>
                    <li>✅ 文章分类管理</li>
                    <li>✅ 图片上传</li>
                    <li>✅ 验证码登录</li>
                    <li>✅ SEO 优化</li>
                    <li>✅ 响应式设计</li>
                </ul>
                
                <h3>联系方式</h3>
                <p>如有任何问题或建议，欢迎通过评论区留言。</p>
            </div>
        </div>
    </div>
</body>
</html>
'''

# 搜索结果模板
SEARCH_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>搜索: {{ query }} - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
</head>
<body>
    <nav class="navbar">
        <div class="container">
            <a href="/" class="logo">{{ config.SITE_NAME }}</a>
            <div class="nav-links">
                <a href="/">首页</a>
                <a href="/about">关于我</a>
                {% if session.get('admin_logged_in') %}
                    <a href="/admin">后台管理</a>
                    <a href="/admin/logout">退出</a>
                {% else %}
                    <a href="/admin/login">管理员登录</a>
                {% endif %}
            </div>
        </div>
    </nav>

    <div class="container">
        <div class="card">
            <h1 style="margin-bottom: 20px;">🔍 搜索结果</h1>
            <p style="color: #666; margin-bottom: 20px;">
                搜索关键词：<strong style="color: #4a90e2;">{{ query }}</strong> | 
                共找到 <strong>{{ total }}</strong> 篇文章
            </p>
            
            {% if results %}
                {% for result in results %}
                <div style="padding: 15px; margin-bottom: 15px; background: #f8f9fa; border-radius: 8px; border-left: 4px solid #4a90e2;">
                    <h3 style="margin-bottom: 10px;">
                        <a href="/post/{{ result.post.id }}" style="text-decoration: none; color: #333;">
                            {{ result.post.title }}
                        </a>
                    </h3>
                    <p style="color: #666; font-size: 14px; margin-bottom: 8px;">
                        <span>📁 {{ get_category_name(result.post.category_id) }}</span> |
                        <span>\U0001f441\ufe0f {{ result.post.view_count }} \u6b21\u9605\u8bfb</span> |
                        <span>🕒 {{ result.post.created_at[:10] }}</span>
                    </p>
                    <p style="color: #999; font-size: 13px;">
                        {{ html_summary(result.post.content, 200) }}
                    </p>
                </div>
                {% endfor %}
            {% else %}
                <p style="text-align: center; color: #999; padding: 40px;">
                    没有找到相关文章，换个关键词试试？
                </p>
            {% endif %}
            
            <a href="/" class="btn btn-secondary" style="margin-top: 20px;">← 返回首页</a>
        </div>
    </div>
</body>
</html>
'''

# 归档页面模板
ARCHIVE_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>文章归档 - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
</head>
<body>
    <nav class="navbar">
        <div class="container">
            <a href="/" class="logo">{{ config.SITE_NAME }}</a>
            <div class="nav-links">
                <a href="/">首页</a>
                <a href="/about">关于我</a>
                <a href="/archive" style="color: #4a90e2;">归档</a>
                {% if session.get('admin_logged_in') %}
                    <a href="/admin">后台管理</a>
                    <a href="/admin/logout">退出</a>
                {% else %}
                    <a href="/admin/login">管理员登录</a>
                {% endif %}
            </div>
        </div>
    </nav>

    <div class="container">
        <div class="card">
            <h1 style="margin-bottom: 20px; padding-bottom: 15px; border-bottom: 2px solid #4a90e2;">
                📅 文章归档
            </h1>
            <p style="color: #666; margin-bottom: 30px;">共 {{ total_posts }} 篇文章</p>
            
            {% for year_month, posts_in_month in archive_data.items() %}
            <div style="margin-bottom: 30px;">
                <h2 style="font-size: 20px; color: #4a90e2; margin-bottom: 15px; padding-bottom: 10px; border-bottom: 1px solid #eee;">
                    {{ year_month }} ({{ posts_in_month|length }} 篇)
                </h2>
                <ul style="list-style: none; padding: 0;">
                    {% for post in posts_in_month %}
                    <li style="padding: 10px 0; border-bottom: 1px dashed #eee;">
                        <a href="/post/{{ post.id }}" style="text-decoration: none; color: #333;">
                            <span style="display: inline-block; width: 50px; color: #999;">{{ post.created_at[8:10] }}日</span>
                            {{ post.title }}
                        </a>
                        <span style="float: right; color: #999; font-size: 12px;">\U0001f441\ufe0f {{ post.view_count }}</span>
                    </li>
                    {% endfor %}
                </ul>
            </div>
            {% endfor %}
        </div>
    </div>
</body>
</html>
'''

# 管理统计页面模板
ADMIN_STATS_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>统计分析 - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
</head>
<body>
    <nav class="navbar">
        <div class="container">
            <a href="/" class="logo">{{ config.SITE_NAME }}</a>
            <div class="nav-links">
                <a href="/admin">控制面板</a>
                <a href="/admin/posts/new" class="btn" style="background: linear-gradient(135deg, #667eea 0%, #764ba2 100%); color: white; padding: 8px 16px;">✍️ 快捷写作</a>
                <a href="/admin/posts">文章管理</a>
                <a href="/admin/stats">统计分析</a>
                <a href="/admin/settings">系统设置</a>
                <a href="/admin/change-password">修改密码</a>
                <a href="/admin/logout">退出</a>
            </div>
        </div>
    </nav>

    <div class="container">
        <h1 style="margin-bottom: 30px;">📊 统计分析</h1>
        
        <!-- 概览卡片 -->
        <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 20px; margin-bottom: 30px;">
            <div class="card" style="text-align: center;">
                <div style="font-size: 36px; color: #4a90e2; font-weight: bold;">{{ total_posts }}</div>
                <div style="color: #666; margin-top: 10px;">文章总数</div>
            </div>
            <div class="card" style="text-align: center;">
                <div style="font-size: 36px; color: #28a745; font-weight: bold;">{{ total_comments }}</div>
                <div style="color: #666; margin-top: 10px;">评论总数</div>
            </div>
            <div class="card" style="text-align: center;">
                <div style="font-size: 36px; color: #ffc107; font-weight: bold;">{{ total_categories }}</div>
                <div style="color: #666; margin-top: 10px;">分类数量</div>
            </div>
        </div>
        
        <!-- 分类统计 -->
        <div class="card" style="margin-bottom: 20px;">
            <h3 style="margin-bottom: 15px;">📁 分类统计</h3>
            {% for category, count in category_stats.items() %}
            <div style="display: flex; justify-content: space-between; padding: 10px 0; border-bottom: 1px solid #eee;">
                <span>{{ category }}</span>
                <span style="color: #4a90e2; font-weight: bold;">{{ count }} 篇</span>
            </div>
            {% endfor %}
        </div>
        
        <!-- 月度统计 -->
        <div class="card" style="margin-bottom: 20px;">
            <h3 style="margin-bottom: 15px;">📅 月度发文统计</h3>
            {% for month, count in monthly_stats.items() %}
            <div style="display: flex; justify-content: space-between; padding: 10px 0; border-bottom: 1px solid #eee;">
                <span>{{ month }}</span>
                <span style="color: #28a745; font-weight: bold;">{{ count }} 篇</span>
            </div>
            {% endfor %}
        </div>
        
        <!-- 热门评论文章 -->
        <div class="card">
            <h3 style="margin-bottom: 15px;">💬 热门评论文章 TOP 5</h3>
            {% for post in top_posts %}
            <div style="padding: 10px 0; border-bottom: 1px solid #eee;">
                <a href="/post/{{ post.id }}" style="text-decoration: none; color: #333;">
                    {{ post.title }}
                </a>
            </div>
            {% endfor %}
        </div>
    </div>
</body>
</html>
'''

# 修改密码模板
CHANGE_PASSWORD_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>修改密码 - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
</head>
<body>
    <nav class="navbar">
        <div class="container">
            <a href="/" class="logo">{{ config.SITE_NAME }}</a>
            <div class="nav-links">
                <a href="/admin">控制面板</a>
                <a href="/admin/posts">文章管理</a>
                <a href="/admin/settings">系统设置</a>
                <a href="/admin/logout">退出</a>
            </div>
        </div>
    </nav>

    <div class="container">
        <div class="card" style="max-width: 500px; margin: 50px auto;">
            <h2 style="margin-bottom: 20px; padding-bottom: 15px; border-bottom: 2px solid #4a90e2;">
                🔐 修改管理员密码
            </h2>
            
            <form method="POST">
                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                <div class="form-group">
                    <label for="old_password">原密码</label>
                    <input type="password" id="old_password" name="old_password" required 
                           placeholder="请输入原密码">
                </div>
                
                <div class="form-group">
                    <label for="new_password">新密码</label>
                    <input type="password" id="new_password" name="new_password" required 
                           placeholder="至少6位字符" minlength="6">
                </div>
                
                <div class="form-group">
                    <label for="confirm_password">确认新密码</label>
                    <input type="password" id="confirm_password" name="confirm_password" required 
                           placeholder="再次输入新密码">
                </div>
                
                <button type="submit" class="btn" style="width: 100%;">确认修改</button>
            </form>
            
            <div style="margin-top: 20px; text-align: center;">
                <a href="/admin" style="color: #4a90e2;">返回控制面板</a>
            </div>
        </div>
    </div>
</body>
</html>
'''

# 系统设置模板
ADMIN_SETTINGS_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>系统设置 - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
</head>
<body>
    <!-- 导航栏 -->
    <nav class="navbar">
        <div class="container">
            <a href="/admin" class="logo">{{ config.SITE_NAME }}  后台管理</a>
            <div class="nav-links">
                <a href="/admin">控制面板</a>
                <a href="/admin/posts">文章管理</a>
                <a href="/admin/settings" style="color: #4a90e2; font-weight: bold;">系统设置</a>
                <a href="/admin/logout">退出</a>
            </div>
        </div>
    </nav>

    <div class="container">
        <div class="card" style="max-width: 800px; margin: 30px auto;">
            <h2 style="margin-bottom: 20px; padding-bottom: 15px; border-bottom: 2px solid #4a90e2;">
                ⚙️ 系统设置
            </h2>
            
            {% with messages = get_flashed_messages(with_categories=true) %}
                {% if messages %}
                    {% for category, message in messages %}
                        <div class="alert alert-{{ category }}" style="padding: 12px; margin-bottom: 15px; border-radius: 5px; background: {% if category == 'success' %}#d4edda{% else %}#f8d7da{% endif %}; color: {% if category == 'success' %}#155724{% else %}#721c24{% endif %};">
                            {{ message }}
                        </div>
                    {% endfor %}
                {% endif %}
            {% endwith %}
            
            <form method="POST">
                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                <div class="form-group">
                    <label for="site_name">网站名称</label>
                    <input type="text" id="site_name" name="site_name" value="{{ config.SITE_NAME }}" required>
                    <small style="color: #999;">显示在浏览器标签页和导航栏中</small>
                </div>
                
                <div class="form-group">
                    <label for="site_description">网站描述</label>
                    <textarea id="site_description" name="site_description" rows="3">{{ config.SITE_DESCRIPTION }}</textarea>
                    <small style="color: #999;">用于 SEO 优化和首页介绍</small>
                </div>
                
                <div class="form-group">
                    <label for="author_name">作者名称</label>
                    <input type="text" id="author_name" name="author_name" value="{{ config.AUTHOR_NAME }}">
                </div>
                
                <div class="form-group">
                    <label for="personal_homepage">个人主页链接</label>
                    <input type="url" id="personal_homepage" name="personal_homepage" value="{{ config.PERSONAL_HOMEPAGE }}" placeholder="https://example.com">
                    <small style="color: #999;">关于我页面的链接</small>
                </div>
                
                <hr style="margin: 25px 0; border: none; border-top: 1px solid #eee;">
                
                <h3 style="margin-bottom: 15px;">💰 打赏功能设置</h3>
                
                <div class="form-group">
                    <label style="display: flex; align-items: center; cursor: pointer;">
                        <input type="checkbox" name="tip_enabled" {% if config.TIP_ENABLED %}checked{% endif %} style="margin-right: 10px; width: auto;">
                        启用打赏功能
                    </label>
                </div>
                
                <div class="form-group">
                    <label for="wechat_qrcode">💚 微信打赏二维码</label>
                    <div style="display: flex; gap: 10px; align-items: center;">
                        <input type="text" id="wechat_qrcode" name="wechat_qrcode" value="{{ tip_config.wechat_qrcode or '' }}" placeholder="/uploads/images/wechat.png" style="flex: 1;">
                        <button type="button" onclick="uploadQRCode('wechat')" class="btn" style="background: #07c160; color: white; padding: 8px 15px;">📤 上传图片</button>
                    </div>
                    <small style="color: #999;">上传微信收款码图片（建议尺寸：500x500像素）</small>
                    <div id="wechat_preview" style="margin-top: 10px;"></div>
                </div>
                
                <div class="form-group">
                    <label for="alipay_qrcode">💙 支付宝打赏二维码</label>
                    <div style="display: flex; gap: 10px; align-items: center;">
                        <input type="text" id="alipay_qrcode" name="alipay_qrcode" value="{{ tip_config.alipay_qrcode or '' }}" placeholder="/uploads/images/alipay.png" style="flex: 1;">
                        <button type="button" onclick="uploadQRCode('alipay')" class="btn" style="background: #1677ff; color: white; padding: 8px 15px;">📤 上传图片</button>
                    </div>
                    <small style="color: #999;">上传支付宝收款码图片（建议尺寸：500x500像素）</small>
                    <div id="alipay_preview" style="margin-top: 10px;"></div>
                </div>
                
                <div style="margin-top: 25px; display: flex; gap: 10px;">
                    <button type="submit" class="btn btn-success">💾 保存设置</button>
                    <a href="/admin" class="btn btn-secondary">取消</a>
                </div>
            </form>
        </div>
    </div>
</body>
</html>
'''


# 分类管理模板
ADMIN_CATEGORIES_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>分类管理 - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
</head>
<body>
    <nav class="navbar">
        <div class="container">
            <a href="/admin" class="logo">返回管理面板</a>
            <div class="nav-links">
                <a href="/">前台首页</a>
                <a href="/admin/logout">退出登录</a>
            </div>
        </div>
    </nav>

    <div class="container">
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="alert alert-{{ category }}">{{ message }}</div>
                {% endfor %}
            {% endif %}
        {% endwith %}

        <div class="card">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 20px;">
                <h2 style="margin: 0;">📁 分类管理</h2>
            </div>

            <!-- 新建分类 -->
            <form method="POST" action="/admin/categories/new" style="margin-bottom: 30px; display: flex; gap: 10px; align-items: flex-end;">
                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                <div class="form-group" style="margin-bottom: 0; flex: 1;">
                    <label for="name">分类名称</label>
                    <input type="text" id="name" name="name" required placeholder="请输入分类名称">
                </div>
                <button type="submit" class="btn btn-success">+ 新建分类</button>
            </form>

            <!-- 分类列表 -->
            <table style="width: 100%; border-collapse: collapse;">
                <thead>
                    <tr style="background: #f8f9fa; border-bottom: 2px solid #dee2e6;">
                        <th style="padding: 12px; text-align: left;">ID</th>
                        <th style="padding: 12px; text-align: left;">分类名称</th>
                        <th style="padding: 12px; text-align: center;">文章数量</th>
                        <th style="padding: 12px; text-align: center;">操作</th>
                    </tr>
                </thead>
                <tbody>
                    {% for cat in categories %}
                    <tr style="border-bottom: 1px solid #dee2e6;">
                        <td style="padding: 12px;">{{ cat.id }}</td>
                        <td style="padding: 12px;">{{ cat.name }}</td>
                        <td style="padding: 12px; text-align: center;">{{ posts | selectattr('category_id', 'equalto', cat.id) | list | length }}</td>
                        <td style="padding: 12px; text-align: center;">
                            <form method="POST" action="/admin/categories/{{ cat.id }}/delete" style="display: inline;" onsubmit="return confirm('确定要删除分类「{{ cat.name }}」吗？关联文章将移至未分类。')">
                                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                                <button type="submit" class="btn btn-danger" style="padding: 5px 10px; font-size: 12px;">删除</button>
                            </form>
                        </td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
            {% if not categories %}
                <p style="text-align: center; color: #999; padding: 30px;">暂无分类</p>
            {% endif %}
        </div>
    </div>
</body>
</html>
'''

# 评论管理模板
ADMIN_COMMENTS_TEMPLATE = '''
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>评论管理 - {{ config.SITE_NAME }}</title>
    ''' + BASE_CSS + '''
</head>
<body>
    <nav class="navbar">
        <div class="container">
            <a href="/admin" class="logo">返回管理面板</a>
            <div class="nav-links">
                <a href="/">前台首页</a>
                <a href="/admin/logout">退出登录</a>
            </div>
        </div>
    </nav>

    <div class="container">
        {% with messages = get_flashed_messages(with_categories=true) %}
            {% if messages %}
                {% for category, message in messages %}
                    <div class="alert alert-{{ category }}">{{ message }}</div>
                {% endfor %}
            {% endif %}
        {% endwith %}

        <!-- 评论管理 -->
        <div class="card">
            <h2 style="margin-bottom: 20px;">💬 评论管理 ({{ comments|length }})</h2>

            {% if comments %}
            <!-- 批量操作工具栏 -->
            <div style="margin-bottom: 15px; padding: 10px; background: #f8f9fa; border-radius: 5px; display: flex; justify-content: space-between; align-items: center;">
                <div style="display: flex; align-items: center; gap: 10px;">
                    <input type="checkbox" id="selectAll" onclick="toggleAll(this)" style="width: auto; margin: 0;">
                    <label for="selectAll" style="margin: 0; cursor: pointer;">全选</label>
                </div>
                <div style="display: flex; gap: 10px;">
                    <button type="button" onclick="batchAction('approve')" class="btn btn-success" style="padding: 5px 15px; font-size: 12px;">✅ 批量通过</button>
                    <button type="button" onclick="batchAction('delete')" class="btn btn-danger" style="padding: 5px 15px; font-size: 12px;">🗑️ 批量删除</button>
                </div>
            </div>
            
            <!-- 批量操作隐藏表单 -->
            <form id="batchForm" method="POST" action="/admin/comments/batch-action" style="display: none;">
                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                <input type="hidden" name="action" id="batchActionInput" value="">
                <div id="batchCheckboxes"></div>
            </form>
            
            <table style="width: 100%; border-collapse: collapse;">
                <thead>
                    <tr style="background: #f8f9fa; border-bottom: 2px solid #dee2e6;">
                        <th style="padding: 12px; width: 30px;"><input type="checkbox" id="selectAllHeader" onclick="toggleAll(this)"></th>
                        <th style="padding: 12px; text-align: left;">昵称</th>
                        <th style="padding: 12px; text-align: left;">评论内容</th>
                        <th style="padding: 12px; text-align: left;">所属文章</th>
                        <th style="padding: 12px; text-align: center;">状态</th>
                        <th style="padding: 12px; text-align: center;">时间</th>
                        <th style="padding: 12px; text-align: center;">操作</th>
                    </tr>
                </thead>
                <tbody>
                    {% for comment in comments %}
                    <tr style="border-bottom: 1px solid #dee2e6;">
                        <td style="padding: 12px;"><input type="checkbox" value="{{ comment.id }}" class="comment-checkbox" style="width: auto;"></td>
                        <td style="padding: 12px;">{{ comment.nickname | e }}</td>
                        <td style="padding: 12px; max-width: 300px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">{{ comment.content | e }}</td>
                        <td style="padding: 12px;">
                            {% set post = posts | selectattr('id', 'equalto', comment.post_id) | first %}
                            {% if post %}<a href="/post/{{ post.id }}" style="color: #4a90e2;">{{ post.title }}</a>{% else %}已删除{% endif %}
                        </td>
                        <td style="padding: 12px; text-align: center;">
                            {% if comment.approved %}
                                <span style="color: #28a745;">已通过</span>
                            {% else %}
                                <span style="color: #dc3545;">待审核</span>
                            {% endif %}
                        </td>
                        <td style="padding: 12px; text-align: center; font-size: 12px; color: #999;">{{ comment.created_at[:16] }}</td>
                        <td style="padding: 12px; text-align: center;">
                            {% if not comment.approved %}
                            <form method="POST" action="/admin/comments/{{ comment.id }}/approve" style="display: inline;">
                                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                                <button type="submit" class="btn btn-success" style="padding: 3px 8px; font-size: 12px;">通过</button>
                            </form>
                            {% endif %}
                            <form method="POST" action="/admin/comments/{{ comment.id }}/delete" style="display: inline;" onsubmit="return confirm('确定要删除这条评论吗？')">
                                <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
                                <button type="submit" class="btn btn-danger" style="padding: 3px 8px; font-size: 12px;">删除</button>
                            </form>
                        </td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
            {% else %}
                <p style="text-align: center; color: #999; padding: 40px;">暂无评论</p>
            {% endif %}
        </div>
    </div>

    <script>
        function toggleAll(source) {
            var checkboxes = document.querySelectorAll('.comment-checkbox');
            checkboxes.forEach(function(cb) { cb.checked = source.checked; });
        }
        function batchAction(action) {
            var checked = document.querySelectorAll('.comment-checkbox:checked');
            if (checked.length === 0) {
                alert('请先选择评论');
                return;
            }
            var actionText = action === 'approve' ? '通过' : '删除';
            if (!confirm('确定要批量' + actionText + ' ' + checked.length + ' 条评论吗？')) {
                return;
            }
            // 动态创建复选框并添加到隐藏表单
            var container = document.getElementById('batchCheckboxes');
            container.innerHTML = '';
            checked.forEach(function(cb) {
                var input = document.createElement('input');
                input.type = 'hidden';
                input.name = 'comment_ids';
                input.value = cb.value;
                container.appendChild(input);
            });
            document.getElementById('batchActionInput').value = action;
            document.getElementById('batchForm').submit();
        }
    </script>
</body>
</html>
'''

# ==================== 路由定义 ====================

@app.route('/')
def index():
    """首页"""
    page = request.args.get('page', 1, type=int)
    per_page = 10
    
    # 获取搜索关键词
    search_keyword = request.args.get('search', '').strip()
    
    # 获取分类筛选
    current_category = request.args.get('category', type=int)
    
    # 按时间倒序排列文章
    sorted_posts = sorted(posts, key=lambda x: x['created_at'], reverse=True)
    
    # 过滤已发布的文章
    sorted_posts = [p for p in sorted_posts if p.get('status', 'published') == 'published']
    
    # 搜索功能
    if search_keyword:
        clean_keyword = strip_markdown(search_keyword)
        sorted_posts = [
            p for p in sorted_posts
            if clean_keyword.lower() in p['title'].lower() or 
               clean_keyword.lower() in p['content'].lower()
        ]
    
    # 分类筛选
    if current_category:
        sorted_posts = [p for p in sorted_posts if p.get('category_id') == current_category]
    
    # 获取阅读排行榜（前5篇）
    top_posts = sorted(sorted_posts, key=lambda x: x.get('view_count', 0), reverse=True)[:5]
    
    # 分页
    total = len(sorted_posts)
    start = (page - 1) * per_page
    end = start + per_page
    paginated_posts = sorted_posts[start:end]
    
    return render_template_string(INDEX_TEMPLATE, 
                                 posts=paginated_posts,
                                 total=total,
                                 page=page,
                                 per_page=per_page,
                                 total_pages=max(1, (total + per_page - 1) // per_page),
                                 search_keyword=search_keyword,
                                 current_category=current_category,
                                 categories=categories,
                                 top_posts=top_posts,
                                 total_posts=total)

@app.route('/post/<int:post_id>')
def post_detail(post_id):
    """文章详情页"""
    post = next((p for p in posts if p['id'] == post_id), None)
    if not post:
        flash('文章不存在', 'danger')
        return redirect(url_for('index'))
    
    # 增加阅读量（IP冷却防刷机制）
    ip_address = request.remote_addr
    should_count, is_new_visitor = should_count_view(post_id, ip_address)
    
    if should_count:
        post['view_count'] = post.get('view_count', 0) + 1
        if is_new_visitor:
            # 可以在这里记录UV统计
            pass
        save_data()
    
    # 获取相关文章推荐（同分类的前3篇）
    related_posts = []
    if post.get('category_id'):
        same_category = [
            p for p in posts 
            if p['id'] != post_id and 
               p.get('category_id') == post['category_id'] and
               p.get('status', 'published') == 'published'
        ]
        related_posts = sorted(same_category, key=lambda x: x.get('view_count', 0), reverse=True)[:3]
    
    # 获取该文章的评论
    post_comments = [c for c in comments if c['post_id'] == post_id and c.get('approved', False)]
    
    # 构建评论树
    def build_comment_tree(comment_list):
        comment_map = {c['id']: {**c, 'children': []} for c in comment_list}
        root_comments = []
        for comment in comment_list:
            parent_id = comment.get('parent_id')
            if parent_id and parent_id in comment_map:
                comment_map[parent_id]['children'].append(comment_map[comment['id']])
            else:
                root_comments.append(comment_map[comment['id']])
        return root_comments
    
    comment_tree = build_comment_tree(post_comments)
    
    # 根据文章类型决定如何渲染内容
    post_type = post.get('post_type', 'rich_text')
    if post_type == 'file':
        # 文件类型文章，显示转换后的 HTML
        html_content = post.get('html_content', '')
        if not html_content and post.get('file_path'):
            # 如果还没有转换，实时转换
            full_path = os.path.join(app.config['UPLOAD_FOLDER'], 'documents', post['file_path'])
            file_type = post.get('file_type', '')
            
            if file_type in ['doc', 'docx']:
                html_content = convert_word_to_html(full_path)
            elif file_type == 'pdf':
                html_content = convert_pdf_to_html(full_path)
            elif file_type in ['ppt', 'pptx']:
                slide_info = convert_ppt_to_images(full_path, None)
                if slide_info:
                    html_content = f'<p>PPT 文件共 {len(slide_info)} 页</p>'
                else:
                    html_content = '<p>PPT 文件请下载后查看</p>'
            
            # 缓存转换结果
            post['html_content'] = html_content
            save_data()
        
        rendered_content = html_content
    else:
        # 富文本文章，直接显示 HTML（已清理）
        rendered_content = clean_html(post.get('content', ''))
    
    return render_template_string(POST_TEMPLATE, 
                                 post=post,
                                 post_comments=comment_tree,
                                 posts=posts,
                                 related_posts=related_posts,
                                 rendered_content=rendered_content,
                                 tip_config=tip_config,
                                 config=config)

@app.route('/admin/login', methods=['GET', 'POST'])
def admin_login():
    """管理员登录"""
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        captcha = request.form.get('captcha', '').upper()
        
        # 验证验证码
        session_captcha = session.get('captcha', '')
        if not session_captcha or captcha != session_captcha:
            flash('验证码错误', 'danger')
            return redirect(url_for('admin_login'))
        
        # 清除已使用的验证码
        session.pop('captcha', None)
        
        # 使用存储的密码哈希验证
        if username == admin_user['username'] and \
            hashlib.sha256(password.encode()).hexdigest() == admin_user['password_hash']:
            session['admin_logged_in'] = True
            session['admin_username'] = username  # 保存管理员用户名
            flash('登录成功！', 'success')
            return redirect(url_for('admin_dashboard'))
        else:
            flash('用户名或密码错误', 'danger')
    
    return render_template_string(LOGIN_TEMPLATE)

@app.route('/admin/captcha')
def admin_captcha():
    """生成验证码图片"""
    from PIL import Image, ImageDraw, ImageFont
    import random
    import io
    
    # 生成4位随机数字
    captcha_code = ''.join([str(random.randint(0, 9)) for _ in range(4)])
    
    # 保存到session（转大写）
    session['captcha'] = captcha_code.upper()
    
    # 创建图片
    width, height = 120, 40
    image = Image.new('RGB', (width, height), (255, 255, 255))
    draw = ImageDraw.Draw(image)
    
    # 尝试加载字体
    try:
        font = ImageFont.truetype("C:/Windows/Fonts/msyh.ttc", 28)
    except:
        try:
            font = ImageFont.truetype("C:/Windows/Fonts/arial.ttf", 28)
        except:
            font = ImageFont.load_default()
    
    # 绘制干扰线
    for _ in range(5):
        x1, y1 = random.randint(0, width), random.randint(0, height)
        x2, y2 = random.randint(0, width), random.randint(0, height)
        draw.line([(x1, y1), (x2, y2)], fill=(random.randint(0, 200), random.randint(0, 200), random.randint(0, 200)), width=1)
    
    # 绘制干扰点
    for _ in range(50):
        x, y = random.randint(0, width), random.randint(0, height)
        draw.point((x, y), fill=(random.randint(0, 255), random.randint(0, 255), random.randint(0, 255)))
    
    # 绘制验证码文字
    for i, char in enumerate(captcha_code):
        x = 15 + i * 25
        y = random.randint(5, 10)
        color = (random.randint(0, 150), random.randint(0, 150), random.randint(0, 150))
        draw.text((x, y), char, fill=color, font=font)
    
    # 保存到内存
    img_io = io.BytesIO()
    image.save(img_io, 'PNG')
    img_io.seek(0)
    
    from flask import send_file
    return send_file(img_io, mimetype='image/png')

@app.route('/admin/logout')
def admin_logout():
    """管理员登出"""
    session.clear()
    flash('已退出登录', 'info')
    return redirect(url_for('admin_login'))

def admin_required(f):
    """管理员权限装饰器"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if not session.get('admin_logged_in'):
            flash('请先登录', 'warning')
            return redirect(url_for('admin_login'))
        return f(*args, **kwargs)
    return decorated_function

@app.route('/admin')
@admin_required
def admin_dashboard():
    """管理面板首页"""
    total_views = sum(p.get('view_count', 0) for p in posts)
    return render_template_string(ADMIN_DASHBOARD_TEMPLATE,
                                 posts=posts,
                                 comments=comments,
                                 categories=categories,
                                 total_views=total_views)

@app.route('/admin/posts')
@admin_required
def admin_posts():
    """文章管理列表"""
    # 获取搜索关键词
    search_keyword = request.args.get('search', '').strip()
    
    sorted_posts = sorted(posts, key=lambda x: x['created_at'], reverse=True)
    
    # 搜索过滤
    if search_keyword:
        clean_keyword = strip_markdown(search_keyword)
        sorted_posts = [
            p for p in sorted_posts
            if clean_keyword.lower() in p['title'].lower()
        ]
    
    # 为每个文章添加 is_published 属性（兼容旧数据）
    for post in sorted_posts:
        post['is_published'] = post.get('status', 'published') == 'published'
    
    # 统计草稿数量
    drafts_count = len([p for p in posts if p.get('status', 'published') == 'draft'])
    
    return render_template_string(ADMIN_POSTS_TEMPLATE,
                                 posts=sorted_posts,
                                 categories=categories,
                                 search_keyword=search_keyword,
                                 drafts_count=drafts_count)

@app.route('/admin/posts/new', methods=['GET', 'POST'])
@app.route('/admin/posts/<int:post_id>/edit', methods=['GET', 'POST'])
@admin_required
@csrf_required
def admin_post_edit(post_id=None):
    """新建/编辑文章"""
    if request.method == 'POST':
        title = request.form.get('title', '').strip()
        content = request.form.get('content', '').strip()
        category_id = request.form.get('category_id', type=int)
        cover_image = request.form.get('cover_image', '').strip()
        action = request.form.get('action', 'publish')
        
        # 处理封面图片文件上传
        cover_file = request.files.get('cover_image_file')
        if cover_file and cover_file.filename:
            ext = cover_file.filename.rsplit('.', 1)[1].lower()
            if ext in ALLOWED_EXTENSIONS:
                filename = secure_filename(cover_file.filename)
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_')
                filename = timestamp + filename
                img_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'images')
                os.makedirs(img_dir, exist_ok=True)
                cover_file.save(os.path.join(img_dir, filename))
                cover_image = filename
        elif not cover_image and post_id:
            # 编辑文章时，如果没有上传新封面也没有选择已有图片，保留原有封面
            existing_post = next((p for p in posts if p['id'] == post_id), None)
            if existing_post and existing_post.get('cover_image'):
                cover_image = existing_post['cover_image']
        
        # 新增：文章类型和文件处理
        post_type = request.form.get('post_type', 'rich_text')  # rich_text 或 file
        file_path = request.form.get('file_path', '').strip()
        file_type = request.form.get('file_type', '').strip()
        
        if not title:
            flash('标题不能为空', 'danger')
            return redirect(request.url)
        
        # 如果是文件类型，必须上传文件
        if post_type == 'file' and not file_path:
            flash('请上传文件', 'danger')
            return redirect(request.url)
        
        # 如果是富文本类型，必须有内容
        if post_type == 'rich_text' and not content:
            flash('内容不能为空', 'danger')
            return redirect(request.url)
        
        if post_id:
            # 编辑现有文章
            post = next((p for p in posts if p['id'] == post_id), None)
            if post:
                post['title'] = title
                post['category_id'] = category_id
                post['cover_image'] = cover_image
                post['updated_at'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                post['post_type'] = post_type
                
                if post_type == 'file':
                    # 文件类型文章
                    old_file_path = post.get('file_path')
                    post['file_path'] = file_path
                    post['file_type'] = file_type
                    post['content'] = ''  # 文件类型文章内容留空
                    
                    # 仅当文件路径变更时重新转换 HTML
                    if file_path != old_file_path or not post.get('html_content'):
                        full_path = os.path.join(app.config['UPLOAD_FOLDER'], 'documents', file_path)
                        html_content = ''
                        
                        if file_type in ['doc', 'docx']:
                            html_content = convert_word_to_html(full_path)
                        elif file_type == 'pdf':
                            html_content = convert_pdf_to_html(full_path)
                        elif file_type in ['ppt', 'pptx']:
                            slide_info = convert_ppt_to_images(full_path, None)
                            if slide_info:
                                html_content = f'<p>PPT \u6587\u4ef6\u5171 {len(slide_info)} \u9875</p>'
                            else:
                                html_content = '<p>PPT \u6587\u4ef6\u8bf7\u4e0b\u8f7d\u540e\u67e5\u770b</p>'
                        
                        post['html_content'] = html_content
                else:
                    # 富文本文章
                    post['content'] = content
                    post['file_path'] = None
                    post['file_type'] = None
                    post['html_content'] = None
                
                if action == 'publish':
                    post['status'] = 'published'
                else:
                    post['status'] = 'draft'
                
                save_data()
                flash('文章更新成功！', 'success')
                return redirect(url_for('admin_posts'))
        else:
            # 新建文章
            new_post = {
                'id': max([p['id'] for p in posts], default=0) + 1,
                'title': title,
                'category_id': category_id,
                'cover_image': cover_image,
                'status': 'published' if action == 'publish' else 'draft',
                'view_count': 0,
                'created_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'updated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                'post_type': post_type,
                'file_path': None,
                'file_type': None,
                'html_content': None,
                'author': session.get('admin_username', '管理员')  # 自动设置作者为当前登录用户
            }
            
            if post_type == 'file':
                new_post['file_path'] = file_path
                new_post['file_type'] = file_type
                new_post['content'] = ''
                
                # 转换文件为 HTML
                full_path = os.path.join(app.config['UPLOAD_FOLDER'], 'documents', file_path)
                html_content = ''
                
                if file_type in ['doc', 'docx']:
                    html_content = convert_word_to_html(full_path)
                elif file_type == 'pdf':
                    html_content = convert_pdf_to_html(full_path)
                elif file_type in ['ppt', 'pptx']:
                    slide_info = convert_ppt_to_images(full_path, None)
                    if slide_info:
                        html_content = f'<p>PPT 文件共 {len(slide_info)} 页</p>'
                    else:
                        html_content = '<p>PPT 文件请下载后查看</p>'
                
                new_post['html_content'] = html_content
            else:
                new_post['content'] = content
            
            posts.append(new_post)
            save_data()
            flash('文章发布成功！', 'success')
            return redirect(url_for('admin_posts'))
    
    # GET请求
    if post_id:
        post = next((p for p in posts if p['id'] == post_id), None)
        if not post:
            flash('文章不存在', 'danger')
            return redirect(url_for('admin_posts'))
        # 为文章添加 is_published 属性（兼容旧数据）
        post['is_published'] = post.get('status', 'published') == 'published'
    else:
        post = None
    
    return render_template_string(ADMIN_POST_EDIT_TEMPLATE,
                                 post=post,
                                 categories=categories)

@app.route('/admin/posts/delete/<int:post_id>', methods=['POST'])
@admin_required
@csrf_required
def admin_post_delete(post_id):
    """删除文章"""
    global posts
    posts = [p for p in posts if p['id'] != post_id]
    # 同时删除相关评论
    global comments
    comments = [c for c in comments if c['post_id'] != post_id]
    save_data()
    flash('文章已删除', 'success')
    return redirect(url_for('admin_posts'))

@app.route('/admin/categories')
@admin_required
def admin_categories():
    """分类管理"""
    return render_template_string(ADMIN_CATEGORIES_TEMPLATE,
                                 categories=categories,
                                 posts=posts)

@app.route('/admin/categories/new', methods=['POST'])
@admin_required
@csrf_required
def admin_category_new():
    """新建分类"""
    name = request.form.get('name', '').strip()
    if name:
        new_category = {
            'id': max([c['id'] for c in categories], default=0) + 1,
            'name': name
        }
        categories.append(new_category)
        save_data()
        flash('分类创建成功！', 'success')
    return redirect(url_for('admin_categories'))

@app.route('/admin/categories/<int:category_id>/delete', methods=['POST'])
@admin_required
@csrf_required
def admin_category_delete(category_id):
    """删除分类"""
    global categories, posts
    
    # 将关联文章移到未分类
    for post in posts:
        if post['category_id'] == category_id:
            post['category_id'] = None
    
    categories = [c for c in categories if c['id'] != category_id]
    save_data()
    flash('分类已删除，关联文章已移至未分类', 'success')
    return redirect(url_for('admin_categories'))

@app.route('/admin/comments')
@admin_required
def admin_comments():
    """评论管理"""
    sorted_comments = sorted(comments, key=lambda x: x['created_at'], reverse=True)
    return render_template_string(ADMIN_COMMENTS_TEMPLATE,
                                 comments=sorted_comments,
                                 posts=posts)

@app.route('/admin/comments/<int:comment_id>/approve', methods=['POST'])
@admin_required
@csrf_required
def admin_comment_approve(comment_id):
    """通过评论"""
    comment = next((c for c in comments if c['id'] == comment_id), None)
    if comment:
        comment['approved'] = True
        save_data()
        flash('评论已通过', 'success')
    return redirect(url_for('admin_comments'))

@app.route('/admin/comments/<int:comment_id>/delete', methods=['POST'])
@admin_required
@csrf_required
def admin_comment_delete(comment_id):
    """删除评论"""
    global comments
    comments = [c for c in comments if c['id'] != comment_id]
    save_data()
    flash('评论已删除', 'success')
    return redirect(url_for('admin_comments'))

@app.route('/admin/settings', methods=['GET', 'POST'])
@admin_required
@csrf_required
def admin_settings():
    """系统设置"""
    if request.method == 'POST':
        config.SITE_NAME = request.form.get('site_name', '').strip() or config.SITE_NAME
        config.SITE_DESCRIPTION = request.form.get('site_description', '').strip() or config.SITE_DESCRIPTION
        config.AUTHOR_NAME = request.form.get('author_name', '').strip() or config.AUTHOR_NAME
        config.TIP_ENABLED = request.form.get('tip_enabled') == 'on'
        config.PERSONAL_HOMEPAGE = request.form.get('personal_homepage', '').strip() or config.PERSONAL_HOMEPAGE
        
        # 更新打赏二维码配置
        tip_config['enabled'] = config.TIP_ENABLED
        tip_config['wechat_qrcode'] = request.form.get('wechat_qrcode', '').strip() or tip_config.get('wechat_qrcode')
        tip_config['alipay_qrcode'] = request.form.get('alipay_qrcode', '').strip() or tip_config.get('alipay_qrcode')
        
        # 同步 Config 类
        config.TIP_ENABLED = tip_config['enabled']
        config.TIP_QRCODE = tip_config.get('wechat_qrcode') or tip_config.get('alipay_qrcode')
        
        save_data()
        flash('设置已保存', 'success')
        return redirect(url_for('admin_settings'))
    
    return render_template_string(ADMIN_SETTINGS_TEMPLATE,
                                 config=config,
                                 tip_config=tip_config)

@app.route('/admin/api/upload-qrcode', methods=['POST'])
@admin_required
@csrf_required
def upload_qrcode():
    """上传打赏二维码图片"""
    if 'qrcode' not in request.files:
        return jsonify({'success': False, 'error': '没有上传文件'}), 400
    
    file = request.files['qrcode']
    if file.filename == '':
        return jsonify({'success': False, 'error': '没有选择文件'}), 400
    
    # 验证文件类型
    allowed_image_types = {'png', 'jpg', 'jpeg', 'gif', 'webp'}
    if '.' in file.filename:
        ext = file.filename.rsplit('.', 1)[1].lower()
        if ext in allowed_image_types:
            # 安全：验证文件大小（限制为5MB）
            file.seek(0, 2)  # 移动到文件末尾
            file_size = file.tell()
            file.seek(0)  # 重置文件指针
            
            if file_size > 5 * 1024 * 1024:
                return jsonify({'success': False, 'error': '文件大小不能超过5MB'}), 400
            
            # 保存文件
            filename = secure_filename(file.filename)
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_')
            filename = timestamp + filename
            
            # 确保目录存在
            qrcode_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'qrcodes')
            os.makedirs(qrcode_dir, exist_ok=True)
            
            filepath = os.path.join(qrcode_dir, filename)
            file.save(filepath)
            
            # 返回访问路径
            path = f'/uploads/qrcodes/{filename}'
            return jsonify({
                'success': True,
                'path': path,
                'filename': filename
            })
    
    return jsonify({'success': False, 'error': '不支持的文件类型，请上传图片文件'}), 400

@app.route('/uploads/qrcodes/<path:filename>')
def uploaded_qrcode(filename):
    """提供上传的二维码文件"""
    # 防止路径遍历攻击
    if '..' in filename or filename.startswith('/'):
        return 'Invalid filename', 400
    
    # 只允许安全的文件扩展名
    allowed_image_types = {'png', 'jpg', 'jpeg', 'gif', 'webp'}
    if '.' not in filename or filename.rsplit('.', 1)[1].lower() not in allowed_image_types:
        return 'Invalid file type', 400
    
    return send_from_directory(os.path.join(app.config['UPLOAD_FOLDER'], 'qrcodes'), filename)

@app.route('/admin/api/upload-image', methods=['POST'])
@admin_required
@csrf_required
def upload_image():
    """上传图片API"""
    if 'image' not in request.files:
        return jsonify({'success': False, 'error': '没有上传文件'}), 400
    
    file = request.files['image']
    if file.filename == '':
        return jsonify({'success': False, 'error': '没有选择文件'}), 400
    
    if file and '.' in file.filename and file.filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS:
        # 安全：验证文件内容（检查魔数）
        file_content = file.read(512)
        file.seek(0)  # 重置文件指针
        
        # 检查文件魔数（Magic Number）
        allowed_magic_numbers = {
            'png': b'\x89PNG',
            'jpg': b'\xff\xd8\xff',
            'jpeg': b'\xff\xd8\xff',
            'gif': b'GIF8',
            'webp': b'RIFF'
        }
        
        ext = file.filename.rsplit('.', 1)[1].lower()
        if ext in allowed_magic_numbers:
            if not file_content.startswith(allowed_magic_numbers[ext]):
                return jsonify({'success': False, 'error': '文件内容不匹配，请上传真实的图片文件'}), 400
        
        filename = secure_filename(file.filename)
        # 添加时间戳避免重名
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_')
        filename = timestamp + filename
        
        file.save(os.path.join(app.config['UPLOAD_FOLDER'], 'images', filename))
        return jsonify({'success': True, 'filename': filename})
    
    return jsonify({'success': False, 'error': '不支持的文件类型'}), 400

@app.route('/admin/api/images')
@admin_required
def list_images():
    """列出已上传的图片"""
    images_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'images')
    if not os.path.exists(images_dir):
        return jsonify([])
    
    images = [f for f in os.listdir(images_dir) if os.path.isfile(os.path.join(images_dir, f))]
    return jsonify(sorted(images, reverse=True))

@app.route('/uploads/images/<path:filename>')
def uploaded_image(filename):
    """提供上传的图片（带安全验证）"""
    # 防止路径遍历攻击
    if '..' in filename or filename.startswith('/'):
        return 'Invalid filename', 400
    
    # 只允许安全的文件扩展名
    if '.' not in filename or filename.rsplit('.', 1)[1].lower() not in ALLOWED_EXTENSIONS:
        return 'Invalid file type', 400
    
    return send_from_directory(os.path.join(app.config['UPLOAD_FOLDER'], 'images'), filename)

@app.route('/admin/api/upload-document', methods=['POST'])
@admin_required
@csrf_required
def upload_document():
    """上传文档文件（Word/PDF/PPT）"""
    if 'document' not in request.files:
        return jsonify({'success': False, 'error': '没有上传文件'}), 400
    
    file = request.files['document']
    if file.filename == '':
        return jsonify({'success': False, 'error': '没有选择文件'}), 400
    
    if file and '.' in file.filename:
        ext = file.filename.rsplit('.', 1)[1].lower()
        if ext in DOCUMENT_EXTENSIONS:
            # 安全：验证文件大小（限制为50MB）
            file.seek(0, 2)  # 移动到文件末尾
            file_size = file.tell()
            file.seek(0)  # 重置文件指针
            
            if file_size > 50 * 1024 * 1024:
                return jsonify({'success': False, 'error': '文件大小不能超过50MB'}), 400
            
            # 保存文件
            filename = secure_filename(file.filename)
            timestamp = datetime.now().strftime('%Y%m%d_%H%M%S_')
            filename = timestamp + filename
            
            # 确保目录存在
            doc_dir = os.path.join(app.config['UPLOAD_FOLDER'], 'documents')
            os.makedirs(doc_dir, exist_ok=True)
            
            file.save(os.path.join(doc_dir, filename))
            return jsonify({
                'success': True,
                'filename': filename,
                'file_type': ext
            })
    
    return jsonify({'success': False, 'error': '不支持的文件类型，请上传 Word、PDF 或 PPT 文件'}), 400

@app.route('/uploads/documents/<path:filename>')
def uploaded_document(filename):
    """提供上传的文档文件"""
    # 防止路径遍历攻击
    if '..' in filename or filename.startswith('/'):
        return 'Invalid filename', 400
    
    # 只允许安全的文件扩展名
    if '.' not in filename or filename.rsplit('.', 1)[1].lower() not in DOCUMENT_EXTENSIONS:
        return 'Invalid file type', 400
    
    return send_from_directory(os.path.join(app.config['UPLOAD_FOLDER'], 'documents'), filename)



# ==================== 补充路由 ====================

@app.route('/post/<int:post_id>/comment', methods=['POST'])
@csrf_required
def submit_comment(post_id):
    """提交评论"""
    post = next((p for p in posts if p['id'] == post_id), None)
    if not post:
        flash('文章不存在', 'danger')
        return redirect(url_for('index'))
    
    nickname = request.form.get('nickname', '').strip()
    comment_content = request.form.get('content', '').strip()
    parent_id = request.form.get('parent_id', type=int)
    
    if not nickname or not comment_content:
        flash('昵称和评论内容不能为空', 'danger')
        return redirect(url_for('post_detail', post_id=post_id))
    
    # 安全：限制评论长度
    if len(nickname) > 50:
        flash('昵称不能超过50个字符', 'danger')
        return redirect(url_for('post_detail', post_id=post_id))
    
    if len(comment_content) > 2000:
        flash('评论内容不能超过2000个字符', 'danger')
        return redirect(url_for('post_detail', post_id=post_id))
    
    # 获取被回复人的昵称（如果是回复）
    reply_to = None
    if parent_id:
        parent_comment = next((c for c in comments if c['id'] == parent_id), None)
        if parent_comment:
            reply_to = parent_comment['nickname']
    
    new_comment = {
        'id': max([c['id'] for c in comments], default=0) + 1,
        'post_id': post_id,
        'nickname': nickname,
        'content': comment_content,
        'parent_id': parent_id,
        'reply_to': reply_to,
        'approved': False,  # 需要审核
        'created_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'ip_address': request.remote_addr
    }
    
    comments.append(new_comment)
    save_data()
    
    flash('评论已提交，等待管理员审核', 'success')
    return redirect(url_for('post_detail', post_id=post_id))

@app.route('/about')
def about():
    """关于页面"""
    return render_template_string(ABOUT_TEMPLATE)

@app.route('/search')
def search():
    """搜索功能"""
    query = request.args.get('q', '').strip()
    if not query:
        return redirect(url_for('index'))
    
    # 清理搜索关键词中的Markdown语法
    clean_query = strip_markdown(query)
    
    # 在标题和内容中搜索
    results = []
    for post in posts:
        if post.get('status', 'published') != 'published':
            continue
        
        title_match = clean_query.lower() in post['title'].lower()
        content_match = clean_query.lower() in post['content'].lower()
        
        if title_match or content_match:
            results.append({
                'post': post,
                'title_match': title_match,
                'content_match': content_match
            })
    
    # 按匹配度排序：标题匹配优先
    results.sort(key=lambda x: (not x['title_match'], x['content_match']))
    
    return render_template_string(SEARCH_TEMPLATE, 
                                 query=query,
                                 results=results,
                                 total=len(results))

@app.route('/archive')
def archive():
    """归档页面"""
    # 按年月分组
    from collections import defaultdict
    archive_data = defaultdict(list)
    
    published_posts = [p for p in posts if p.get('status', 'published') == 'published']
    for post in sorted(published_posts, key=lambda x: x['created_at'], reverse=True):
        year_month = post['created_at'][:7]  # YYYY-MM
        archive_data[year_month].append(post)
    
    # 转换为有序字典
    sorted_archive = dict(sorted(archive_data.items(), reverse=True))
    
    return render_template_string(ARCHIVE_TEMPLATE,
                                 archive_data=sorted_archive,
                                 total_posts=len(published_posts))

@app.route('/api/post/<int:post_id>/like', methods=['POST'])
def like_post(post_id):
    """点赞API"""
    post = next((p for p in posts if p['id'] == post_id), None)
    if not post:
        return jsonify({'success': False, 'error': '文章不存在'}), 404
    
    # 简单的防刷：session记录
    like_key = f'liked_{post_id}'
    if session.get(like_key):
        return jsonify({'success': False, 'error': '已经点过赞了'}), 400
    
    post['likes'] = post.get('likes', 0) + 1
    session[like_key] = True
    save_data()
    
    return jsonify({'success': True, 'likes': post['likes']})

@app.route('/admin/comments/<int:comment_id>/reject', methods=['POST'])
@admin_required
@csrf_required
def admin_comment_reject(comment_id):
    """拒绝评论（删除）"""
    global comments
    comments = [c for c in comments if c['id'] != comment_id]
    save_data()
    flash('评论已拒绝', 'success')
    return redirect(url_for('admin_comments'))

@app.route('/admin/stats')
@admin_required
def admin_stats():
    """统计数据页面"""
    from collections import defaultdict
    
    # 分类统计
    category_stats = defaultdict(int)
    for post in posts:
        cat_name = get_category_name(post.get('category_id'))
        category_stats[cat_name] += 1
    
    # 月度统计
    monthly_stats = defaultdict(int)
    for post in posts:
        month = post['created_at'][:7]
        monthly_stats[month] += 1
    
    # 热门评论
    comment_by_post = defaultdict(int)
    for comment in comments:
        comment_by_post[comment['post_id']] += 1
    
    top_posts = sorted(posts, key=lambda x: comment_by_post.get(x['id'], 0), reverse=True)[:5]
    
    return render_template_string(ADMIN_STATS_TEMPLATE,
                                 category_stats=dict(category_stats),
                                 monthly_stats=dict(sorted(monthly_stats.items())),
                                 top_posts=top_posts,
                                 total_posts=len(posts),
                                 total_comments=len(comments),
                                 total_categories=len(categories))


@app.route('/admin/comments/batch-action', methods=['POST'])
@admin_required
@csrf_required
def admin_comments_batch_action():
    """批量操作评论"""
    action = request.form.get('action')
    comment_ids = request.form.getlist('comment_ids', type=int)
    
    if not comment_ids:
        flash('请选择要操作的评论', 'warning')
        return redirect(url_for('admin_comments'))
    
    global comments
    
    if action == 'approve':
        # 批量通过
        count = 0
        for comment in comments:
            if comment['id'] in comment_ids:
                comment['approved'] = True
                count += 1
        save_data()
        flash(f'已通过 {count} 条评论', 'success')
    
    elif action == 'delete':
        # 批量删除
        comments = [c for c in comments if c['id'] not in comment_ids]
        save_data()
        flash(f'已删除 {len(comment_ids)} 条评论', 'success')
    
    return redirect(url_for('admin_comments'))

@app.route('/admin/posts/batch-action', methods=['POST'])
@admin_required
@csrf_required
def admin_posts_batch_action():
    """批量操作文章"""
    action = request.form.get('action')
    post_ids = request.form.getlist('post_ids', type=int)
    
    if not post_ids:
        flash('请选择要操作的文章', 'warning')
        return redirect(url_for('admin_posts'))
    
    global posts
    
    if action == 'publish':
        # 批量发布
        count = 0
        for post in posts:
            if post['id'] in post_ids:
                post['status'] = 'published'
                count += 1
        save_data()
        flash(f'已发布 {count} 篇文章', 'success')
    
    elif action == 'draft':
        # 批量设为草稿
        count = 0
        for post in posts:
            if post['id'] in post_ids:
                post['status'] = 'draft'
                count += 1
        save_data()
        flash(f'已将 {count} 篇文章设为草稿', 'success')
    
    elif action == 'delete':
        # 批量删除
        posts = [p for p in posts if p['id'] not in post_ids]
        # 同时删除相关评论
        global comments
        comments = [c for c in comments if c['post_id'] not in post_ids]
        save_data()
        flash(f'已删除 {len(post_ids)} 篇文章', 'success')
    
    return redirect(url_for('admin_posts'))



@app.route('/admin/drafts')
@admin_required
def admin_drafts():
    """草稿箱"""
    drafts = [p for p in posts if p.get('status', 'published') == 'draft']
    sorted_drafts = sorted(drafts, key=lambda x: x['updated_at'], reverse=True)
    
    # 为每个草稿添加 is_published 属性
    for post in sorted_drafts:
        post['is_published'] = False
    
    return render_template_string(ADMIN_POSTS_TEMPLATE,
                                 posts=sorted_drafts,
                                 categories=categories,
                                 search_keyword='',
                                 drafts_count=len(drafts))

@app.route('/admin/posts/toggle/<int:post_id>', methods=['POST'])
@admin_required
@csrf_required
def admin_post_toggle(post_id):
    """切换文章发布状态（上线/下线）"""
    post = next((p for p in posts if p['id'] == post_id), None)
    if not post:
        flash('文章不存在', 'danger')
        return redirect(url_for('admin_posts'))
    
    current_status = post.get('status', 'published')
    
    if current_status == 'published':
        # 下线
        post['status'] = 'draft'
        post['updated_at'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        save_data()
        flash('文章已下线', 'success')
    else:
        # 上线
        post['status'] = 'published'
        post['updated_at'] = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        save_data()
        flash('文章已发布', 'success')
    
    return redirect(url_for('admin_posts'))


# ==================== 应用启动 ====================

if __name__ == '__main__':
    # 加载数据
    load_data()
    
    print("=" * 60)
    print("🚀 博客网站启动中...")
    print("📝 前台地址: http://127.0.0.1:5000")
    print("🔐 后台地址: http://127.0.0.1:5000/admin/login")
    print(" 默认账号: admin")
    print(" 默认密码: admin123")
    print("💾 数据持久化: 已启用 (blog_data.json)")
    print("=" * 60)
    
    app.run(debug=True, host='127.0.0.1', port=5000)
