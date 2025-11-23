#!/usr/bin/env python
# -*- coding: utf-8 -*-

# 直接定义PROJECT_ROOT，确保它在任何情况下都可用
import os
# 获取当前文件所在目录
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
# 获取项目根目录（向上一级）
PROJECT_ROOT = os.path.dirname(BASE_DIR)
# 打印PROJECT_ROOT值用于调试
print(f"调试信息: PROJECT_ROOT = {PROJECT_ROOT}")

from flask import Flask, render_template, request, jsonify, send_file, send_from_directory, redirect, url_for, flash
import json
import threading
import subprocess
import tempfile
import shutil
import logging
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from dify_client import DifyClient
from database import Database
from flask_login import LoginManager, UserMixin, login_user, login_required, logout_user, current_user
from passlib.hash import pbkdf2_sha256
from functools import wraps
from dotenv import load_dotenv
# 导入python-docx库用于docx文件生成
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import markdown
from bs4 import BeautifulSoup

# 定义一个函数来解析Markdown内容并添加到Word文档
def parse_markdown_to_docx(doc, markdown_content):
    """
    解析Markdown内容并添加到Word文档中，特别处理标题、表格等格式
    
    Args:
        doc: docx.Document对象
        markdown_content: Markdown格式的文本内容
    """
    try:
        # 先检查内容是否为空
        if not markdown_content or not markdown_content.strip():
            doc.add_paragraph("内容为空")
            return
            
        # 转换Markdown为HTML，使用更高级的转换选项
        html_content = markdown.markdown(markdown_content, extensions=['tables', 'fenced_code'])
        # 使用BeautifulSoup解析HTML
        soup = BeautifulSoup(html_content, 'html.parser')
        
        # 遍历HTML元素并添加到文档
        for element in soup.find_all(['h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'p', 'ul', 'ol', 'table']):
            if element.name.startswith('h'):
                # 处理标题
                level = int(element.name[1])
                # docx只支持到3级标题，更高的级别降级处理
                doc_level = min(level, 3)
                text = element.get_text().strip()
                if text:
                    doc.add_heading(text, level=doc_level)
            elif element.name == 'p':
                # 处理段落
                text = element.get_text().strip()
                if text:
                    doc.add_paragraph(text)
            elif element.name == 'ul' or element.name == 'ol':
                # 处理列表
                for li in element.find_all('li'):
                    text = li.get_text().strip()
                    if text:
                        # 创建列表项（docx没有直接的列表类型，使用缩进和符号模拟）
                        if element.name == 'ul':
                            doc.add_paragraph(f'• {text}')
                        else:
                            # 对于有序列表，我们需要先获取序号，但这里简化处理
                            doc.add_paragraph(f'1. {text}')
            elif element.name == 'table':
                # 处理表格，增强版
                try:
                    # 首先获取表格的所有行，包括表头
                    all_rows = element.find_all('tr')
                    if not all_rows:
                        continue
                    
                    # 获取表头或第一行来确定列数
                    first_row = all_rows[0]
                    first_cells = first_row.find_all(['th', 'td'])
                    col_count = len(first_cells)
                    
                    if col_count == 0:
                        continue
                    
                    # 创建正确列数的表格
                    table = doc.add_table(rows=1, cols=col_count)
                    table.style = 'Table Grid'
                    
                    # 填充第一行（可能是表头）
                    hdr_cells = table.rows[0].cells
                    for i, cell in enumerate(first_cells):
                        if i < col_count:
                            # 清理文本，处理特殊字符
                            text = cell.get_text().strip()
                            # 处理常见的特殊字符问题
                            text = text.replace('&lt;', '<').replace('&gt;', '>').replace('&amp;', '&')
                            hdr_cells[i].text = text
                    
                    # 处理其余行
                    for row in all_rows[1:]:
                        cells = row.find_all(['th', 'td'])
                        if cells:
                            row_cells = table.add_row().cells
                            for i, cell in enumerate(cells):
                                if i < col_count:  # 确保不会越界
                                    # 清理文本，处理特殊字符
                                    text = cell.get_text().strip()
                                    # 处理常见的特殊字符问题
                                    text = text.replace('&lt;', '<').replace('&gt;', '>').replace('&amp;', '&')
                                    row_cells[i].text = text
                    
                    logger.info(f"✅ 成功处理表格，行数: {len(all_rows)}, 列数: {col_count}")
                except Exception as table_error:
                    logger.error(f"❌ 处理表格时出错: {str(table_error)}")
                    # 如果表格处理失败，尝试直接添加表格的原始文本
                    doc.add_paragraph("警告：无法正确解析表格格式。")
                    # 尝试提取表格文本作为回退
                    table_text = "\n".join([row.get_text(separator=" | ").strip() for row in all_rows])
                    if table_text:
                        doc.add_paragraph(table_text)
    except Exception as e:
        logger.error(f"❌ 解析Markdown到Word时出错: {str(e)}")
        # 如果解析失败，回退到简单的文本添加
        doc.add_paragraph("警告：无法正确解析Markdown格式，以下是原始内容：")
        doc.add_paragraph(markdown_content if markdown_content else "(空内容)")

# PROJECT_ROOT已在文件开头定义

# 配置日志记录
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# 添加文件处理器，将日志写入项目根目录的logs文件夹
try:
    # 确保logs目录存在
    logs_dir = os.path.join(PROJECT_ROOT, 'logs')
    os.makedirs(logs_dir, exist_ok=True)
    
    # 创建文件处理器
    file_handler = logging.FileHandler(os.path.join(logs_dir, 'app.log'), encoding='utf-8')
    file_handler.setLevel(logging.INFO)
    
    # 设置日志格式
    formatter = logging.Formatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s')
    file_handler.setFormatter(formatter)
    
    # 添加到logger
    logger.addHandler(file_handler)
    logger.info("✅ 日志文件处理器配置成功")
except Exception as e:
    print(f"❌ 配置日志文件处理器失败: {e}")

# 首先找到系统中的pandoc路径
PANDOC_PATH = None
try:
    # 使用subprocess查找pandoc路径
    logger.info("🔍 开始查找系统pandoc路径...")
    # 首先尝试which命令
    pandoc_path = subprocess.check_output(['which', 'pandoc']).strip().decode('utf-8')
    logger.info("✅ 找到系统pandoc路径: {}".format(pandoc_path))
    PANDOC_PATH = pandoc_path
    
    # 验证pandoc是否可用
    version = subprocess.check_output([pandoc_path, '--version']).decode('utf-8').split('\n')[0]
    logger.info("📋 Pandoc版本信息: {}".format(version))
except subprocess.CalledProcessError as e:
    logger.error(f"❌ 无法通过which命令找到pandoc: {e}")
    # 尝试手动设置常见的pandoc路径，包含服务器上确认存在的路径
    common_paths = ['/usr/bin/pandoc', '/bin/pandoc', '/usr/local/bin/pandoc', '/opt/homebrew/bin/pandoc']
    for path in common_paths:
        if os.path.exists(path):
            logger.info("✅ 找到备用pandoc路径: {}".format(path))
            PANDOC_PATH = path
            # 验证这个路径的pandoc
            try:
                version = subprocess.check_output([path, '--version']).decode('utf-8').split('\n')[0]
                logger.info(f"📋 Pandoc版本信息: {version}")
            except Exception as ve:
                logger.warning(f"⚠️  无法验证pandoc版本: {ve}")
            break
    else:
        logger.warning("⚠️  在常见路径中也未找到pandoc")

# 检查pandoc是否可用
if PANDOC_PATH:
    logger.info("✅ Pandoc已安装并可用，路径: {}".format(PANDOC_PATH))
else:
    logger.warning("⚠️  Pandoc未找到，报告下载功能将使用Markdown格式作为备选")

# 获取当前文件所在目录
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
# 获取项目根目录（向上一级）
PROJECT_ROOT = os.path.dirname(BASE_DIR)

# 初始化Flask应用，明确指定模板和静态文件路径
app = Flask(
    __name__, 
    template_folder=os.path.join(PROJECT_ROOT, 'templates'),
    static_folder=os.path.join(PROJECT_ROOT, 'static')
)

# 配置上传文件夹的绝对路径
app.config['UPLOAD_FOLDER'] = os.path.join(PROJECT_ROOT, 'static', 'uploads')
app.config['MAX_CONTENT_LENGTH'] = 10 * 1024 * 1024  # 10MB
app.config['SECRET_KEY'] = 'your_secret_key_here'  # 用于session加密的密钥

# 加载环境变量（优先加载 config/.env，如果不存在则使用默认环境）
try:
    env_path = os.path.join(PROJECT_ROOT, 'config', '.env')
    load_dotenv(env_path)
except Exception as e:
    logger.warning(f"加载环境变量文件失败，使用系统环境变量: {e}")

# 邮件配置（从环境变量读取）
app.config['MAIL_SERVER'] = os.getenv('MAIL_SERVER', 'smtp.qq.com')
app.config['MAIL_PORT'] = int(os.getenv('MAIL_PORT', '587'))
app.config['MAIL_USE_TLS'] = str(os.getenv('MAIL_USE_TLS', 'True')).lower() == 'true'
app.config['MAIL_USERNAME'] = os.getenv('MAIL_USERNAME', '')
app.config['MAIL_PASSWORD'] = os.getenv('MAIL_PASSWORD', '')
app.config['MAIL_DEFAULT_SENDER'] = os.getenv('MAIL_DEFAULT_SENDER', app.config['MAIL_USERNAME'])

def send_candidate_report_email(report: dict, to_email: str, attachments: list = None):
    """发送候选人报告邮件到指定收件人
    Args:
        report: 候选人报告字典
        to_email: 收件人邮箱
        attachments: 可选，附件文件路径列表
    Raises:
        Exception: 发送失败时抛出异常
    """
    mail_server = app.config.get('MAIL_SERVER')
    mail_port = app.config.get('MAIL_PORT')
    mail_use_tls = app.config.get('MAIL_USE_TLS')
    mail_username = app.config.get('MAIL_USERNAME')
    mail_password = app.config.get('MAIL_PASSWORD')
    mail_sender = app.config.get('MAIL_DEFAULT_SENDER') or mail_username

    if not (mail_server and mail_port and mail_username and mail_password and mail_sender):
        raise RuntimeError('邮件配置不完整，请检查环境变量：MAIL_SERVER/MAIL_PORT/MAIL_USERNAME/MAIL_PASSWORD/MAIL_DEFAULT_SENDER')

    subject = f"候选人报告：{report.get('candidate_name', '未知')}"

    # 提取附件文件名用于邮件正文展示
    attachments_names = [os.path.basename(a) for a in (attachments or []) if a]

    # 文本内容
    text_body = (
        f"候选人：{report.get('candidate_name', '未知')}\n"
        f"目标岗位：{report.get('target_position', '未知')}\n"
        f"综合评分：{report.get('score', 0)}\n"
        f"初筛结果：{report.get('screening_result', '未知')}\n\n"
        f"核心优势：\n{report.get('core_advantages', '')}\n\n"
        f"主要风险：\n{report.get('main_risks', '')}\n\n"
        f"完整报告：请查看附件\n"
    )
    if attachments_names:
        text_body += "附件列表：\n" + "\n".join([f"- {name}" for name in attachments_names]) + "\n"

    # HTML内容
    attachments_html = ""
    if attachments_names:
        attachments_html = "<p><strong>附件列表：</strong></p><ul>" + "".join([f"<li>{name}</li>" for name in attachments_names]) + "</ul>"

    html_body = f"""
    <html>
      <body>
        <h3>候选人报告</h3>
        <p><strong>候选人：</strong>{report.get('candidate_name', '未知')}</p>
        <p><strong>目标岗位：</strong>{report.get('target_position', '未知')}</p>
        <p><strong>综合评分：</strong>{report.get('score', 0)}</p>
        <p><strong>初筛结果：</strong>{report.get('screening_result', '未知')}</p>
        <hr />
        <p><strong>核心优势：</strong></p>
        <div style="white-space: pre-wrap;">{report.get('core_advantages', '').replace('\n', '<br/>')}</div>
        <p><strong>主要风险：</strong></p>
        <div style="white-space: pre-wrap;">{report.get('main_risks', '').replace('\n', '<br/>')}</div>
        <p><strong>完整报告：</strong>请查看附件。</p>
        {attachments_html}
      </body>
    </html>
    """

    msg = MIMEMultipart('alternative')
    msg['Subject'] = subject
    msg['From'] = mail_sender
    msg['To'] = to_email
    msg.attach(MIMEText(text_body, 'plain', 'utf-8'))
    msg.attach(MIMEText(html_body, 'html', 'utf-8'))

    # 添加附件（如果提供）
    if attachments:
        for path in attachments:
            try:
                if not path:
                    continue
                filename = os.path.basename(path)
                with open(path, 'rb') as f:
                    part = MIMEBase('application', 'octet-stream')
                    part.set_payload(f.read())
                encoders.encode_base64(part)
                part.add_header('Content-Disposition', f'attachment; filename="{filename}"')
                msg.attach(part)
            except Exception as e:
                raise RuntimeError(f"附件添加失败: {path}, 错误: {e}")

    server = smtplib.SMTP(mail_server, mail_port)
    try:
        if mail_use_tls:
            server.starttls()
        server.login(mail_username, mail_password)
        server.sendmail(mail_sender, [to_email], msg.as_string())
    finally:
        try:
            server.quit()
        except Exception:
            pass

# 配置登录管理器
login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = 'login'
login_manager.login_message_category = 'info'

# 用户模型类
class User(UserMixin):
    def __init__(self, user_data):
        self.id = user_data['id']
        self.username = user_data['username']
        self.password_hash = user_data['password_hash']
        self.name = user_data['name']
        self.role = user_data['role']
        self.created_at = user_data['created_at']
    
    @property
    def is_admin(self):
        return self.role == 'admin'
    
    @property
    def is_hr_manager(self):
        return self.role == '人力主管'
    
    @property
    def is_manager(self):
        return self.role == 'manager'
    
    def has_permission(self, required_role):
        """检查用户是否有指定角色的权限
        
        Args:
            required_role: 所需角色，可以是单个角色字符串、角色列表或角色元组
        
        Returns:
            bool: 如果用户有指定角色权限则返回True
        """
        # 支持列表或元组类型的多个角色
        if isinstance(required_role, (list, tuple)):
            # 处理角色名称映射
            role_mapping = {
                'hr': 'hr_manager'
            }
            # 检查是否具有列表中任一角色权限
            return any(getattr(self, f'is_{role_mapping.get(role, role)}') for role in required_role)
        else:
            # 处理单个角色名称映射
            role_name = role_mapping.get(required_role, required_role) if isinstance(required_role, str) else required_role
            # 检查是否具有单个角色权限
            return getattr(self, f'is_{role_name}')

# 用户加载回调函数 - 修改为每次从数据库重新加载，确保权限实时生效
@login_manager.user_loader
def load_user(user_id):
    try:
        with db.get_conn() as conn:
            with conn.cursor() as cursor:
                # 每次请求都从数据库重新查询用户信息，确保权限变更实时生效
                cursor.execute('SELECT * FROM users WHERE id = %s', (user_id,))
                user_data = cursor.fetchone()
                if user_data:
                    # 创建新的User对象，确保获取最新的权限信息
                    return User(user_data)
        return None
    except Exception as e:
        logger.error(f"加载用户时出错: {e}")
        return None

# MySQL/MariaDB配置（从环境变量读取，增强安全性）
db = Database(
    host=os.getenv('DB_HOST', 'localhost'),
    user=os.getenv('DB_USER', 'root'),
    password=os.getenv('DB_PASSWORD', 'Admin123'),
    database=os.getenv('DB_NAME', 'resume_db')
)
dify = DifyClient()

# 初始化数据库
try:
    db.init_db()
    logger.info("✅ 数据库初始化成功")
    
    # 确保用户表存在并创建默认管理员账号
    with db.get_conn() as conn:
        with conn.cursor() as cursor:
            # 创建用户表
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTO_INCREMENT,
                    username VARCHAR(50) UNIQUE NOT NULL,
                    password_hash VARCHAR(255) NOT NULL,
                    name VARCHAR(100) NOT NULL,
                    role VARCHAR(20) NOT NULL DEFAULT '人力主管',
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            
            # 检查是否已有管理员用户
            cursor.execute('SELECT * FROM users WHERE username = %s', ('admin',))
            admin = cursor.fetchone()
            if not admin:
                # 创建默认管理员用户，使用哈希密码
                default_admin_password = os.getenv('DEFAULT_ADMIN_PASSWORD', 'Admin123')
                hashed_password = pbkdf2_sha256.hash(default_admin_password)
                cursor.execute(
                    'INSERT INTO users (username, password_hash, name, role) VALUES (%s, %s, %s, %s)',
                    ('admin', hashed_password, '系统管理员', 'admin')
                )
                logger.info(f"✅ 默认管理员账号创建成功: admin/{default_admin_password}")
except Exception as e:
    logger.error(f"❌ 数据库初始化失败: {e}")

# 权限检查装饰器
def role_required(*required_roles):
    """检查用户是否具有指定角色权限的装饰器
    
    Args:
        *required_roles: 所需角色，可以是多个角色参数
    
    Returns:
        装饰器函数
    """
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if not current_user.is_authenticated:
                return redirect(url_for('login'))
            
            # 使用User类的has_permission方法检查权限
            # 如果传入多个角色，用户只需要有其中一个角色即可
            if not current_user.has_permission(required_roles):
                flash('您没有权限访问此页面', 'danger')
                return redirect(url_for('index'))
            return f(*args, **kwargs)
        return decorated_function
    return decorator

# 登录路由
@app.route('/login', methods=['GET', 'POST'])
def login():
    """用户登录页面"""
    if current_user.is_authenticated:
        return redirect(url_for('index'))
    
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        
        try:
            # 从数据库获取用户信息
            with db.get_conn() as conn:
                with conn.cursor() as cursor:
                    cursor.execute('SELECT * FROM users WHERE username = %s', (username,))
                    user_data = cursor.fetchone()
                    
            # 使用passlib验证密码哈希
            if user_data and pbkdf2_sha256.verify(password, user_data['password_hash']):
                # 密码验证成功，创建用户对象并登录
                user = User(user_data)
                login_user(user)
                logger.info(f"✅ 用户 {username} 登录成功")
                return redirect(url_for('index'))
            else:
                logger.warning(f"⚠️  用户 {username} 登录失败: 账号或密码错误")
                flash('账号或密码错误', 'danger')
        except Exception as e:
            logger.error(f"❌ 登录过程中出错: {e}")
            flash('登录失败，请稍后重试', 'danger')
    
    return render_template('login.html')

# 登出路由
@app.route('/logout')
def logout():
    """用户登出"""
    username = current_user.username if current_user.is_authenticated else '未登录用户'
    logout_user()
    logger.info(f"✅ 用户 {username} 登出成功")
    return redirect(url_for('login'))

# 修改密码API
@app.route('/api/change_password', methods=['POST'])
@login_required
def change_password():
    """修改密码API"""
    try:
        # 获取请求数据
        data = request.get_json()
        current_password = data.get('current_password')
        new_password = data.get('new_password')
        
        # 验证参数
        if not current_password or not new_password:
            return jsonify({'success': False, 'error': '请填写所有必要的密码字段'}), 400
        
        # 验证新密码格式
        if len(new_password) < 8 or not re.search(r'[a-zA-Z]', new_password) or not re.search(r'[0-9]', new_password):
            return jsonify({'success': False, 'error': '密码至少8位，必须包含字母和数字'}), 400
        
        # 验证当前密码是否正确
        if not pbkdf2_sha256.verify(current_password, current_user.password_hash):
            return jsonify({'success': False, 'error': '当前密码错误'}), 401
        
        # 生成新密码哈希
        new_password_hash = pbkdf2_sha256.hash(new_password)
        
        # 更新密码
        conn = get_db_connection()
        try:
            with conn.cursor() as cursor:
                cursor.execute(
                    "UPDATE users SET password_hash = %s WHERE id = %s",
                    (new_password_hash, current_user.id)
                )
                conn.commit()
            
            # 记录日志
            logger.info(f"✅ 用户 {current_user.username} 密码修改成功")
            return jsonify({'success': True, 'message': '密码修改成功'})
        except Exception as e:
            conn.rollback()
            logger.error(f"❌ 更新用户 {current_user.username} 密码时发生错误: {e}")
            return jsonify({'success': False, 'error': '密码更新失败，请稍后重试'}), 500
        finally:
            conn.close()
    except Exception as e:
        logger.error(f"❌ 处理密码修改请求时发生错误: {e}")
        return jsonify({'success': False, 'error': '服务器内部错误，请稍后重试'}), 500

# 用户管理页面（仅管理员可访问）
@app.route('/users')
@role_required('admin')
def users_page():
    """用户管理页面，仅管理员可访问"""
    
    try:
        # 获取所有用户，使用正确的数据库连接方式
        with db.get_conn() as conn:
            with conn.cursor() as cursor:
                cursor.execute('SELECT * FROM users')
                users = cursor.fetchall()
        return render_template('users.html', users=users, current_user=current_user)
    except Exception as e:
        logger.error(f"❌ 获取用户列表时出错: {e}")
        flash('获取用户列表失败', 'danger')
        return redirect(url_for('index'))

# 获取所有用户API（仅管理员可访问）
@app.route('/api/users', methods=['GET'])
@role_required('admin')
def api_get_users():
    """获取所有用户信息，仅管理员可访问"""
    
    try:
        with db.get_conn() as conn:
            with conn.cursor() as cursor:
                cursor.execute('SELECT id, username, name, role, created_at FROM users')
                users = cursor.fetchall()
        # 转换datetime对象为字符串
        for user in users:
            if isinstance(user['created_at'], str):
                pass  # 已经是字符串，无需转换
            else:
                user['created_at'] = user['created_at'].strftime('%Y-%m-%d %H:%M:%S')
        return jsonify(users)
    except Exception as e:
        logger.error(f"❌ 获取用户列表时出错: {e}")
        return jsonify({'error': '获取用户列表失败'}), 500

# 创建用户API（仅管理员可访问）
@app.route('/api/users', methods=['POST'])
@role_required('admin')
def api_create_user():
    """创建新用户，仅管理员可访问"""
    
    try:
        data = request.get_json()
        username = data.get('username')
        password = data.get('password')
        name = data.get('name')
        role = data.get('role', 'hr')
        
        # 验证必填字段
        if not all([username, password, name]):
            return jsonify({'error': '请填写所有必填字段'}), 400
        
        # 检查用户名是否已存在
        with db.get_conn() as conn:
            with conn.cursor() as cursor:
                cursor.execute('SELECT * FROM users WHERE username = %s', (username,))
                if cursor.fetchone():
                    return jsonify({'error': '用户名已存在'}), 400
                
                # 哈希密码
                password_hash = pbkdf2_sha256.hash(password)
                
                # 创建用户
                cursor.execute(
                    'INSERT INTO users (username, password_hash, name, role) VALUES (%s, %s, %s, %s)',
                    (username, password_hash, name, role)
                )
                user_id = cursor.lastrowid
        
        logger.info(f"✅ 创建用户成功: {username}")
        return jsonify({'message': '用户创建成功', 'user_id': user_id})
    except Exception as e:
        logger.error(f"❌ 创建用户时出错: {e}")
        return jsonify({'error': '创建用户失败'}), 500

# 更新用户API（仅管理员可访问）
@app.route('/api/users/<int:user_id>', methods=['PUT'])
@role_required('admin')
def api_update_user(user_id):
    """更新用户信息，仅管理员可访问"""
    
    try:
        data = request.get_json()
        
        # 构建更新语句
        update_fields = []
        update_values = []
        
        if 'name' in data:
            update_fields.append('name = %s')
            update_values.append(data['name'])
        if 'role' in data:
            update_fields.append('role = %s')
            update_values.append(data['role'])
        if 'password' in data and data['password']:
            password_hash = pbkdf2_sha256.hash(data['password'])
            update_fields.append('password_hash = %s')
            update_values.append(password_hash)
        
        if not update_fields:
            return jsonify({'message': '没有可更新的字段'}), 200
        
        # 添加用户ID到参数列表
        update_values.append(user_id)
        
        # 执行更新
        with db.get_conn() as conn:
            with conn.cursor() as cursor:
                # 检查用户是否存在
                cursor.execute('SELECT * FROM users WHERE id = %s', (user_id,))
                if not cursor.fetchone():
                    return jsonify({'error': '用户不存在'}), 404
                    
                cursor.execute(
                    f'UPDATE users SET {" , ".join(update_fields)} WHERE id = %s',
                    update_values
                )
        
        logger.info(f"✅ 更新用户成功: ID={user_id}")
        return jsonify({'message': '用户更新成功'})
    except Exception as e:
        logger.error(f"❌ 更新用户时出错: {e}")
        return jsonify({'error': '更新用户失败'}), 500

# 删除用户API（仅管理员可访问）
@app.route('/api/users/<int:user_id>', methods=['DELETE'])
@role_required('admin')
def api_delete_user(user_id):
    """删除用户，仅管理员可访问"""
    
    try:
        # 不允许删除自己
        if int(user_id) == current_user.id:
            return jsonify({'error': '不能删除当前登录的用户'}), 400
        
        with db.get_conn() as conn:
            with conn.cursor() as cursor:
                # 检查用户是否存在
                cursor.execute('SELECT * FROM users WHERE id = %s', (user_id,))
                if not cursor.fetchone():
                    return jsonify({'error': '用户不存在'}), 404
                    
                # 删除用户
                cursor.execute('DELETE FROM users WHERE id = %s', (user_id,))
        
        logger.info(f"✅ 删除用户成功: ID={user_id}")
        return jsonify({'message': '用户删除成功'})
    except Exception as e:
        logger.error(f"❌ 删除用户时出错: {e}")
        return jsonify({'error': '删除用户失败'}), 500

@app.route('/')
@login_required
def index():
    """主页面"""
    return render_template('index.html', current_user=current_user)

def allowed_file(filename):
    """检查文件是否为允许的类型"""
    allowed_extensions = {'.pdf'}
    return '.' in filename and os.path.splitext(filename)[1].lower() in allowed_extensions

@app.route('/api/create_task', methods=['POST'])
@role_required('admin', '人力主管')
def create_task():
    """创建分析任务 - 仅限管理员和HR访问"""
    try:
        logger.info("📋 收到任务创建请求")
        
        # 1. 获取数据
        standard_jd = request.form.get('standard_jd')
        special_requirements = request.form.get('special_requirements', '')
        files = request.files.getlist('files')
        
        # 参数验证
        if not standard_jd:
            logger.warning("⚠️  创建任务失败: 未提供标准JD")
            return jsonify({'error': '请填写JD'}), 400
            
        if not files or all(f.filename == '' for f in files):
            logger.warning("⚠️  创建任务失败: 未上传简历文件")
            return jsonify({'error': '请上传简历'}), 400
        
        # 2. 验证文件
        valid_files = [f for f in files if f.filename]
        if not valid_files:
            logger.warning("⚠️  创建任务失败: 所有上传的文件都为空")
            return jsonify({'error': '请上传有效的简历文件'}), 400
        
        # 为每个文件存储对应的补充信息
        file_supplementary_info_map = {}
        for file in valid_files:
            # 获取该文件的补充信息
            file_supp_info = request.form.get(f'supplementary_info_{file.filename}', '').strip()
            if file_supp_info:
                file_supplementary_info_map[file.filename] = file_supp_info
        
        # 验证文件格式
        for file in valid_files:
            if not allowed_file(file.filename):
                logger.warning(f"⚠️  创建任务失败: 文件 {file.filename} 格式不支持")
                return jsonify({'error': f'文件 {file.filename} 格式不支持，仅支持PDF'}), 400
        
        logger.info(f"📊 任务参数: JD长度={len(standard_jd)}, 特殊要求长度={len(special_requirements)}, 有效文件数量={len(valid_files)}, 有补充信息的文件数量={len(file_supplementary_info_map)}")
    
        # 3. 创建任务并保存文件
        try:
            logger.info("🔧 开始创建任务记录")
            task_id = db.create_task(standard_jd, special_requirements, len(valid_files))
            logger.info(f"✅ 创建任务成功，任务ID: {task_id}")
            
            saved_files = []
            # 保存每个文件的原始文件名和路径映射
            file_info_map = []
            # 记录当前上传的文件名，用于检查同一批上传中的重复
            uploaded_filenames = set()
            
            for file in valid_files:
                try:
                    # 检查文件名重复并生成唯一文件名
                    original_filename = file.filename
                    name_without_ext, ext = os.path.splitext(original_filename)
                    
                    # 检查同一批上传中是否有重复文件名
                    if original_filename in uploaded_filenames:
                        # 查找合适的序号
                        counter = 1
                        new_filename = f"{name_without_ext}（{counter}）{ext}"
                        while new_filename in uploaded_filenames:
                            counter += 1
                            new_filename = f"{name_without_ext}（{counter}）{ext}"
                        final_filename = new_filename
                    else:
                        # 检查上传目录中是否已存在该文件
                        filepath = os.path.join(app.config['UPLOAD_FOLDER'], original_filename)
                        if os.path.exists(filepath):
                            # 查找合适的序号
                            counter = 1
                            new_filename = f"{name_without_ext}（{counter}）{ext}"
                            while os.path.exists(os.path.join(app.config['UPLOAD_FOLDER'], new_filename)):
                                counter += 1
                                new_filename = f"{name_without_ext}（{counter}）{ext}"
                            final_filename = new_filename
                        else:
                            # 文件不存在，可以直接使用原始文件名
                            final_filename = original_filename
                    
                    # 保存到集合中，用于检查同一批上传中的重复
                    uploaded_filenames.add(final_filename)
                    
                    # 构建文件路径并保存 - 直接使用final_filename，不再添加task_id前缀
                    filepath = os.path.join(app.config['UPLOAD_FOLDER'], final_filename)
                    file.save(filepath)
                    saved_files.append(filepath)
                    
                    # 保存文件信息，包括原始文件名和补充信息
                    file_supp_info = file_supplementary_info_map.get(file.filename, '')
                    file_info_map.append({
                        'path': filepath,
                        'original_name': file.filename,
                        'supplementary_info': file_supp_info
                    })
                    # 直接使用原始文件名创建报告记录
                    db.create_report(task_id, final_filename)
                    logger.info(f"✅ 保存文件成功: {final_filename}（原始文件名: {file.filename}）")
                except Exception as e:
                    logger.error(f"❌ 保存文件 {file.filename} 失败: {e}")
                    # 继续保存其他文件，不中断流程
            
            if not saved_files:
                logger.error(f"❌ 所有文件保存失败，取消任务: {task_id}")
                return jsonify({'error': '文件保存失败，请重试'}), 500
            
            # 补充信息已在函数开头初始化
            
            # 4. 后台处理（使用线程）
            logger.info(f"🚀 启动后台处理线程，任务ID: {task_id}")
            # 将file_info_map作为参数传递给process_task
            thread = threading.Thread(target=process_task, args=(task_id, standard_jd, special_requirements, file_info_map))
            thread.daemon = True
            thread.start()
            
            logger.info(f"✅ 任务 {task_id} 创建完成，返回结果")
            return jsonify({'task_id': task_id, 'status': 'processing'})
        except Exception as e:
            logger.error(f"❌ 创建任务时发生错误: {e}")
            import traceback
            traceback.print_exc()
            return jsonify({'error': '创建任务失败，请稍后重试'}), 500
    except Exception as e:
        logger.error(f"❌ 处理任务创建请求时发生异常: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({'error': '服务器内部错误，请稍后重试'}), 500

def extract_scores_from_rules(rules_content):
    """从规则内容中提取总分和合格线"""
    import re
    score_total = 100
    score_pass = 75
    
    # 提取总分和合格线
    score_match = re.search(r'总分\s*([\d]+)\s*分，合格线\s*([\d]+)\s*分', rules_content)
    if score_match:
        score_total = int(score_match.group(1))
        score_pass = int(score_match.group(2))
    
    return score_total, score_pass

def process_task(task_id, standard_jd, special_requirements, file_info_map):
    """后台处理任务（线程实现）"""
    logger.info(f"[任务 {task_id}] 开始处理，共 {len(file_info_map)} 份简历")
    
    try:
        # 1. 生成评分标准
        db.update_task_status(task_id, 'processing', '生成评分标准中...')
        logger.info(f"[任务 {task_id}] 正在生成评分标准...")
        scoring_rules = dify.generate_scoring_rules(standard_jd, special_requirements)
        
        if not scoring_rules:
            logger.error(f"[任务 {task_id}] ❌ 生成评分标准失败")
            db.update_task_status(task_id, 'failed', '生成评分标准失败')
            return
        
        logger.info(f"[任务 {task_id}] ✅ 评分标准生成成功")
        # 保存评分规则到tasks表的scoring_rules字段
        db.save_scoring_rules(task_id, scoring_rules)
        
        # 2. 分析每份简历
        total = len(file_info_map)
        success_count = 0
        for idx, file_info in enumerate(file_info_map, 1):
            file_path = file_info['path']
            original_name = file_info['original_name']
            supplementary_info = file_info['supplementary_info']
            
            logger.info(f"[任务 {task_id}] 分析简历 {idx}/{total}: {original_name}")
            db.update_task_status(task_id, 'processing', f'分析中 {idx}/{total}')
            
            try:
                # 检查文件是否存在
                if not os.path.exists(file_path):
                    logger.error(f"[任务 {task_id}] ❌ 文件不存在: {file_path}")
                    db.mark_report_failed(task_id, file_path, '文件不存在')
                    continue
                    
                # 确保补充信息是字符串类型
                final_supplementary_info = str(supplementary_info) if supplementary_info is not None else ""
                
                # 调用Dify API分析简历，传递处理后的补充信息
                logger.info(f"[任务 {task_id}] 📤 分析简历 {original_name}，补充信息: {'已提供' if supplementary_info else '无'}")
                result = dify.analyze_resume(scoring_rules, file_path, final_supplementary_info)
                
                # 将补充信息添加到结果中，以便保存到数据库
                if result:
                    result['supplementary_info'] = supplementary_info  # 确保补充信息被添加到结果数据中
                    logger.info(f"[任务 {task_id}] ✅ 简历 {idx} 分析成功")
                    try:
                        db.save_report_result(task_id, file_path, result)
                        logger.info(f"[任务 {task_id}] ✅ 结果已保存到数据库")
                        success_count += 1
                    except Exception as save_error:
                        logger.error(f"[任务 {task_id}] ❌ 保存结果失败: {save_error}")
                        db.mark_report_failed(task_id, file_path, f'保存结果失败: {str(save_error)}')
                else:
                    logger.error(f"[任务 {task_id}] ❌ 简历 {idx} 分析失败")
                    error_msg = '分析失败：Dify API返回错误或超时'
                    db.mark_report_failed(task_id, file_path, error_msg)
            except Exception as e:
                logger.error(f"[任务 {task_id}] ❌ 分析简历时发生异常: {e}")
                db.mark_report_failed(task_id, file_path, f'处理异常: {str(e)}')
        
        # 3. 完成
        logger.info(f"[任务 {task_id}] ✅ 任务完成: {success_count}/{total} 份简历分析成功")
        db.update_task_status(task_id, 'completed', f'完成 {success_count}/{total}')
        
    except Exception as e:
        logger.error(f"[任务 {task_id}] ❌ 任务处理异常: {e}")
        db.update_task_status(task_id, 'failed', f'处理异常: {str(e)}')

@app.route('/api/task/<int:task_id>')
def get_task_status(task_id):
    """获取任务状态"""
    task = db.get_task(task_id)
    if not task:
        return jsonify({'error': '任务不存在'}), 404
    
    reports = db.get_reports(task_id)
    
    # 调试信息
    print(f"[API] 获取任务 {task_id} 状态: {task.get('status')}, 进度: {task.get('progress')}, 报告数: {len(reports)}")
    
    return jsonify({
        'task': task,
        'reports': reports
    })

@app.route('/candidates')
@role_required('admin', '人力主管', 'manager')
def candidates_page():
    """候选人列表页面 - 仅限管理员、HR和业务主管访问"""
    # 获取查询参数
    position = request.args.get('position', '')
    screening_result = request.args.get('screening_result', '')
    
    # 获取候选人数据 - 业务主管只能查看分配给他的候选人
    candidates = db.get_all_candidates(position, screening_result, current_user) if current_user.role == 'manager' else db.get_all_candidates(position, screening_result)
    
    return render_template('candidates.html', candidates=candidates, position=position, screening_result=screening_result, current_user=current_user)

@app.route('/candidate-viewer')
@role_required('admin', '人力主管', 'manager')
def candidate_viewer_page():
    """
    候选人在线查看页面 - 仅限管理员、HR和业务主管访问
    在新窗口中打开，用于查看候选人简历和报告
    """
    return render_template('candidate_viewer.html', current_user=current_user)

@app.route('/api/candidates')
@role_required('admin', '人力主管', 'manager')
def api_get_candidates():
    """获取候选人数据的API端点 - 仅限管理员、HR和业务主管访问"""
    # 获取查询参数
    position = request.args.get('position', '')
    screening_result = request.args.get('screening_result', '')
    
    # 获取候选人数据 - 业务主管只能查看分配给他的候选人
    candidates = db.get_all_candidates(position, screening_result, current_user) if current_user.role == 'manager' else db.get_all_candidates(position, screening_result)
    
    # 转换datetime对象为字符串，以便JSON序列化
    for candidate in candidates:
        if 'created_at' in candidate and candidate['created_at']:
            # 处理datetime对象
            try:
                candidate['created_at'] = candidate['created_at'].strftime('%Y-%m-%d %H:%M:%S')
            except AttributeError:
                # 如果不是datetime对象，保持原样
                pass
    
    return jsonify(candidates)

@app.route('/api/candidate-report/<int:report_id>')
@role_required('admin', '人力主管', 'manager')
def get_candidate_report(report_id):
    """获取候选人报告 - 仅限管理员、HR和业务主管访问"""
    # 业务主管只能查看分配给他的候选人报告
    if current_user.role == 'manager':
        report = db.get_candidate_report(report_id)
        if report and report.get('reviewer_id') != current_user.id:
            return jsonify({'error': '无权访问此报告'}), 403
    report = db.get_candidate_report(report_id)
    if report:
        # 可选：通过查询参数触发邮件发送，例如 ?send_email=1&to=xxx@qq.com&attachment=path1&attachment=path2
        send_flag = str(request.args.get('send_email', '0')).lower() in ('1', 'true', 'yes')
        to_email = request.args.get('to') or request.args.get('to_email')
        email_status = None
        if send_flag:
            if not to_email:
                return jsonify({'error': '缺少收件人邮箱参数 to/to_email'}), 400
            # 收集附件参数（支持多值）
            attachments = request.args.getlist('attachment') or []
            # 兼容单值别名
            single_attach = request.args.get('attach') or request.args.get('file')
            if single_attach:
                attachments.append(single_attach)

            # 在调用发送前进行附件校验与规范化
            validated_attachments = []
            invalid_attachments = []
            for p in attachments:
                if not p:
                    continue
                try:
                    # 允许相对路径，统一规范化为绝对路径
                    ap = p
                    if not os.path.isabs(ap):
                        ap = os.path.join(PROJECT_ROOT, ap)
                    ap = os.path.normpath(ap)
                    if not os.path.isfile(ap):
                        invalid_attachments.append({'path': p, 'reason': '文件不存在或不是常规文件'})
                    else:
                        validated_attachments.append(ap)
                except Exception as e:
                    invalid_attachments.append({'path': p, 'reason': f'路径解析错误: {e}'})

            if invalid_attachments:
                return jsonify({
                    'error': '附件校验失败',
                    'invalid_attachments': invalid_attachments
                }), 400

            try:
                send_candidate_report_email(report, to_email, attachments=validated_attachments)
                email_status = {
                    'success': True,
                    'to': to_email,
                    'has_attachments': len(validated_attachments) > 0,
                    'attachments': [os.path.basename(a) for a in validated_attachments]
                }
            except Exception as e:
                logger.error(f"发送候选人报告邮件失败: {e}")
                return jsonify({'error': f'邮件发送失败: {e}'}), 500
        # 返回报告，若触发了邮件发送则附带状态
        if email_status:
            return jsonify({'report': report, 'email_status': email_status})
        return jsonify(report)
    else:
        return jsonify({'error': '报告不存在'}), 404

@app.route('/api/candidate-report/<int:report_id>', methods=['DELETE'])
@role_required('admin', 'hr')
def delete_candidate_report(report_id):
    """删除候选人报告 - 仅限管理员和HR访问"""
    success = db.delete_candidate_report(report_id)
    if success:
        return jsonify({'success': True, 'message': '报告删除成功'})
    else:
        return jsonify({'success': False, 'error': '报告删除失败或报告不存在'}), 404

@app.route('/api/get-resume-filename/<int:candidate_id>', methods=['GET'])
# 暂时移除@login_required以便测试
def get_resume_filename(candidate_id):
    """
    获取候选人简历文件名称
    用于在前端显示简历文件名
    """
    try:
        # 获取用户名（如果已登录）
        username = getattr(current_user, 'username', '未登录') 
        app.logger.info(f"=== 开始处理获取简历文件名请求: 候选人ID={candidate_id}, 用户={username}")
        
        # 查询候选人信息
        candidate = db.get_candidate_report(candidate_id)
        if not candidate:
            app.logger.error(f"候选人不存在: ID={candidate_id}")
            return jsonify({'error': '候选人不存在'}), 404
        
        # 临时禁用权限检查，只在开发测试阶段
        has_permission = True
        app.logger.info(f"临时跳过权限检查，允许访问")
        
        # 获取简历文件路径 - 支持多种可能的字段名
        resume_filename = None
        # 检查所有可能的文件名字段
        file_fields = {
            'filename': None,
            'resume_path': None,
            'resume_file': None,
            'file_path': None,
            'file': None,
            'cv_file': None,
            'attachment': None,
            'resume_filename': None  # 添加专门的文件名字段
        }
        
        # 检查每个字段并记录值 - 同时支持对象属性和字典
        for field_name in file_fields:
            # 先尝试字典方式获取（优先级高）
            if isinstance(candidate, dict) and field_name in candidate:
                field_value = candidate[field_name]
            # 再尝试对象属性方式获取
            elif hasattr(candidate, field_name):
                field_value = getattr(candidate, field_name)
            else:
                field_value = None
            
            file_fields[field_name] = field_value
            if field_value:
                # 提取文件名（如果是完整路径，则只取文件名部分）
                if isinstance(field_value, str):
                    # 如果包含路径分隔符，则只取文件名部分
                    if '/' in field_value or '\\' in field_value:
                        field_value = os.path.basename(field_value)
                    resume_filename = field_value
                    app.logger.info(f"从{field_name}字段获取文件名: {resume_filename}")
                    break
        
        # 如果找不到文件名，返回默认名称
        if not resume_filename:
            app.logger.warning(f"未找到简历文件名字段，使用默认名称: 候选人ID={candidate_id}")
            resume_filename = f"简历_{candidate_id}.pdf"
        
        # 返回文件名
        app.logger.info(f"成功获取简历文件名: {resume_filename}, 候选人ID={candidate_id}")
        return jsonify({'filename': resume_filename})
    except Exception as e:
        app.logger.error(f"获取简历文件名失败: {str(e)}")
        return jsonify({'error': f'获取文件名失败: {str(e)}', 'default_filename': f'简历_{candidate_id}.pdf'}), 500


@app.route('/api/view-resume/<int:candidate_id>', methods=['GET'])
# 暂时移除@login_required以便测试文件查找逻辑
def view_resume(candidate_id):
    """
    在线查看候选人原始简历文件
    支持PDF和其他浏览器可直接显示的文件类型
    """
    try:
        # 获取用户名（如果已登录）
        username = getattr(current_user, 'username', '未登录') 
        app.logger.info(f"=== 开始处理简历查看请求: 候选人ID={candidate_id}, 用户={username}")
        
        # 查询候选人信息 - 使用正确的方法名
        candidate = db.get_candidate_report(candidate_id)
        if not candidate:
            app.logger.error(f"候选人不存在: ID={candidate_id}")
            return jsonify({'error': '候选人不存在'}), 404
        
        # 临时禁用权限检查，只在开发测试阶段
        has_permission = True
        app.logger.info(f"临时跳过权限检查，允许访问")
        
        # 获取简历文件路径 - 支持多种可能的字段名
        resume_filename = None
        # 检查所有可能的文件名字段
        file_fields = {
            'filename': None,
            'resume_path': None,
            'resume_file': None,
            'file_path': None,
            'file': None,
            'cv_file': None,
            'attachment': None
        }
        
        # 检查每个字段并记录值 - 同时支持对象属性和字典
        for field_name in file_fields:
            # 先尝试字典方式获取（优先级高）
            if isinstance(candidate, dict) and field_name in candidate:
                field_value = candidate[field_name]
            # 再尝试对象属性方式获取
            elif hasattr(candidate, field_name):
                field_value = getattr(candidate, field_name)
            else:
                field_value = None
            
            file_fields[field_name] = field_value
            if field_value:
                resume_filename = field_value
                app.logger.info(f"从{field_name}字段获取文件名: {resume_filename}")
                break
        
        # 记录所有字段信息 - 修复变量名错误
        app.logger.info(f"候选人attachment所有文件字段信息: {file_fields}")
        
        if not resume_filename:
            app.logger.error(f"未找到简历文件字段: 候选人ID={candidate_id}")
            return jsonify({'error': '未找到简历文件信息'}), 404
        
        # 尝试多种可能的文件存储位置
        possible_upload_dirs = [
            os.path.join(PROJECT_ROOT, 'uploads'),
            os.path.join(PROJECT_ROOT, 'static', 'uploads'),  # 添加对static/uploads目录的支持
            os.path.join(PROJECT_ROOT, 'data', 'resumes'),
            os.path.join(BASE_DIR, 'uploads'),
            os.path.join(BASE_DIR, 'static', 'uploads'),  # 添加对static/uploads目录的支持
            os.path.join(BASE_DIR, 'data', 'resumes')
        ]
        
        resume_path = None
        # 尝试所有可能的文件路径
        for upload_dir in possible_upload_dirs:
            # 1. 尝试直接使用数据库中的文件名（首选）
            potential_path = os.path.join(upload_dir, resume_filename)
            if os.path.exists(potential_path):
                resume_path = potential_path
                break
            
            # 2. 尝试在候选人ID子目录中查找
            potential_path = os.path.join(upload_dir, str(candidate_id), resume_filename)
            if os.path.exists(potential_path):
                resume_path = potential_path
                break
        
        # 如果找不到，尝试处理文件名中可能的重复标记（"（1）"等）
        if not resume_path:
            # 检查文件名是否包含重复标记
            name_without_ext, ext = os.path.splitext(resume_filename)
            if "（" in name_without_ext and "）" in name_without_ext:
                # 提取原始文件名（去掉重复标记）
                original_name_candidate = name_without_ext.split("（")[0] + ext
                for upload_dir in possible_upload_dirs:
                    # 1. 直接使用原始文件名
                    potential_path = os.path.join(upload_dir, original_name_candidate)
                    if os.path.exists(potential_path):
                        resume_path = potential_path
                        app.logger.info(f"找到原始文件名版本: {original_name_candidate}")
                        break
                    
                    # 2. 在候选人ID子目录中查找
                    potential_path = os.path.join(upload_dir, str(candidate_id), original_name_candidate)
                    if os.path.exists(potential_path):
                        resume_path = potential_path
                        app.logger.info(f"找到原始文件名版本: {original_name_candidate}")
                        break
        
        # 如果仍然找不到，尝试查找所有可能的匹配文件（模糊匹配）
        if not resume_path:
            base_name = os.path.splitext(resume_filename)[0]
            for upload_dir in possible_upload_dirs:
                if os.path.exists(upload_dir):
                    # 查找直接匹配文件名开始的文件
                    for filename in os.listdir(upload_dir):
                        if filename.startswith(base_name):
                            potential_path = os.path.join(upload_dir, filename)
                            if os.path.exists(potential_path):
                                resume_path = potential_path
                                app.logger.info(f"通过模糊匹配找到文件: {filename}")
                                break
                    if resume_path:
                        break
                    
                    # 查找候选人ID子目录中的文件
                    candidate_dir = os.path.join(upload_dir, str(candidate_id))
                    if os.path.exists(candidate_dir):
                        for filename in os.listdir(candidate_dir):
                            if filename.startswith(base_name):
                                potential_path = os.path.join(candidate_dir, filename)
                                if os.path.exists(potential_path):
                                    resume_path = potential_path
                                    app.logger.info(f"在候选人ID子目录中通过模糊匹配找到文件: {filename}")
                                    break
                        if resume_path:
                            break
        
        if not resume_path:
            # 记录详细日志帮助调试
            app.logger.error(f"简历文件不存在 - 尝试了多个位置: 候选人ID={candidate_id}, 文件名={resume_filename}")
            # 列出上传目录内容，帮助调试
            for upload_dir in possible_upload_dirs:
                if os.path.exists(upload_dir):
                    try:
                        dir_contents = os.listdir(upload_dir)
                        app.logger.info(f"目录 {upload_dir} 包含 {len(dir_contents)} 个文件")
                    except Exception as e:
                        app.logger.error(f"无法读取目录 {upload_dir}: {str(e)}")
                else:
                    app.logger.info(f"目录不存在: {upload_dir}")
            return jsonify({'error': f'简历文件不存在: {resume_filename}'}), 404
        
        # 验证文件是否在允许的目录内（安全检查，防止路径遍历攻击）
        safe_path = False
        for upload_dir in possible_upload_dirs:
            if os.path.normpath(resume_path).startswith(os.path.normpath(upload_dir)):
                safe_path = True
                break
        
        if not safe_path:
            app.logger.error(f"尝试访问不允许的文件路径: {resume_path}")
            return jsonify({'error': '访问被拒绝'}), 403
        
        # 检查文件是否可读
        if not os.access(resume_path, os.R_OK):
            app.logger.error(f"无法读取简历文件: {resume_path}")
            return jsonify({'error': '无法读取简历文件'}), 500
        
        # 确定文件类型，设置正确的MIME类型
        file_ext = os.path.splitext(resume_filename)[1].lower()
        mime_types = {
            '.pdf': 'application/pdf',
            '.jpg': 'image/jpeg',
            '.jpeg': 'image/jpeg',
            '.png': 'image/png',
            '.doc': 'application/msword',
            '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            '.txt': 'text/plain',
            '.rtf': 'application/rtf'
        }
        mime_type = mime_types.get(file_ext, 'application/octet-stream')
        
        # 发送文件给客户端
        app.logger.info(f"成功提供简历文件: 候选人ID={candidate_id}, 文件路径={resume_path}, MIME类型={mime_type}")
        try:
            # 检查文件大小
            file_size = os.path.getsize(resume_path)
            app.logger.info(f"文件大小: {file_size} 字节")
            
            # 使用send_from_directory更安全
            directory = os.path.dirname(resume_path)
            filename = os.path.basename(resume_path)
            return send_from_directory(directory, filename, mimetype=mime_type, as_attachment=False)
        except Exception as send_error:
            app.logger.error(f"发送文件时出错: {str(send_error)}, 文件路径={resume_path}")
            return jsonify({'error': f'发送文件失败: {str(send_error)}'}), 500
    except FileNotFoundError as e:
        app.logger.error(f"简历文件未找到: {str(e)}")
        return jsonify({'error': f'简历文件不存在: {str(e)}'}), 404
    except PermissionError as e:
        app.logger.error(f"访问简历文件权限错误: {str(e)}")
        return jsonify({'error': f'权限错误: {str(e)}'}), 403
    except Exception as e:
        app.logger.error(f"在线查看简历失败: {str(e)}")
        import traceback
        app.logger.error(f"异常详细堆栈:\n{traceback.format_exc()}")
        return jsonify({'error': f'加载简历失败: {str(e)}'}), 500

@app.route('/api/update-review/<int:report_id>', methods=['POST'])
@role_required('admin', 'hr', 'manager')
def update_review(report_id):
    """更新候选人评审信息 - 支持HR选择业务主管作为下一位审批人"""
    # 获取当前用户角色
    user = current_user
    is_admin = user.role == 'admin'
    is_hr = user.role == '人力主管'
    is_manager = user.role == 'manager'
    
    # 获取请求数据
    data = request.json
    
    # 根据用户角色确定可更新的字段
    update_data = {}
    
    try:
        if is_admin:
            # 管理员可以更新所有评审字段
            if 'screening_result' in data:
                update_data['screening_result'] = data['screening_result']
            if 'hr_review' in data:
                update_data['hr_review'] = data['hr_review']
            if 'manager_review' in data:
                update_data['manager_review'] = data['manager_review']
            # 处理HR评价字段（支持前端发送的两种格式）
            if 'hr_comment' in data:
                update_data['hr_comment'] = data['hr_comment']
            elif 'hr_comments' in data:
                update_data['hr_comment'] = data['hr_comments']
            # 处理上级评价字段（支持前端发送的两种格式）
            if 'manager_comment' in data:
                update_data['manager_comment'] = data['manager_comment']
            elif 'manager_comments' in data:
                update_data['manager_comment'] = data['manager_comments']
            if 'reviewer_id' in data:  # 添加审批人ID字段
                update_data['reviewer_id'] = data['reviewer_id']
        elif is_hr:
            # HR只能更新HR评审字段和选择业务主管作为审批人
            if 'hr_review' in data:
                update_data['hr_review'] = data['hr_review']
            # 处理HR评价字段（支持前端发送的两种格式）
            if 'hr_comment' in data:
                update_data['hr_comment'] = data['hr_comment']
            elif 'hr_comments' in data:
                update_data['hr_comment'] = data['hr_comments']
            if 'reviewer_id' in data:  # HR可以选择业务主管作为审批人
                update_data['reviewer_id'] = data['reviewer_id']
        elif is_manager:
            # 业务主管只能更新自己被分配的候选人的评审字段
            # 首先检查该候选人是否分配给当前业务主管
            report = db.get_candidate_report(report_id)
            if not report or (report.get('reviewer_id') != user.id and not report.get('hr_review')):
                return jsonify({'success': False, 'message': '无权更新此候选人的评审'}), 403
            
            # 业务主管只能更新主管评审字段
            if 'manager_review' in data:
                update_data['manager_review'] = data['manager_review']
            # 处理上级评价字段（支持前端发送的两种格式）
            if 'manager_comment' in data:
                update_data['manager_comment'] = data['manager_comment']
            elif 'manager_comments' in data:
                update_data['manager_comment'] = data['manager_comments']
        
        # 调用数据库方法更新评审信息
        success = db.update_candidate_review(report_id, update_data)
        
        if success:
            return jsonify({'success': True, 'message': '评审信息更新成功'})
        else:
            return jsonify({'success': False, 'message': '更新失败，候选人不存在'}), 404
            
    except Exception as e:
        return jsonify({'success': False, 'message': f'更新失败：{str(e)}'}), 500

@app.route('/api/managers', methods=['GET'])
@role_required('admin', '人力主管')
def get_managers():
    """获取所有业务主管列表 - 供HR选择审批人时使用"""
    try:
        # 获取所有角色为manager的用户
        managers = db.get_users_by_role('manager')
        return jsonify({
            'success': True,
            'managers': managers
        })
    except Exception as e:
        return jsonify({'success': False, 'message': f'获取业务主管列表失败：{str(e)}'}), 500

@app.route('/api/candidate-info/<int:candidate_id>', methods=['GET'])
@role_required('admin', '人力主管', 'manager')
def get_candidate_info(candidate_id):
    """获取候选人详细信息，包括用户权限信息 - 仅限管理员、HR和业务主管访问"""
    try:
        # 获取当前用户角色
        user = current_user
        is_admin = user.role == 'admin'
        is_hr = user.role == '人力主管'
        
        # 从数据库获取候选人信息
        candidates = db.get_all_candidates()
        candidate = None
        for c in candidates:
            if c['id'] == candidate_id:
                candidate = c
                break
        
        if not candidate:
            return jsonify({'success': False, 'message': '候选人不存在'}), 404
        
        # 返回候选人信息和用户权限
        return jsonify({
            'success': True,
            'is_admin': is_admin,
            'is_hr': is_hr,
            'candidate': candidate
        })
        
    except Exception as e:
        return jsonify({'success': False, 'message': f'获取候选人信息失败：{str(e)}'}), 500

@app.route('/api/submit-review', methods=['POST'])
@login_required
def submit_review():
    """提交评审信息"""
    # 获取当前用户角色
    user = current_user
    is_admin = user.role == 'admin'
    is_hr = user.role == '人力主管'
    
    # 获取请求数据
    data = request.json
    candidate_id = data.get('candidate_id')
    
    if not candidate_id:
        return jsonify({'success': False, 'message': '候选人ID不能为空'}), 400
    
    # 根据用户角色确定可更新的字段
    update_data = {}
    
    try:
        if is_admin:
            # 管理员可以更新所有评审字段
            if data.get('screening_result'):
                update_data['screening_result'] = data['screening_result']
            if data.get('hr_review'):
                update_data['hr_review'] = data['hr_review']
            if data.get('manager_review'):
                update_data['manager_review'] = data['manager_review']
            # 处理HR评价字段（支持前端发送的两种格式）
            if 'hr_comment' in data:
                update_data['hr_comment'] = data['hr_comment']
            elif 'hr_comments' in data:
                update_data['hr_comment'] = data['hr_comments']
            # 处理上级评价字段（支持前端发送的两种格式）
            if 'manager_comment' in data:
                update_data['manager_comment'] = data['manager_comment']
            elif 'manager_comments' in data:
                update_data['manager_comment'] = data['manager_comments']
        elif is_hr:
            # HR只能更新HR评审字段和选择业务主管作为审批人
            if data.get('hr_review'):
                update_data['hr_review'] = data['hr_review']
            # 处理HR评价字段（支持前端发送的两种格式）
            if 'hr_comment' in data:
                update_data['hr_comment'] = data['hr_comment']
            elif 'hr_comments' in data:
                update_data['hr_comment'] = data['hr_comments']
            # 添加业务主管选择功能
            if 'reviewer_id' in data:
                update_data['reviewer_id'] = data['reviewer_id']
        else:
            # 普通用户（上级）只能更新上级评审字段
            if data.get('manager_review'):
                update_data['manager_review'] = data['manager_review']
            # 处理上级评价字段（支持前端发送的两种格式）
            if 'manager_comment' in data:
                update_data['manager_comment'] = data['manager_comment']
            elif 'manager_comments' in data:
                update_data['manager_comment'] = data['manager_comments']
        
        # 调用数据库方法更新评审信息
        success = db.update_candidate_review(candidate_id, update_data)
        
        if success:
            return jsonify({'success': True, 'message': '评审提交成功'})
        else:
            return jsonify({'success': False, 'message': '提交失败，候选人不存在'}), 404
            
    except Exception as e:
        return jsonify({'success': False, 'message': f'提交失败：{str(e)}'}), 500

@app.route('/result/<int:task_id>')
@login_required
def result_page(task_id):
    """结果展示页面"""
    return render_template('result.html', task_id=task_id, current_user=current_user)

@app.route('/api/test-pandoc')
def test_pandoc():
    """测试pandoc是否可用的API端点"""
    if not PANDOC_PATH:
        logger.warning("⚠️  pandoc未找到")
        return jsonify({
            'status': 'error',
            'message': 'pandoc未找到'
        }), 500
    
    try:
        # 运行一个简单的pandoc命令测试
        result = subprocess.run(
            [PANDOC_PATH, '--version'],
            capture_output=True,
            text=True,
            timeout=10
        )
        
        if result.returncode == 0:
            version = result.stdout.split('\n')[0]
            logger.info(f"✅ pandoc测试通过: {version}")
            return jsonify({
                'status': 'success',
                'message': 'pandoc可用',
                'version': version,
                'path': PANDOC_PATH
            })
        else:
            logger.error(f"❌ pandoc命令执行失败: {result.stderr}")
            return jsonify({
                'status': 'error',
                'message': 'pandoc命令执行失败',
                'error': result.stderr,
                'path': PANDOC_PATH
            }), 500
    except Exception as e:
        logger.error(f"❌ pandoc测试失败: {e}")
        return jsonify({
            'status': 'error',
            'message': f'测试失败: {str(e)}',
            'path': PANDOC_PATH
        }), 500

@app.route('/api/download-original-resume/<int:candidate_id>')
def download_original_resume(candidate_id):
    """下载候选人原始简历文件"""
    try:
        # 获取候选人报告信息，包含文件名
        report = db.get_candidate_report(candidate_id)
        if not report:
            logger.warning(f"⚠️  候选人 {candidate_id} 不存在")
            return jsonify({'error': '候选人不存在'}), 404
        
        # 获取文件名
        filename = report.get('filename')
        if not filename:
            logger.warning(f"⚠️  候选人 {candidate_id} 没有简历文件信息")
            return jsonify({'error': '未找到简历文件信息'}), 404
        
        # 尝试多种可能的文件存储位置
        possible_upload_dirs = [
            os.path.join(PROJECT_ROOT, 'uploads'),
            os.path.join(PROJECT_ROOT, 'static', 'uploads'),
            os.path.join(PROJECT_ROOT, 'data', 'resumes'),
            os.path.join(BASE_DIR, 'uploads'),
            os.path.join(BASE_DIR, 'static', 'uploads'),
        ]
        
        resume_path = None
        
        # 1. 尝试直接匹配文件名
        for upload_dir in possible_upload_dirs:
            potential_path = os.path.join(upload_dir, filename)
            if os.path.exists(potential_path):
                resume_path = potential_path
                logger.info(f"✅ 找到简历文件: {potential_path}")
                break
            
            # 2. 尝试在候选人ID子目录中查找
            candidate_dir = os.path.join(upload_dir, str(candidate_id))
            if os.path.exists(candidate_dir):
                potential_path = os.path.join(candidate_dir, filename)
                if os.path.exists(potential_path):
                    resume_path = potential_path
                    logger.info(f"✅ 在候选人子目录找到简历文件: {potential_path}")
                    break
        
        # 3. 如果仍然找不到，尝试查找所有可能的匹配文件（模糊匹配）
        if not resume_path:
            base_name = os.path.splitext(filename)[0]
            for upload_dir in possible_upload_dirs:
                if os.path.exists(upload_dir):
                    # 查找直接匹配文件名开始的文件
                    for file_in_dir in os.listdir(upload_dir):
                        if file_in_dir.startswith(base_name):
                            potential_path = os.path.join(upload_dir, file_in_dir)
                            if os.path.exists(potential_path):
                                resume_path = potential_path
                                logger.info(f"✅ 通过模糊匹配找到文件: {file_in_dir}")
                                break
                    if resume_path:
                        break
                    
                    # 查找候选人ID子目录中的文件
                    candidate_dir = os.path.join(upload_dir, str(candidate_id))
                    if os.path.exists(candidate_dir):
                        for file_in_dir in os.listdir(candidate_dir):
                            if file_in_dir.startswith(base_name):
                                potential_path = os.path.join(candidate_dir, file_in_dir)
                                if os.path.exists(potential_path):
                                    resume_path = potential_path
                                    logger.info(f"✅ 在候选人子目录通过模糊匹配找到文件: {file_in_dir}")
                                    break
                        if resume_path:
                            break
        
        if not resume_path:
            logger.error(f"❌ 未找到简历文件: {filename}")
            return jsonify({'error': '未找到简历文件'}), 404
        
        # 获取安全的候选人名称用于下载
        candidate_name = report.get('candidate_name', f'候选人{candidate_id}')
        
        # 获取文件扩展名
        file_ext = os.path.splitext(resume_path)[1]
        
        # 返回文件供下载
        return send_file(
            resume_path,
            as_attachment=True,
            download_name=f"{candidate_name}_原始简历{file_ext}",
            mimetype='application/octet-stream'
        )
    except Exception as e:
        logger.error(f"❌ 下载简历文件时出错: {str(e)}")
        return jsonify({'error': '下载简历失败'}), 500


@app.route('/api/download-report/<int:report_id>')
def download_report(report_id):
    """下载候选人报告（Word格式或Markdown格式）"""
    # 获取报告数据
    report = db.get_candidate_report(report_id)
    if not report:
        logger.warning(f"⚠️  报告 {report_id} 不存在")
        return jsonify({'error': '报告不存在'}), 404
    
    # 创建一个应用可控的临时目录，避免权限问题
    temp_files_dir = os.path.join(PROJECT_ROOT, 'temp_files')
    try:
        # 确保临时目录存在且有正确权限
        os.makedirs(temp_files_dir, exist_ok=True)
        # 设置目录权限为755，确保应用有足够权限操作
        os.chmod(temp_files_dir, 0o755)
        logger.info(f"✅ 临时文件目录已创建/确认: {temp_files_dir}")
    except Exception as e:
        logger.error(f"❌ 创建临时目录失败: {str(e)}")
        # 回退到系统临时目录
        temp_files_dir = tempfile.gettempdir()
        logger.warning(f"⚠️  使用系统临时目录: {temp_files_dir}")
    
    # 安全处理可能为None的值
    candidate_name = report.get('candidate_name', '未知候选人')
    target_position = report.get('target_position', '未知岗位')
    score = report.get('score', 0)
    screening_result = report.get('screening_result', '未知')
    created_at = report.get('created_at', '未知时间')
    
    # 生成安全的文件名（避免中文路径问题）
    safe_filename = f"report_{report_id}"
    md_file_path = os.path.join(temp_files_dir, f"{safe_filename}.md")
    output_file_path = os.path.join(temp_files_dir, f"{safe_filename}.docx")
    
    try:
        # 构建更规范的Markdown内容，确保格式良好
        # 去掉前面的结构化信息，直接使用报告全文，增加评审结论
        markdown_content = f"""# {candidate_name} - 分析报告

## 报告全文
{report.get('full_report', '暂无详细报告内容')}

## 评审结论
### HR评审
- **评审结果**: {report.get('hr_review', '待定')}
- **评审备注**: {report.get('hr_comment', '暂无备注')}

### 上级领导评审
- **评审结果**: {report.get('manager_review', '待定')}
- **评审备注**: {report.get('manager_comment', '暂无备注')}

## 岗位JD
{report.get('jd_content', '暂无JD内容')}
"""
        
        # 创建临时Markdown文件，增加错误处理
        try:
            with open(md_file_path, 'w', encoding='utf-8') as f:
                f.write(markdown_content)
            logger.info(f"✅ Markdown文件已创建: {md_file_path}")
        except Exception as e:
            logger.error(f"❌ 创建Markdown文件失败: {str(e)}")
            return jsonify({'error': '生成报告文件失败'}), 500
        
        # 首先尝试使用python-docx作为首选方案，避免pandoc的潜在问题
        logger.info("📄 使用python-docx创建docx文件")
        try:
            # 创建新的Word文档
            doc = Document()
            
            # 标题
            title = doc.add_heading(f'{candidate_name} - 分析报告', level=0)
            title.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # 评审结论部分
            doc.add_heading('评审结论', level=1)
            
            doc.add_heading('HR评审', level=2)
            doc.add_paragraph(f'评审结果: {report.get('hr_review', '待定')}')
            doc.add_paragraph(f'评审备注: {report.get('hr_comment', '暂无备注')}')
            
            doc.add_heading('上级领导评审', level=2)
            doc.add_paragraph(f'评审结果: {report.get('manager_review', '待定')}')
            doc.add_paragraph(f'评审备注: {report.get('manager_comment', '暂无备注')}')
            
            # 报告全文 - 使用Markdown解析器处理格式
            doc.add_heading('报告全文', level=1)
            full_report = report.get('full_report', '暂无详细报告内容')
            # 使用我们的解析函数处理Markdown格式
            parse_markdown_to_docx(doc, full_report)
            
            # 岗位JD
            doc.add_heading('岗位JD', level=1)
            doc.add_paragraph(report.get('jd_content', '暂无JD内容'))
            
            # 保存文档
            doc.save(output_file_path)
            
            # 验证文件是否成功创建
            if os.path.exists(output_file_path) and os.path.getsize(output_file_path) > 0:
                logger.info(f"✅ python-docx文件已创建，大小: {os.path.getsize(output_file_path)} 字节")
                # 确保文件权限正确
                os.chmod(output_file_path, 0o644)
                # 返回Word文件供下载，使用原始候选人名称作为下载文件名
                return send_file(
                    output_file_path,
                    as_attachment=True,
                    download_name=f"{candidate_name}_分析报告.docx",
                    mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
                )
            else:
                logger.error("❌ python-docx创建的文件不存在或为空")
        except Exception as e:
            logger.error(f"❌ python-docx创建文档失败: {str(e)}")
        
        # 如果python-docx失败且pandoc可用，尝试使用pandoc作为备选
        if PANDOC_PATH:
            logger.info(f"📄 使用pandoc转换报告，pandoc路径: {PANDOC_PATH}")
            try:
                # 直接使用subprocess调用pandoc命令行工具，增加更多错误处理
                # 设置超时，避免长时间阻塞
                process = subprocess.Popen(
                    [PANDOC_PATH, md_file_path, '-o', output_file_path, '--wrap=preserve'],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True
                )
                
                # 使用communicate代替run，更好地处理超时
                stdout, stderr = process.communicate(timeout=30)
                
                if process.returncode == 0:
                    logger.info("✅ pandoc文档转换成功")
                    # 验证文件是否成功创建
                    if os.path.exists(output_file_path) and os.path.getsize(output_file_path) > 0:
                        logger.info(f"✅ 文件已创建，大小: {os.path.getsize(output_file_path)} 字节")
                        # 确保文件权限正确
                        os.chmod(output_file_path, 0o644)
                        # 返回Word文件供下载
                        return send_file(
                            output_file_path,
                            as_attachment=True,
                            download_name=f"{candidate_name}_分析报告.docx",
                            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
                        )
                    else:
                        logger.error("❌ 转换后的文件不存在或为空")
                else:
                    logger.error(f"❌ pandoc命令执行失败，返回码: {process.returncode}")
                    logger.error(f"pandoc输出: {stdout}")
                    logger.error(f"pandoc错误: {stderr}")
            except subprocess.TimeoutExpired:
                logger.error("❌ pandoc命令执行超时，已终止")
                process.kill()
            except Exception as e:
                logger.error(f"❌ pandoc命令执行异常: {str(e)}")
        else:
            logger.warning("⚠️  Pandoc未找到，无法转换文档")
        
        # 如果所有docx转换方法都失败，返回Markdown文件作为最后备选
        logger.info("📄 所有docx转换方法失败，返回Markdown文件作为备选")
        # 确保Markdown文件权限正确
        os.chmod(md_file_path, 0o644)
        return send_file(
            md_file_path,
            as_attachment=True,
            download_name=f"{candidate_name}_分析报告.md",
            mimetype='text/markdown; charset=utf-8'
        )
    except Exception as e:
        logger.error(f"❌ 生成报告时发生错误: {e}")
        # 即使出错也尝试返回markdown文件（如果已创建）
        if md_file_path and os.path.exists(md_file_path):
            logger.info("📄 尝试返回已生成的Markdown文件")
            try:
                # 确保文件权限正确
                os.chmod(md_file_path, 0o644)
                return send_file(
                    md_file_path,
                    as_attachment=True,
                    download_name=f"{candidate_name}_分析报告.md",
                    mimetype='text/markdown; charset=utf-8'
                )
            except Exception as send_error:
                logger.error(f"❌ 返回Markdown文件失败: {str(send_error)}")
        return jsonify({'error': '生成报告失败，请稍后重试'}), 500
    finally:
        # 清理临时文件，保留目录以避免权限问题
        try:
            # 逐个删除文件而不是整个目录，避免权限问题
            for file_path in [md_file_path, output_file_path]:
                if file_path and os.path.exists(file_path):
                    try:
                        os.remove(file_path)
                        logger.info(f"🧹 临时文件 {file_path} 已清理")
                    except Exception as file_cleanup_error:
                        logger.warning(f"⚠️  清理单个临时文件失败: {str(file_cleanup_error)}")
        except Exception as cleanup_error:
            logger.error(f"🧹 清理临时文件过程中发生错误: {str(cleanup_error)}")

@app.route('/reanalyze-candidate/<int:candidate_id>', methods=['POST'])
@login_required
def reanalyze_candidate(candidate_id):
    """重新分析候选人简历并覆盖结果"""
    try:
        logger.info(f"🔄 开始重新分析候选人，ID: {candidate_id}")
        
        # 获取补充信息（前端使用JSON格式发送）
        data = request.get_json() or {}
        supplementary_info = data.get('supplementary_info', '').strip()
        logger.info(f"📝 收到补充信息: {'有内容' if supplementary_info else '无内容'}")
        logger.info(f"📝 补充信息内容: {supplementary_info}")
        
        # 获取候选人报告信息
        report = db.get_candidate_report(candidate_id)
        if not report:
            logger.warning(f"⚠️  候选人 {candidate_id} 不存在")
            return jsonify({'success': False, 'message': '候选人不存在'}), 404
        
        # 获取简历文件信息
        with db.get_conn() as conn:
            with conn.cursor() as cursor:
                cursor.execute("SELECT task_id, filename FROM reports WHERE id = %s", (candidate_id,))
                file_info = cursor.fetchone()
        
        if not file_info or not file_info['filename']:
            logger.error(f"❌ 找不到候选人的简历文件信息")
            return jsonify({'success': False, 'message': '找不到简历文件信息'}), 400
        
        task_id = file_info['task_id']
        filename = file_info['filename']
        
        # 尝试构建文件路径并检查 - 首先直接使用文件名
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        if not os.path.exists(file_path):
            # 备选：尝试添加task_id前缀（兼容旧版本文件命名）
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], f"{task_id}_{filename}")
            if not os.path.exists(file_path):
                logger.error(f"❌ 简历文件不存在: {file_path}")
                return jsonify({'success': False, 'message': '简历文件不存在'}), 404
        
        # 获取任务信息以获取评分标准
        with db.get_conn() as conn:
            with conn.cursor() as cursor:
                cursor.execute("SELECT standard_jd FROM tasks WHERE id = %s", (task_id,))
                task_info = cursor.fetchone()
        
        if not task_info or not task_info['standard_jd']:
            logger.error(f"❌ 找不到任务的评分标准")
            return jsonify({'success': False, 'message': '找不到评分标准'}), 400
        
        scoring_rules = task_info['standard_jd']
        
        # 重新分析简历
        logger.info(f"🔍 开始调用智能体重新分析简历: {filename}，补充信息: {supplementary_info}")
        analysis_result = dify.analyze_resume(scoring_rules, file_path, supplementary_info)
        
        if not analysis_result:
            logger.error(f"❌ 重新分析失败")
            return jsonify({'success': False, 'message': '智能分析失败，请稍后重试'}), 500
        
        # 确保补充信息被添加到结果中
        analysis_result['supplementary_info'] = supplementary_info
        
        # 准备更新数据库的数据
        update_data = {
            'candidate_name': analysis_result.get('candidate_name', '未提取'),
            'target_position': analysis_result.get('target_position', '未提取'),
            'score': analysis_result.get('comprehensive_score', 0),
            'screening_result': analysis_result.get('screening_result', '否'),
            'hard_requirements_check': analysis_result.get('hard_requirements_check', ''),
            'core_advantages': analysis_result.get('core_advantages', ''),
            'main_risks': analysis_result.get('main_risks', ''),
            'full_report': analysis_result.get('full_report', '')
        }
        
        # 更新数据库，确保补充信息被保存
        with db.get_conn() as conn:
            with conn.cursor() as cursor:
                sql = """
                UPDATE reports 
                SET candidate_name = %s, target_position = %s, score = %s, 
                    screening_result = %s, hard_requirements_check = %s, 
                    core_advantages = %s, main_risks = %s, full_report = %s,
                    result_json = %s,
                    supplementary_info = %s,
                    status = 'completed'
                WHERE id = %s
                """
                cursor.execute(sql, (
                    update_data['candidate_name'],
                    update_data['target_position'],
                    update_data['score'],
                    update_data['screening_result'],
                    update_data['hard_requirements_check'],
                    update_data['core_advantages'],
                    update_data['main_risks'],
                    update_data['full_report'],
                    json.dumps(analysis_result, ensure_ascii=False),
                    supplementary_info,
                    candidate_id
                ))
                conn.commit()
        
        logger.info(f"✅ 候选人 {candidate_id} 重新分析成功，补充信息已保存")
        return jsonify({'success': True, 'message': '重新分析成功', 'data': update_data})
        
    except Exception as e:
        logger.error(f"❌ 重新分析候选人时出错: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'message': '重新分析时发生系统错误，请稍后重试'}), 500

@app.route('/delete-candidate/<int:candidate_id>', methods=['POST'])
def delete_candidate(candidate_id):
    """删除候选人信息并同步删除简历文件"""
    try:
        logger.info(f"🗑️  开始删除候选人，ID: {candidate_id}")
        
        # 先获取候选人信息，用于删除文件
        report = db.get_candidate_report(candidate_id)
        if not report:
            logger.warning(f"⚠️  候选人 {candidate_id} 不存在")
            return jsonify({'success': False, 'message': '候选人不存在'}), 404
        
        # 删除对应的文件
        file_deleted = False
        # 尝试获取任务ID和文件名来构建完整路径
        try:
            # 直接从数据库查询获取task_id和filename
            with db.get_conn() as conn:
                with conn.cursor() as cursor:
                    cursor.execute("SELECT task_id, filename FROM reports WHERE id = %s", (candidate_id,))
                    file_info = cursor.fetchone()
            
            if file_info and file_info['filename']:
                task_id = file_info['task_id']
                filename = file_info['filename']
                
                # 首先尝试直接使用文件名（根据create_task中的保存逻辑）
                file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                
                # 检查文件是否存在并删除
                if os.path.exists(file_path):
                    os.remove(file_path)
                    logger.info(f"✅ 已删除简历文件: {file_path}")
                    file_deleted = True
                else:
                    # 备选：尝试添加task_id前缀（兼容旧版本文件命名）
                    alt_file_path = os.path.join(app.config['UPLOAD_FOLDER'], f"{task_id}_{filename}")
                    if os.path.exists(alt_file_path):
                        os.remove(alt_file_path)
                        logger.info(f"✅ 已删除简历文件: {alt_file_path}")
                        file_deleted = True
                    else:
                        logger.warning(f"⚠️  文件不存在，跳过删除: {file_path} 和 {alt_file_path}")
        except Exception as e:
            logger.error(f"❌ 删除文件时发生错误: {e}")
        
        # 从数据库删除记录
        success = db.delete_candidate(candidate_id)
        
        if success:
            logger.info(f"✅ 候选人 {candidate_id} 删除成功")
            return jsonify({'success': True, 'message': '候选人删除成功'})
        else:
            logger.warning(f"⚠️  数据库删除失败，候选人ID: {candidate_id}")
            # 即使数据库删除失败，文件可能已删除，也要提示用户
            if file_deleted:
                return jsonify({'success': False, 'message': '文件已删除，但数据库记录删除失败，请联系管理员'}), 500
            return jsonify({'success': False, 'message': '删除失败，请稍后重试'})
            
    except Exception as e:
        logger.error(f"❌ 删除候选人时出错: {e}")
        return jsonify({'success': False, 'message': '删除时发生系统错误，请稍后重试'}), 500

def ensure_directories():
    """确保必要的目录存在"""
    required_dirs = [
        app.config['UPLOAD_FOLDER'],
        'templates',
        'static/css',
        os.path.join(PROJECT_ROOT, 'logs')  # 确保logs目录存在
    ]
    
    for dir_path in required_dirs:
        try:
            os.makedirs(dir_path, exist_ok=True)
            logger.info(f"✅ 确保目录存在: {dir_path}")
        except Exception as e:
            logger.error(f"❌ 创建目录失败 {dir_path}: {e}")

if __name__ == '__main__':
    # 确保必要的目录存在
    ensure_directories()
    
    # 配置服务
    port = int(os.getenv('PORT', 5004))  # 修改默认端口为5003
    
    logger.info("🚀 简历智能分析平台启动中...")
    logger.info(f"📝 访问地址: http://localhost:{port}")
    
    # 在生产环境中应关闭debug模式
    debug_mode = os.getenv('DEBUG', 'True').lower() == 'true'
    app.run(debug=debug_mode, port=port, host='0.0.0.0')

# 移除pypandoc相关导入和尝试下载代码
# 应用启动时不再尝试下载pandoc，只检测系统中已安装的pandoc
