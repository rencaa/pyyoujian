#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
纯Python单文件邮件监控服务
无需HTML模板，所有功能集成在一个文件中
支持中文邮件显示和实时监控
"""

import imaplib
import email
import json
import time
import threading
import os
import sys
from datetime import datetime
from email.header import decode_header
from flask import Flask, jsonify, request
import logging
import signal
import urllib.request
import urllib.parse
import json

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('email_service.log', encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

app = Flask(__name__)

class EmailService:
    def __init__(self):
        self.config = {}
        self.latest_email = None  # 恢复为只存储最新一封邮件
        self.check_interval = 5
        self.running = False
        self.thread = None
        self.notification_url = "https://netmo99.cn/tz/qytw.php"
        
    def load_config(self):
        """加载配置文件"""
        try:
            with open('email_config.json', 'r', encoding='utf-8') as f:
                config_data = json.load(f)
            
            # 适配新的配置文件格式
            if 'email_servers' in config_data and config_data['email_servers']:
                server_config = config_data['email_servers'][0]
                self.config = {
                    'imap_server': server_config['host'],
                    'imap_port': server_config['port'],
                    'username': server_config['username'],
                    'password': server_config['password']
                }
                logger.info("配置文件加载成功")
                return self.config
            else:
                # 兼容旧格式
                self.config = config_data
                logger.info("配置文件加载成功（旧格式）")
                return self.config
                
        except Exception as e:
            logger.error(f"加载配置文件失败: {e}")
            return None
    
    def decode_mime_words(self, s):
        """解码邮件头中的MIME编码"""
        if s is None:
            return ""
        decoded_fragments = []
        for decoded_string, charset in decode_header(s):
            if isinstance(decoded_string, bytes):
                try:
                    if charset:
                        decoded_string = decoded_string.decode(charset or 'utf-8')
                    else:
                        decoded_string = decoded_string.decode('utf-8')
                except UnicodeDecodeError:
                    decoded_string = decoded_string.decode('gbk', errors='ignore')
            decoded_fragments.append(str(decoded_string))
        return ''.join(decoded_fragments)
    
    def get_email_body(self, msg):
        """提取邮件正文内容"""
        body = ""
        if msg.is_multipart():
            for part in msg.walk():
                content_type = part.get_content_type()
                content_disposition = str(part.get("Content-Disposition"))
                
                if content_type == "text/plain" and "attachment" not in content_disposition:
                    try:
                        body = part.get_payload(decode=True).decode('utf-8')
                    except UnicodeDecodeError:
                        try:
                            body = part.get_payload(decode=True).decode('gbk')
                        except:
                            body = part.get_payload(decode=True).decode('utf-8', errors='ignore')
                    break
        else:
            try:
                body = msg.get_payload(decode=True).decode('utf-8')
            except UnicodeDecodeError:
                try:
                    body = msg.get_payload(decode=True).decode('gbk')
                except:
                    body = msg.get_payload(decode=True).decode('utf-8', errors='ignore')
        
        return body.strip()
    
    def check_emails(self):
        """检查邮箱中的最新邮件，并自动删除除最新外的所有邮件"""
        try:
            config = self.config
            mail = imaplib.IMAP4_SSL(config['imap_server'], config['imap_port'])
            mail.login(config['username'], config['password'])
            mail.select('INBOX')
            
            status, messages = mail.search(None, 'ALL')
            if status != 'OK':
                logger.warning("未找到邮件")
                mail.logout()
                return None
            
            message_ids = messages[0].split()
            if not message_ids:
                logger.info("邮箱为空")
                mail.logout()
                return None
            
            # 自动删除除最新邮件外的所有邮件
            if len(message_ids) > 1:
                old_message_ids = message_ids[:-1]  # 除最后一封外的所有邮件
                for msg_id in old_message_ids:
                    mail.store(msg_id, '+FLAGS', '\\Deleted')
                mail.expunge()
                logger.info(f"已自动删除 {len(old_message_ids)} 封旧邮件")
            
            latest_id = message_ids[-1]
            status, msg_data = mail.fetch(latest_id, '(RFC822)')
            
            if status != 'OK':
                logger.error("获取邮件失败")
                mail.logout()
                return None
            
            raw_email = msg_data[0][1]
            email_message = email.message_from_bytes(raw_email)
            
            subject = self.decode_mime_words(email_message['Subject'])
            
            # 提取发件人邮箱地址
            from_header = self.decode_mime_words(email_message['From'])
            from_addr = from_header
            
            # 从发件人字符串中提取邮箱地址
            import re
            email_match = re.search(r'<([^>]+@[^>]+)>', from_header)
            if email_match:
                from_addr = email_match.group(1)  # 提取尖括号内的邮箱
            elif re.search(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b', from_header):
                from_addr = re.search(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b', from_header).group(0)
            else:
                from_addr = from_header.strip()
            
            # 将英文时间完全转换为中文显示
            date_str = self.decode_mime_words(email_message['Date'])
            try:
                # 英文月份到中文的映射
                month_map = {
                    'Jan': '1月', 'Feb': '2月', 'Mar': '3月', 'Apr': '4月',
                    'May': '5月', 'Jun': '6月', 'Jul': '7月', 'Aug': '8月',
                    'Sep': '9月', 'Oct': '10月', 'Nov': '11月', 'Dec': '12月'
                }
                
                # 英文星期到中文的映射
                weekday_map = {
                    'Mon': '周一', 'Tue': '周二', 'Wed': '周三',
                    'Thu': '周四', 'Fri': '周五', 'Sat': '周六', 'Sun': '周日'
                }
                
                # 清理时间字符串，移除时区信息
                clean_date = date_str
                if '+' in clean_date:
                    clean_date = clean_date.split('+')[0]
                elif '-' in clean_date and len(clean_date.split('-')[-1]) == 4:
                    clean_date = clean_date.rsplit('-', 1)[0]
                
                # 分割并处理时间部分
                parts = clean_date.strip().split()
                if len(parts) >= 5:
                    # 提取各个部分
                    weekday = weekday_map.get(parts[0], parts[0])
                    day = parts[1]
                    month = month_map.get(parts[2], parts[2])
                    year = parts[3]
                    time_part = parts[4]
                    
                    # 构建纯中文格式：2025年9月13日 周六 01:51:28
                    date_str = f"{year}年{month}{day}日 {weekday} {time_part}"
                else:
                    # 备用格式处理
                    date_str = clean_date
                    
            except Exception:
                # 如果转换失败，保持原样
                pass
            
            body = self.get_email_body(email_message)
            
            mail.logout()
            
            return {
                'subject': subject,
                'from': from_addr,
                'date': date_str,
                'body': body
            }
            
        except Exception as e:
            logger.error(f"检查邮件时出错: {e}")
            return None
    
    def monitor_emails(self):
        """邮件监控主循环"""
        while self.running:
            try:
                email_data = self.check_emails()
                if email_data:
                    if not self.latest_email or email_data['subject'] != self.latest_email.get('subject'):
                        self.latest_email = email_data
                        logger.info(f"发现新邮件: {email_data['subject']}")
                        # 发送通知
                        self.send_notification(email_data)
                    else:
                        logger.debug("邮件未更新")
                else:
                    self.latest_email = None
                    logger.debug("邮箱为空")
                
                time.sleep(self.check_interval)
                
            except Exception as e:
                logger.error(f"监控循环出错: {e}")
                time.sleep(self.check_interval)
    
    def start_monitoring(self):
        """开始邮件监控"""
        if self.running:
            logger.warning("监控已在运行中")
            return
        
        if not self.load_config():
            logger.error("无法加载配置，无法启动监控")
            return
        
        self.running = True
        self.thread = threading.Thread(target=self.monitor_emails, daemon=True)
        self.thread.start()
        logger.info("邮件监控已启动")
    
    def stop_monitoring(self):
        """停止邮件监控"""
        if not self.running:
            logger.warning("监控未在运行")
            return
        
        self.running = False
        if self.thread:
            self.thread.join(timeout=1)
        logger.info("邮件监控已停止")
    
    def get_latest_email(self):
        """获取最新邮件"""
        return self.latest_email
    
    def send_notification(self, email_data):
        """发送新邮件通知到指定地址"""
        if not email_data:
            return
        
        try:
            # 提取发件人昵称（从发件人地址中提取）
            sender_nickname = email_data['from']
            if '@' in sender_nickname:
                sender_nickname = sender_nickname.split('@')[0]
            
            # 准备通知数据（修复字段顺序：邮箱地址和正文交换）
            notification_data = {
                "title": sender_nickname,
                "content": email_data['body'][:200] + "..." if len(email_data['body']) > 200 else email_data['body'],
                "digest": email_data['from']
            }
            
            # 使用标准库发送POST请求
            json_data = json.dumps(notification_data).encode('utf-8')
            
            req = urllib.request.Request(
                self.notification_url,
                data=json_data,
                headers={
                    'Content-Type': 'application/json',
                    'User-Agent': 'EmailMonitor/1.0'
                },
                method='POST'
            )
            
            with urllib.request.urlopen(req, timeout=10) as response:
                if response.getcode() == 200:
                    logger.info(f"通知发送成功: {sender_nickname}")
                else:
                    logger.warning(f"通知发送失败，状态码: {response.getcode()}")
                
        except urllib.error.URLError as e:
            logger.error(f"通知发送失败: {e}")
        except Exception as e:
            logger.error(f"通知发送异常: {e}")
    
    def delete_all_emails(self):
        """删除所有邮件"""
        try:
            config = self.config
            mail = imaplib.IMAP4_SSL(config['imap_server'], config['imap_port'])
            mail.login(config['username'], config['password'])
            mail.select('INBOX')
            
            status, messages = mail.search(None, 'ALL')
            if status == 'OK':
                for num in messages[0].split():
                    mail.store(num, '+FLAGS', '\\Deleted')
                mail.expunge()
                logger.info("所有邮件已删除")
            
            mail.close()
            mail.logout()
            self.latest_email = None
            return True
            
        except Exception as e:
            logger.error(f"删除邮件失败: {e}")
            return False

# 全局服务实例
email_service = EmailService()

# 定义路由
@app.route('/')
def index():
    """主页 - 内嵌HTML，无需外部模板"""
    config = email_service.load_config()
    if not config:
        return """
        <!DOCTYPE html>
        <html><head><title>错误</title></head><body>
        <h1>❌ 配置文件加载失败</h1>
        <p>请检查 email_config.json 文件是否正确配置</p>
        </body></html>
        """
    
    email_data = email_service.get_latest_email()
    
    # 内嵌完整的HTML页面
    html_template = f"""
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>📧 纯Python邮件监控中心</title>
    <style>
        * {{ margin: 0; padding: 0; box-sizing: border-box; }}
        
        body {{
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', 'PingFang SC', 'Microsoft YaHei', sans-serif;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
            padding: 20px;
            color: #2d3436;
        }}
        
        .container {{
            max-width: 900px;
            margin: 0 auto;
            background: #ffffff;
            border-radius: 20px;
            box-shadow: 0 20px 60px rgba(0, 0, 0, 0.1);
            overflow: hidden;
            animation: fadeIn 0.5s ease-in;
        }}
        
        @keyframes fadeIn {{
            from {{ opacity: 0; transform: translateY(20px); }}
            to {{ opacity: 1; transform: translateY(0); }}
        }}
        
        .header {{
            background: linear-gradient(135deg, #00b894 0%, #00a085 100%);
            color: white;
            padding: 40px 30px;
            text-align: center;
            position: relative;
            overflow: hidden;
        }}
        
        .header::before {{
            content: '';
            position: absolute;
            top: -50%;
            left: -50%;
            width: 200%;
            height: 200%;
            background: linear-gradient(45deg, transparent, rgba(255,255,255,0.1), transparent);
            animation: shimmer 3s infinite;
        }}
        
        @keyframes shimmer {{
            0% {{ transform: translateX(-100%) translateY(-100%) rotate(45deg); }}
            100% {{ transform: translateX(100%) translateY(100%) rotate(45deg); }}
        }}
        
        .header h1 {{
            font-size: 32px;
            font-weight: 700;
            margin-bottom: 8px;
            position: relative;
            z-index: 1;
        }}
        
        .header p {{
            opacity: 0.9;
            font-size: 18px;
            position: relative;
            z-index: 1;
        }}
        
        .info-bar {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding: 25px 30px;
            background: #f8f9fa;
            border-bottom: 1px solid #e9ecef;
            flex-wrap: wrap;
            gap: 15px;
        }}
        
        .info-item {{
            display: flex;
            align-items: center;
            gap: 8px;
            color: #495057;
            font-size: 15px;
            font-weight: 500;
        }}
        
        .status-badge {{
            display: inline-block;
            padding: 4px 12px;
            border-radius: 20px;
            font-size: 12px;
            font-weight: 600;
            color: white;
        }}
        
        .status-active {{ background: #28a745; }}
        .status-inactive {{ background: #6c757d; }}
        
        .controls {{
            display: flex;
            gap: 10px;
            align-items: center;
        }}
        
        .btn {{
            background: linear-gradient(135deg, #0984e3 0%, #74b9ff 100%);
            color: white;
            border: none;
            padding: 12px 24px;
            border-radius: 8px;
            cursor: pointer;
            font-size: 14px;
            font-weight: 600;
            transition: all 0.3s ease;
            position: relative;
            overflow: hidden;
        }}
        
        .btn:hover {{
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(0, 0, 0, 0.2);
        }}
        
        .btn:active {{
            transform: translateY(0);
        }}
        
        .btn.secondary {{
            background: linear-gradient(135deg, #6c757d 0%, #868e96 100%);
        }}
        
        .btn.success {{
            background: linear-gradient(135deg, #28a745 0%, #20c997 100%);
        }}
        
        .email-card {{
            padding: 30px;
            min-height: 300px;
        }}
        
        .email-content {{
            background: #f8f9fa;
            border: 1px solid #dee2e6;
            border-radius: 12px;
            padding: 25px;
            margin-bottom: 20px;
        }}
        
        .email-title {{
            font-size: 24px;
            font-weight: 700;
            color: #2d3436;
            margin-bottom: 20px;
            line-height: 1.4;
            word-break: break-word;
        }}
        
        .email-meta {{
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 20px;
            margin-bottom: 25px;
        }}
        
        .meta-item {{
            background: white;
            padding: 15px;
            border-radius: 8px;
            border-left: 4px solid #0984e3;
        }}
        
        .meta-label {{
            font-size: 12px;
            color: #6c757d;
            text-transform: uppercase;
            letter-spacing: 0.5px;
            margin-bottom: 5px;
            font-weight: 600;
        }}
        
        .meta-value {{
            font-size: 14px;
            color: #2d3436;
            font-weight: 500;
        }}
        
        .email-body {{
            background: white;
            border: 1px solid #e9ecef;
            border-radius: 8px;
            padding: 20px;
            font-size: 15px;
            line-height: 1.7;
            color: #495057;
            white-space: pre-wrap;
            word-wrap: break-word;
            max-height: 400px;
            overflow-y: auto;
        }}
        
        .empty-state {{
            text-align: center;
            padding: 80px 20px;
            color: #6c757d;
        }}
        
        .empty-state h2 {{
            font-size: 28px;
            margin-bottom: 10px;
            color: #495057;
        }}
        
        .empty-state p {{
            font-size: 16px;
            margin-bottom: 20px;
        }}
        
        .loading {{
            text-align: center;
            padding: 40px;
        }}
        
        .spinner {{
            border: 4px solid #f3f3f3;
            border-top: 4px solid #0984e3;
            border-radius: 50%;
            width: 40px;
            height: 40px;
            animation: spin 1s linear infinite;
            margin: 0 auto 15px;
        }}
        
        @keyframes spin {{
            0% {{ transform: rotate(0deg); }}
            100% {{ transform: rotate(360deg); }}
        }}
        
        .footer {{
            background: #f8f9fa;
            padding: 20px 30px;
            text-align: center;
            color: #6c757d;
            font-size: 14px;
            border-top: 1px solid #dee2e6;
        }}
        
        .update-time {{
            font-weight: 600;
            color: #0984e3;
        }}
        
        @media (max-width: 600px) {{
            .container {{ margin: 10px; border-radius: 15px; }}
            .header {{ padding: 30px 20px; }}
            .header h1 {{ font-size: 28px; }}
            .info-bar {{ flex-direction: column; text-align: center; }}
            .email-meta {{ grid-template-columns: 1fr; }}
            .controls {{ flex-direction: column; width: 100%; }}
            .btn {{ width: 100%; }}
        }}
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>邮件监控中心</h1>
            <p>陌颜域名邮件监控系统</p>
        </div>
        
        <div class="info-bar">
            <div class="info-item">
                <span>📧</span>
                <span>{config['username']}</span>
                <span class="status-badge status-active">在线</span>
            </div>
            <div class="info-item">
                <span>⏰</span>
                <span>检查间隔: {email_service.check_interval}秒</span>
            </div>
            <div class="controls">
                <button class="btn" onclick="toggleAutoRefresh()" id="autoBtn">自动刷新: 关闭</button>
                <button class="btn secondary" onclick="refreshEmail()">🔄 立即刷新</button>
            </div>
        </div>
        
        <div class="email-card">
            <div id="emailContent">
                {generate_email_content(email_data)}
            </div>
        </div>
        
        <div class="footer">
            <div>
                陌颜域名邮件监控系统
                <br>
                <span class="update-time">最后更新: <span id="lastUpdate">{datetime.now().strftime('%H:%M:%S')}</span></span>
            </div>
        </div>
    </div>

    <script>
        let autoRefreshInterval = null;
        let isAutoRefreshEnabled = false;
        let lastEmailHash = '';

        function generateEmailHash(email) {{
            if (!email) return '';
            return email.subject + email.from + email.date + email.body.substring(0, 100);
        }}

        function updateEmailContent() {{
            fetch('/api/email')
                .then(response => response.json())
                .then(data => {{
                    const contentDiv = document.getElementById('emailContent');
                    const currentHash = generateEmailHash(data.email);
                    
                    if (currentHash !== lastEmailHash) {{
                        lastEmailHash = currentHash;
                        
                        if (data.success && data.email) {{
                            contentDiv.innerHTML = `
                                <div class="email-content">
                                    <div class="email-title">${{data.email.subject}}</div>
                                    <div class="email-meta">
                                        <div class="meta-item">
                                            <div class="meta-label">👤 发件人</div>
                                            <div class="meta-value">${{data.email.from}}</div>
                                        </div>
                                        <div class="meta-item">
                                            <div class="meta-label">📅 发送时间</div>
                                            <div class="meta-value">${{data.email.date}}</div>
                                        </div>
                                    </div>
                                    <div class="email-body">${{data.email.body}}</div>
                                </div>
                            `;
                        }} else {{
                            contentDiv.innerHTML = `
                                <div class="empty-state">
                                    <h2>📭 暂无邮件</h2>
                                    <p>当前邮箱中没有邮件</p>
                                    <p>系统正在实时监控中...</p>
                                </div>
                            `;
                        }}
                        
                        document.getElementById('lastUpdate').textContent = new Date().toLocaleTimeString('zh-CN');
                    }}
                }})
                .catch(error => {{
                    console.error('获取邮件失败:', error);
                    document.getElementById('emailContent').innerHTML = `
                        <div class="empty-state">
                            <h2>❌ 获取失败</h2>
                            <p>无法获取邮件，请检查网络连接</p>
                            <button class="btn" onclick="refreshEmail()">重试</button>
                        </div>
                    `;
                }});
        }}

        function toggleAutoRefresh() {{
            const btn = document.getElementById('autoBtn');
            
            if (isAutoRefreshEnabled) {{
                clearInterval(autoRefreshInterval);
                autoRefreshInterval = null;
                isAutoRefreshEnabled = false;
                btn.textContent = '自动刷新: 关闭';
                btn.className = 'btn';
            }} else {{
                autoRefreshInterval = setInterval(updateEmailContent, 5000);
                isAutoRefreshEnabled = true;
                btn.textContent = '自动刷新: 开启';
                btn.className = 'btn success';
                updateEmailContent();
            }}
        }}

        function refreshEmail() {{
            updateEmailContent();
        }}

        // 页面加载完成后初始化
        document.addEventListener('DOMContentLoaded', function() {{
            updateEmailContent();
        }});

        // 键盘快捷键
        document.addEventListener('keydown', function(e) {{
            if (e.ctrlKey && e.key === 'r') {{
                e.preventDefault();
                refreshEmail();
            }}
        }});

        // 通知权限请求
        if ('Notification' in window && Notification.permission === 'default') {{
            Notification.requestPermission();
        }}
    </script>
</body>
</html>
    """
    
    return html_template

def generate_email_content(email_data):
    """生成邮件内容HTML"""
    if email_data:
        return f"""
        <div class="email-content">
            <div class="email-title">{email_data['subject']}</div>
            <div class="email-meta">
                <div class="meta-item">
                    <div class="meta-label">👤 发件人</div>
                    <div class="meta-value">{email_data['from']}</div>
                </div>
                <div class="meta-item">
                    <div class="meta-label">📅 发送时间</div>
                    <div class="meta-value">{email_data['date']}</div>
                </div>
            </div>
            <div class="email-body">{email_data['body']}</div>
        </div>
        """
    else:
        return """
        <div class="empty-state">
            <h2>📭 暂无邮件</h2>
            <p>当前邮箱中没有邮件</p>
            <p>系统正在实时监控中...</p>
        </div>
        """

# API端点
@app.route('/api/email', methods=['GET', 'POST'])
def api_email():
    """API端点：获取最新邮件数据 (支持GET和POST)"""
    email_data = email_service.get_latest_email()
    return jsonify({
        'success': bool(email_data),
        'email': email_data,
        'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        'method': request.method
    })

@app.route('/api/email/latest', methods=['POST'])
def api_email_post():
    """API端点：POST方式获取最新邮件数据"""
    try:
        # 支持空POST请求或带参数的POST请求
        data = request.get_json() if request.is_json else {}
        
        email_data = email_service.get_latest_email()
        
        response = {
            'success': bool(email_data),
            'email': email_data,
            'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'request_id': str(int(time.time() * 1000))
        }
        
        # 如果提供了额外的参数，可以在这里处理
        if data and 'format' in data and data['format'] == 'detailed':
            response['metadata'] = {
                'check_interval': email_service.check_interval,
                'service_running': email_service.running,
                'config_loaded': bool(email_service.config)
            }
            
        return jsonify(response), 200
        
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e),
            'timestamp': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        }), 500

@app.route('/api/config')
def api_config():
    """API端点：获取配置信息"""
    config = email_service.load_config()
    return jsonify({
        'username': config.get('username', '未知邮箱'),
        'imap_server': config.get('imap_server', '未知服务器')
    })

@app.route('/api/status')
def api_status():
    """API端点：获取服务状态"""
    return jsonify({
        'running': email_service.running,
        'latest_email': bool(email_service.latest_email),
        'check_interval': email_service.check_interval
    })

# 信号处理
def signal_handler(signum, frame):
    """信号处理函数"""
    logger.info("收到停止信号，正在关闭服务...")
    email_service.stop_monitoring()
    sys.exit(0)

if __name__ == '__main__':
    # 注册信号处理
    signal.signal(signal.SIGINT, signal_handler)
    signal.signal(signal.SIGTERM, signal_handler)
    
    # 启动邮件监控
    email_service.start_monitoring()
    
    # 启动Flask服务
    try:
        logger.info("启动纯Python单文件邮件监控服务...")
        logger.info("访问地址: http://127.0.0.1:5000")
        app.run(
            host='0.0.0.0',
            port=5003,
            debug=False,
            use_reloader=False
        )
    except KeyboardInterrupt:
        logger.info("正在关闭服务...")
        email_service.stop_monitoring()
    except Exception as e:
        logger.error(f"服务启动失败: {e}")
        email_service.stop_monitoring()