"""
邮件远程控制脚本（华为邮箱兼容版）
支持：1.HTML邮件解析 2.混合内容解码 3.华为邮箱适配
"""

import poplib
import smtplib
import os
import ctypes
import time
import logging
import configparser
import sys
import tempfile
import quopri
import html2text
from email import policy
from email.parser import BytesParser
from email.header import decode_header, Header
from email.utils import parseaddr
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from typing import Optional, Tuple, Dict, List

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('email_control.log'),
        logging.StreamHandler()
    ]
)

def load_config(config_path: str = 'email_config.ini') -> Dict:
    """安全加载配置文件"""
    config = configparser.ConfigParser(
        interpolation=configparser.ExtendedInterpolation(),
        allow_no_value=True
    )
    
    try:
        with open(config_path, 'r', encoding='utf-8-sig') as f:
            config.read_file(f)
    except Exception as e:
        raise ValueError(f"配置文件加载失败: {str(e)}")

    required_keys = ['smtp_server', 'pop_server', 'sender', 'authorized_sender', 'ttx_subject']
    for key in required_keys:
        if not config.get('settings', key, fallback=None):
            raise ValueError(f"缺少必要配置项: {key}")

    settings = {
        'smtp_server': config.get('settings', 'smtp_server'),
        'pop_server': config.get('settings', 'pop_server'),
        'sender': config.get('settings', 'sender'),
        'authorized_sender': config.get('settings', 'authorized_sender').lower(),
        'ttx_subject': config.get('settings', 'ttx_subject'),
        'poll_interval': config.getint('settings', 'poll_interval', fallback=300),
        'password': config.get('settings', 'password', fallback=os.getenv('EMAIL_PASSWORD'))
    }

    if not settings['password']:
        raise ValueError("必须配置密码或设置EMAIL_PASSWORD环境变量")

    platform = 'commands_win' if sys.platform.startswith('win') else 'commands_linux'
    if not config.has_section(platform):
        raise ValueError(f"缺少平台配置段: {platform}")
    
    settings['allowed_commands'] = {
        k.strip(): v.strip() for k, v in config.items(platform)
    }

    if '@' not in settings['authorized_sender']:
        raise ValueError("授权邮箱格式错误")

    return settings

try:
    CONFIG = load_config()
except Exception as e:
    logging.critical(str(e))
    sys.exit(1)

def decode_encoded_header(encoded_str: str) -> str:
    """增强邮件头解码"""
    try:
        parts = decode_header(encoded_str)
        decoded = []
        for content, charset in parts:
            if isinstance(content, bytes):
                try:
                    decoded.append(content.decode(charset or 'utf-8', 'replace'))
                except (LookupError, UnicodeDecodeError):
                    decoded.append(content.decode('utf-8', 'replace'))
            else:
                decoded.append(str(content))
        return ''.join(decoded)
    except Exception as e:
        logging.error(f"邮件头解码失败: {str(e)}")
        return "解码失败"

def extract_email_address(raw_address: str) -> str:
    """提取标准邮箱地址"""
    _, addr = parseaddr(raw_address)
    return addr.lower().strip()

def parse_email_headers(message) -> Dict[str, str]:
    """解析邮件头信息"""
    return {
        'From': extract_email_address(str(message.get('From', ''))),
        'Subject': decode_encoded_header(str(message.get('Subject', '')))
    }

def get_email_content(msg) -> str:
    """增强内容提取（支持HTML/混合编码）"""
    content = []
    h = html2text.HTML2Text()
    h.ignore_links = False
    h.body_width = 0
    
    try:
        for part in msg.walk():
            if part.is_multipart() or part.get_filename():
                continue
                
            content_type = part.get_content_type()
            charset = part.get_content_charset('utf-8')
            payload = part.get_payload(decode=True)
            
            # 处理特殊编码
            if part.get('Content-Transfer-Encoding', '').lower() == 'quoted-printable':
                payload = quopri.decodestring(payload)
            
            try:
                text = payload.decode(charset, errors='replace').strip()
            except UnicodeDecodeError:
                text = payload.decode('utf-8', errors='replace').strip()
                
            if content_type == 'text/plain':
                content.insert(0, text)  # 优先使用纯文本版本
            elif content_type == 'text/html':
                content.append(h.handle(text))
                
        # 合并并去重内容
        seen = set()
        cleaned = []
        for text in content:
            stripped = text.strip()
            if stripped and stripped not in seen:
                cleaned.append(stripped)
                seen.add(stripped)
        return '\n'.join(cleaned) if cleaned else ''
    except Exception as e:
        logging.error(f"内容提取异常: {str(e)}")
        return ''

def check_new_email() -> Optional[Tuple[Dict, str]]:
    """检查并处理新邮件（华为兼容版）"""
    server = None
    try:
        server = poplib.POP3_SSL(CONFIG['pop_server'], timeout=20)
        server.user(CONFIG['sender'])
        server.pass_(CONFIG['password'])

        _, mails, _ = server.list()
        if not mails:
            return None

        latest = len(mails)
        response, lines, _ = server.retr(latest)
        if not response.startswith(b'+OK'):
            logging.error(f"邮件获取失败: {response.decode()}")
            return None

        # 使用BytesParser处理原始字节
        msg = BytesParser(policy=policy.default).parsebytes(b'\r\n'.join(lines))
        headers = parse_email_headers(msg)
        content = get_email_content(msg)

        # 调试日志：记录邮件结构
        if logging.getLogger().isEnabledFor(logging.DEBUG):
            from email.iterators import _structure
            import io
            buf = io.StringIO()
            _structure(msg, fp=buf)
            logging.debug(f"邮件MIME结构:\n{buf.getvalue()}")
            logging.debug(f"解析内容长度: {len(content)}字符")

        # 标记删除邮件
        server.dele(latest)
        logging.info(f"已处理邮件 #{latest}")
        return headers, content
        
    except Exception as e:
        logging.error(f"邮件处理异常: {str(e)}")
        return None
    finally:
        if server:
            try:
                server.quit()
            except Exception as e:
                logging.error(f"关闭连接异常: {str(e)}")

def send_notification(subject: str, message: str, attachment_path: str = None) -> bool:
    """发送通知邮件（增强版）"""
    try:
        msg = MIMEMultipart()
        msg['From'] = Header(CONFIG['sender'])
        msg['To'] = Header(CONFIG['authorized_sender'])
        msg['Subject'] = Header(subject, 'utf-8')
        msg.attach(MIMEText(message, 'plain', 'utf-8'))

        if attachment_path:
            if not isinstance(attachment_path, (str, bytes, os.PathLike)):
                raise TypeError(f"无效路径类型: {type(attachment_path)}")
                
            if os.path.isfile(attachment_path):
                with open(attachment_path, 'rb') as f:
                    part = MIMEApplication(f.read(), Name=os.path.basename(attachment_path))
                    part['Content-Disposition'] = f'attachment; filename="{Header(os.path.basename(attachment_path)).encode()}"'
                    msg.attach(part)
                logging.info(f"已附加文件: {attachment_path}")
            else:
                logging.warning(f"附件不存在: {attachment_path}")

        with smtplib.SMTP_SSL(CONFIG['smtp_server'], timeout=30) as server:
            server.login(CONFIG['sender'], CONFIG['password'])
            server.send_message(msg)
        return True
    except Exception as e:
        logging.error(f"邮件发送失败: {str(e)}")
        return False

def execute_command(command: str) -> Tuple[bool, Optional[str]]:
    """执行系统命令（华为兼容版）"""
    cmd = command.strip().lower()
    if cmd not in CONFIG['allowed_commands']:
        logging.warning(f"拒绝未授权命令: {cmd}")
        return False, None

    report_path = None
    try:
        if '状态报告' in cmd:
            report_path = os.path.join(tempfile.gettempdir(), 'system_report.txt')
            logging.info(f"报告文件路径: {report_path}")
            if os.path.exists(report_path):
                os.remove(report_path)

        os.system(CONFIG['allowed_commands'][cmd])
        logging.info(f"执行成功: {cmd}")

        if report_path:
            if not os.path.exists(report_path):
                raise FileNotFoundError(f"未生成报告文件")
            if os.path.getsize(report_path) == 0:
                raise ValueError("报告文件内容为空")
        return True, report_path
        
    except Exception as e:
        logging.error(f"命令执行失败: {str(e)}")
        if report_path and os.path.exists(report_path):
            os.remove(report_path)
        return False, None

def main_loop():
    """主监控循环（华为兼容版）"""
    logging.info("服务启动：华为邮箱兼容模式")
    try:
        while True:
            try:
                result = check_new_email()
                if result:
                    headers, content = result
                    
                    # 华为邮箱空内容防护
                    if not content.strip():
                        logging.warning("收到空内容邮件，可能为华为格式问题")
                        continue
                        
                    if (headers.get('From') == CONFIG['authorized_sender'] and 
                        headers.get('Subject') == CONFIG['ttx_subject']):
                            
                        cmd = content.strip()
                        if not cmd:
                            logging.warning("空指令，已忽略")
                            continue
                            
                        success, report_path = execute_command(cmd)
                        
                        # 发送通知（华为兼容）
                        notice = f"命令执行{'成功' if success else '失败'}: {cmd}"
                        if len(notice) < 10:
                            notice = "操作结果通知（内容已过滤）"
                            
                        send_success = send_notification(
                            "系统通知",
                            notice,
                            report_path if success else None
                        )
                        
                        if send_success and report_path and os.path.exists(report_path):
                            os.remove(report_path)
            
            except Exception as e:
                logging.error(f"主循环异常: {str(e)}", exc_info=True)
                time.sleep(10)
                
            time.sleep(CONFIG['poll_interval'])
            
    except KeyboardInterrupt:
        logging.info("服务已停止")
    except Exception as e:
        logging.critical(f"致命错误: {str(e)}")
        sys.exit(1)

if __name__ == "__main__":
    # 权限检查
    if os.name == 'nt':
        try:
            if ctypes.windll.shell32.IsUserAnAdmin() == 0:
                logging.error("请使用管理员权限运行")
                sys.exit(1)
        except Exception as e:
            logging.error(f"权限检查失败: {str(e)}")
            sys.exit(1)
    else:
        if os.getuid() != 0:
            logging.error("请使用sudo运行")
            sys.exit(1)
    
    main_loop()