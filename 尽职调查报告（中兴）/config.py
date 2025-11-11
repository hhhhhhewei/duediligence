import os
from dotenv import load_dotenv

load_dotenv()

class Config:
    SECRET_KEY = os.environ.get('SECRET_KEY', 'a_default_secret_key_for_development')
    SQLALCHEMY_DATABASE_URI = 'sqlite:///' + os.path.join(os.path.abspath(os.path.dirname(__file__)), 'instance', 'duediligence.sqlite')
    SQLALCHEMY_TRACK_MODIFICATIONS = False
    # 从环境变量加载启信宝API密钥
    QIXIN_API_KEY = os.environ.get('QIXIN_API_KEY')
    QIXIN_SECRET_KEY = os.environ.get('QIXIN_SECRET_KEY')
    # 从环境变量加载通义千问API配置
    QIANWEN_API_KEY = os.environ.get('QIANWEN_API_KEY')
    QIANWEN_BASE_URL = os.environ.get('QIANWEN_BASE_URL', 'https://dashscope.aliyuncs.com/compatible-mode/v1')
    QIANWEN_MODEL = os.environ.get('QIANWEN_MODEL', 'qwen-turbo')
