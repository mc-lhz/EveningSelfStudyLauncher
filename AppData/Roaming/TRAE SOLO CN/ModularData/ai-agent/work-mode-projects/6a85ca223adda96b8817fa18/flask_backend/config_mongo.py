"""
MongoDB配置文件
"""

import os

class Config:
    """基础配置"""
    SECRET_KEY = os.environ.get('SECRET_KEY', 'xmyz-mongo-secret-2024')
    MONGO_DB = 'xmyz_student'
    USE_MOCK = True  # 默认使用mock

class DevelopmentConfig(Config):
    """开发环境配置"""
    DEBUG = True
    TESTING = False
    MONGO_URI = os.environ.get('MONGO_URI', 'mongodb://localhost:27017/xmyz_student')

class ProductionConfig(Config):
    """生产环境配置"""
    DEBUG = False
    TESTING = False
    USE_MOCK = False
    MONGO_URI = os.environ.get('MONGO_URI', 'mongodb://localhost:27017/xmyz_student')

class TestingConfig(Config):
    """测试环境配置"""
    DEBUG = False
    TESTING = True
    USE_MOCK = True
    MONGO_URI = 'mongomock://localhost/test_xmyz'

config_by_name = {
    'default': DevelopmentConfig,
    'development': DevelopmentConfig,
    'production': ProductionConfig,
    'testing': TestingConfig
}