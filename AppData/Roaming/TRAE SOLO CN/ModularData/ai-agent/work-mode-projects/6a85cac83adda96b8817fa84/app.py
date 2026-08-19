"""
Flask应用主入口
使用MongoDB数据库
包含请求日志装饰器
"""
import logging
import time
from functools import wraps
from flask import Flask, request, g, jsonify
from flask_pymongo import PyMongo
from config import config_by_name
from models import (
    VoiceCollection,
    VoiceCommentCollection,
    VoiceLikeCollection,
    PostCollection,
    PostCommentCollection,
    PostLikeCollection,
    RatingCategoryCollection,
    RatingCollection,
    RatingCommentCollection,
    RatingLikeCollection,
    db
)


# 初始化PyMongo
mongo = PyMongo()


def setup_logging(app):
    """配置日志"""
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
    )
    app.logger.setLevel(logging.INFO)


def request_logger(f):
    """
    请求日志装饰器
    记录每个请求的方法、路径、状态码和耗时
    """
    @wraps(f)
    def decorated_function(*args, **kwargs):
        # 记录请求开始时间
        g.start_time = time.time()

        # 记录请求信息
        app = request.app
        app.logger.info(
            f'Request: {request.method} {request.path} '
            f'from {request.remote_addr} '
            f'User-Agent: {request.headers.get("User-Agent", "Unknown")[:50]}'
        )

        # 执行请求
        response = f(*args, **kwargs)

        # 计算耗时
        elapsed_time = time.time() - g.get('start_time', time.time())

        # 获取响应状态码
        if isinstance(response, tuple):
            status_code = response[1]
        elif hasattr(response, 'status_code'):
            status_code = response.status_code
        else:
            status_code = 200

        # 记录响应信息
        app.logger.info(
            f'Response: {request.method} {request.path} '
            f'Status: {status_code} '
            f'Time: {elapsed_time:.3f}s'
        )

        return response

    return decorated_function


def create_app(config_name='development'):
    """
    应用工厂函数
    ---
    Args:
        config_name: 配置名称，可选 'development', 'production', 'testing'
    Returns:
        Flask应用实例
    """
    import os
    
    app = Flask(__name__)

    # 加载配置
    app.config.from_object(config_by_name.get(config_name, config_by_name['default']))

    # 设置日志
    setup_logging(app)

    # 根据配置决定使用真实MongoDB还是mongomock
    use_mock = app.config.get('USE_MOCK', False)
    mongo_uri = app.config.get('MONGO_URI', '')
    global mongo
    
    if use_mock or 'mongomock' in mongo_uri:
        # 使用mongomock模拟MongoDB
        import mongomock
        app.config['MONGO_URI'] = 'mongomock://localhost'
        mongo_client = mongomock.MongoClient()
        mongo.db = mongo_client[app.config.get('MONGO_DB', 'xmyz')]
        # 用一个fake的mongo对象
        class FakePyMongo:
            def __init__(self, client, db):
                self.client = client
                self.db = db
            def init_app(self, app):
                pass
            def __getattr__(self, name):
                return getattr(self.db, name)
        mongo = FakePyMongo(mongo_client, mongo_client[app.config.get('MONGO_DB', 'xmyz')])
    else:
        # 使用真实MongoDB
        mongo.init_app(app)

    # 将mongo挂载到db上，使其可以在路由中使用 db.voices 等
    db.mongo = mongo

    # 注册请求日志装饰器
    app.before_request(request_logger)

    # 注册蓝图
    from routes.voices import voices_bp
    from routes.community import community_bp
    from routes.rating import rating_bp
    app.register_blueprint(voices_bp)
    app.register_blueprint(community_bp)
    app.register_blueprint(rating_bp)

    # 健康检查路由
    @app.route('/api/health', methods=['GET'])
    def health_check():
        """健康检查接口"""
        # 测试MongoDB连接
        try:
            if hasattr(mongo, 'db') and hasattr(mongo.db, 'command'):
                mongo.db.command('ping')
            db_status = 'connected (mock)' if use_mock else 'connected'
        except Exception as e:
            db_status = f'error: {str(e)}'

        return jsonify({
            'status': 'ok',
            'message': '服务运行正常',
            'database': db_status
        }), 200

    # 根路由
    @app.route('/', methods=['GET'])
    def index():
        """API欢迎信息"""
        return jsonify({
            'message': 'Voice API Server (MongoDB)',
            'version': '2.0.0',
            'database': 'MongoDB',
            'endpoints': {
                'voices': '/api/voices',
                'community': '/api/community',
                'ratings': '/api/ratings',
                'health': '/health'
            }
        }), 200

    # 全局错误处理器
    @app.errorhandler(404)
    def not_found(error):
        """404错误处理"""
        return jsonify({
            'success': False,
            'error': '请求的资源不存在'
        }), 404

    @app.errorhandler(405)
    def method_not_allowed(error):
        """405错误处理"""
        return jsonify({
            'success': False,
            'error': '不允许的请求方法'
        }), 405

    @app.errorhandler(500)
    def internal_error(error):
        """500错误处理"""
        return jsonify({
            'success': False,
            'error': '服务器内部错误'
        }), 500

    @app.errorhandler(400)
    def bad_request(error):
        """400错误处理"""
        return jsonify({
            'success': False,
            'error': '请求参数错误'
        }), 400

    # 创建索引（仅在开发环境）
    if app.config.get('DEBUG', False) or app.config.get('TESTING', False):
        with app.app_context():
            try:
                # 创建所有集合的索引
                db_instance = mongo.db
                VoiceCollection.create_indexes(db_instance)
                VoiceCommentCollection.create_indexes(db_instance)
                VoiceLikeCollection.create_indexes(db_instance)
                PostCollection.create_indexes(db_instance)
                PostCommentCollection.create_indexes(db_instance)
                PostLikeCollection.create_indexes(db_instance)
                RatingCategoryCollection.create_indexes(db_instance)
                RatingCollection.create_indexes(db_instance)
                RatingCommentCollection.create_indexes(db_instance)
                RatingLikeCollection.create_indexes(db_instance)
                app.logger.info('MongoDB索引创建完成')
            except Exception as e:
                app.logger.warning(f'创建索引时发生警告: {str(e)}')

    return app


# 应用实例
app = create_app()


if __name__ == '__main__':
    # 运行应用
    app.run(host='0.0.0.0', port=5000, debug=True)