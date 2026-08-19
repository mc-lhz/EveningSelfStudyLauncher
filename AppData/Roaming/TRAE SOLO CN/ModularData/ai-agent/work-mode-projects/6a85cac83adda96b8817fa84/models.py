"""
数据模型定义
使用MongoDB数据库和Flask-PyMongo
"""
from datetime import datetime
from bson import ObjectId


def serialize_doc(doc):
    """
    将MongoDB文档转换为可序列化的字典
    处理ObjectId和datetime的序列化
    """
    if doc is None:
        return None

    if isinstance(doc, list):
        return [serialize_doc(d) for d in doc]

    if isinstance(doc, dict):
        result = {}
        for key, value in doc.items():
            if isinstance(value, ObjectId):
                result[key] = str(value)
            elif isinstance(value, datetime):
                result[key] = value.isoformat()
            elif isinstance(value, list):
                result[key] = serialize_doc(value)
            elif isinstance(value, dict):
                result[key] = serialize_doc(value)
            else:
                result[key] = value
        return result

    return doc


# ==================== 语音模块 ====================

class VoiceCollection:
    """语音集合操作类"""

    @staticmethod
    def to_dict(doc):
        """将MongoDB文档转换为字典格式"""
        if doc is None:
            return None

        return {
            '_id': str(doc.get('_id', '')),
            'title': doc.get('title', ''),
            'description': doc.get('description', ''),
            'audio_url': doc.get('audio_url', ''),
            'cover_url': doc.get('cover_url', ''),
            'user_id': doc.get('user_id'),
            'category': doc.get('category', ''),
            'tags': doc.get('tags', []),
            'likes_count': doc.get('likes_count', 0),
            'created_at': doc.get('created_at').isoformat() if doc.get('created_at') else None,
            'updated_at': doc.get('updated_at').isoformat() if doc.get('updated_at') else None
        }

    @staticmethod
    def get_collection(db):
        """获取voices集合"""
        return db.voices

    @staticmethod
    def create_indexes(db):
        """创建索引"""
        collection = db.voices
        # 用户ID索引
        collection.create_index('user_id')
        # 分类索引
        collection.create_index('category')
        # 标签索引
        collection.create_index('tags')
        # 创建时间索引
        collection.create_index([('created_at', -1)])
        # 点赞数索引
        collection.create_index([('likes_count', -1)])


class VoiceCommentCollection:
    """语音评论集合操作类"""

    @staticmethod
    def to_dict(doc):
        """将MongoDB文档转换为字典格式"""
        if doc is None:
            return None

        return {
            '_id': str(doc.get('_id', '')),
            'voice_id': str(doc.get('voice_id', '')),
            'user_id': doc.get('user_id'),
            'content': doc.get('content', ''),
            'created_at': doc.get('created_at').isoformat() if doc.get('created_at') else None
        }

    @staticmethod
    def get_collection(db):
        """获取voice_comments集合"""
        return db.voice_comments

    @staticmethod
    def create_indexes(db):
        """创建索引"""
        collection = db.voice_comments
        # 语音ID索引
        collection.create_index('voice_id')
        # 用户ID索引
        collection.create_index('user_id')
        # 创建时间索引
        collection.create_index([('created_at', -1)])


class VoiceLikeCollection:
    """语音点赞集合操作类"""

    @staticmethod
    def to_dict(doc):
        """将MongoDB文档转换为字典格式"""
        if doc is None:
            return None

        return {
            '_id': str(doc.get('_id', '')),
            'voice_id': str(doc.get('voice_id', '')),
            'user_id': doc.get('user_id'),
            'created_at': doc.get('created_at').isoformat() if doc.get('created_at') else None
        }

    @staticmethod
    def get_collection(db):
        """获取voice_likes集合"""
        return db.voice_likes

    @staticmethod
    def create_indexes(db):
        """创建索引"""
        collection = db.voice_likes
        # 复合唯一索引，确保用户只能点赞一次
        collection.create_index([('voice_id', 1), ('user_id', 1)], unique=True)
        # 语音ID索引
        collection.create_index('voice_id')


# ==================== 社区模块 ====================

class PostCollection:
    """社区帖子集合操作类"""

    @staticmethod
    def to_dict(doc):
        """将MongoDB文档转换为字典格式"""
        if doc is None:
            return None

        return {
            '_id': str(doc.get('_id', '')),
            'title': doc.get('title', ''),
            'content': doc.get('content', ''),
            'author_id': doc.get('author_id'),
            'category': doc.get('category', ''),
            'image_urls': doc.get('image_urls', []),
            'likes_count': doc.get('likes_count', 0),
            'shares_count': doc.get('shares_count', 0),
            'views_count': doc.get('views_count', 0),
            'created_at': doc.get('created_at').isoformat() if doc.get('created_at') else None,
            'updated_at': doc.get('updated_at').isoformat() if doc.get('updated_at') else None
        }

    @staticmethod
    def get_collection(db):
        """获取posts集合"""
        return db.posts

    @staticmethod
    def create_indexes(db):
        """创建索引"""
        collection = db.posts
        # 作者ID索引
        collection.create_index('author_id')
        # 分类索引
        collection.create_index('category')
        # 创建时间索引
        collection.create_index([('created_at', -1)])
        # 点赞数索引
        collection.create_index([('likes_count', -1)])


class PostCommentCollection:
    """社区帖子评论集合操作类"""

    @staticmethod
    def to_dict(doc):
        """将MongoDB文档转换为字典格式"""
        if doc is None:
            return None

        return {
            '_id': str(doc.get('_id', '')),
            'post_id': str(doc.get('post_id', '')),
            'user_id': doc.get('user_id'),
            'content': doc.get('content', ''),
            'parent_comment_id': str(doc.get('parent_comment_id', '')) if doc.get('parent_comment_id') else None,
            'created_at': doc.get('created_at').isoformat() if doc.get('created_at') else None
        }

    @staticmethod
    def get_collection(db):
        """获取post_comments集合"""
        return db.post_comments

    @staticmethod
    def create_indexes(db):
        """创建索引"""
        collection = db.post_comments
        # 帖子ID索引
        collection.create_index('post_id')
        # 用户ID索引
        collection.create_index('user_id')
        # 父评论ID索引
        collection.create_index('parent_comment_id')
        # 创建时间索引
        collection.create_index([('created_at', -1)])


class PostLikeCollection:
    """社区帖子点赞集合操作类"""

    @staticmethod
    def to_dict(doc):
        """将MongoDB文档转换为字典格式"""
        if doc is None:
            return None

        return {
            '_id': str(doc.get('_id', '')),
            'post_id': str(doc.get('post_id', '')),
            'user_id': doc.get('user_id'),
            'created_at': doc.get('created_at').isoformat() if doc.get('created_at') else None
        }

    @staticmethod
    def get_collection(db):
        """获取post_likes集合"""
        return db.post_likes

    @staticmethod
    def create_indexes(db):
        """创建索引"""
        collection = db.post_likes
        # 复合唯一索引，确保用户只能点赞一次
        collection.create_index([('post_id', 1), ('user_id', 1)], unique=True)
        # 帖子ID索引
        collection.create_index('post_id')


# ==================== 评分模块 ====================

class RatingCategoryCollection:
    """评分分类集合操作类"""

    @staticmethod
    def to_dict(doc):
        """将MongoDB文档转换为字典格式"""
        if doc is None:
            return None

        return {
            '_id': str(doc.get('_id', '')),
            'name': doc.get('name', ''),
            'description': doc.get('description', ''),
            'icon': doc.get('icon', ''),
            'is_active': doc.get('is_active', True),
            'created_at': doc.get('created_at').isoformat() if doc.get('created_at') else None
        }

    @staticmethod
    def get_collection(db):
        """获取rating_categories集合"""
        return db.rating_categories

    @staticmethod
    def create_indexes(db):
        """创建索引"""
        collection = db.rating_categories
        # 分类名称唯一索引
        collection.create_index('name', unique=True)
        # 激活状态索引
        collection.create_index('is_active')


class RatingCollection:
    """评分记录集合操作类"""

    @staticmethod
    def to_dict(doc):
        """将MongoDB文档转换为字典格式"""
        if doc is None:
            return None

        return {
            '_id': str(doc.get('_id', '')),
            'category_id': str(doc.get('category_id', '')),
            'target_id': doc.get('target_id'),
            'target_name': doc.get('target_name', ''),
            'user_id': doc.get('user_id'),
            'score': doc.get('score'),
            'comment': doc.get('comment', ''),
            'likes_count': doc.get('likes_count', 0),
            'created_at': doc.get('created_at').isoformat() if doc.get('created_at') else None,
            'updated_at': doc.get('updated_at').isoformat() if doc.get('updated_at') else None
        }

    @staticmethod
    def get_collection(db):
        """获取ratings集合"""
        return db.ratings

    @staticmethod
    def create_indexes(db):
        """创建索引"""
        collection = db.ratings
        # 分类ID索引
        collection.create_index('category_id')
        # 目标ID索引
        collection.create_index('target_id')
        # 用户ID索引
        collection.create_index('user_id')
        # 复合唯一索引，确保用户对同一对象只能评分一次
        collection.create_index([('category_id', 1), ('target_id', 1), ('user_id', 1)], unique=True)
        # 创建时间索引
        collection.create_index([('created_at', -1)])
        # 点赞数索引
        collection.create_index([('likes_count', -1)])
        # 评分索引
        collection.create_index([('score', -1)])


class RatingCommentCollection:
    """评分评论集合操作类"""

    @staticmethod
    def to_dict(doc):
        """将MongoDB文档转换为字典格式"""
        if doc is None:
            return None

        return {
            '_id': str(doc.get('_id', '')),
            'rating_id': str(doc.get('rating_id', '')),
            'user_id': doc.get('user_id'),
            'content': doc.get('content', ''),
            'created_at': doc.get('created_at').isoformat() if doc.get('created_at') else None
        }

    @staticmethod
    def get_collection(db):
        """获取rating_comments集合"""
        return db.rating_comments

    @staticmethod
    def create_indexes(db):
        """创建索引"""
        collection = db.rating_comments
        # 评分ID索引
        collection.create_index('rating_id')
        # 用户ID索引
        collection.create_index('user_id')
        # 创建时间索引
        collection.create_index([('created_at', -1)])


class RatingLikeCollection:
    """评分点赞集合操作类"""

    @staticmethod
    def to_dict(doc):
        """将MongoDB文档转换为字典格式"""
        if doc is None:
            return None

        return {
            '_id': str(doc.get('_id', '')),
            'rating_id': str(doc.get('rating_id', '')),
            'user_id': doc.get('user_id'),
            'created_at': doc.get('created_at').isoformat() if doc.get('created_at') else None
        }

    @staticmethod
    def get_collection(db):
        """获取rating_likes集合"""
        return db.rating_likes

    @staticmethod
    def create_indexes(db):
        """创建索引"""
        collection = db.rating_likes
        # 复合唯一索引，确保用户只能点赞一次
        collection.create_index([('rating_id', 1), ('user_id', 1)], unique=True)
        # 评分ID索引
        collection.create_index('rating_id')


# 数据库访问辅助函数（用于兼容原有代码）
def get_db():
    """获取数据库实例（通过current_app获取）"""
    from flask import current_app
    return current_app.mongo.db


# 定义一个模拟db对象用于路由中导入
class MockDB:
    """模拟SQLAlchemy的db对象，用于兼容原有代码"""
    pass


# 创建模块级别的db对象（实际在app.py中初始化）
db = MockDB()