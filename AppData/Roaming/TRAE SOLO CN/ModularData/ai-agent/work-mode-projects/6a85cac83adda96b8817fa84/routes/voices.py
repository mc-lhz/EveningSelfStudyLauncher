"""
Voices业务路由
RESTful API实现 - 使用MongoDB
"""
from datetime import datetime
from bson import ObjectId
from flask import Blueprint, request, jsonify, current_app
from models import (
    VoiceCollection,
    VoiceCommentCollection,
    VoiceLikeCollection,
    serialize_doc
)

# 创建蓝图
voices_bp = Blueprint('voices', __name__, url_prefix='/api/voices')

# 获取数据库连接的辅助函数
def get_db():
    """获取MongoDB数据库实例"""
    return current_app.mongo.db


# ==================== 语音列表相关接口 ====================

@voices_bp.route('', methods=['GET'])
def get_voices():
    """
    获取语音列表
    支持分页、筛选和排序
    ---
    Query Parameters:
        - page: 页码，默认1
        - per_page: 每页数量，默认20，最大100
        - category: 按分类筛选
        - user_id: 按用户ID筛选
        - tag: 按标签筛选
        - sort: 排序字段，默认created_at
        - order: 排序方向，asc或desc，默认desc
    """
    # 获取分页参数
    page = request.args.get('page', 1, type=int)
    per_page = min(
        request.args.get('per_page', current_app.config.get('ITEMS_PER_PAGE', 20), type=int),
        current_app.config.get('MAX_ITEMS_PER_PAGE', 100)
    )

    # 获取筛选参数
    category = request.args.get('category', type=str)
    user_id = request.args.get('user_id', type=int)
    tag = request.args.get('tag', type=str)

    # 获取排序参数
    sort_field = request.args.get('sort', 'created_at')
    sort_order = request.args.get('order', 'desc').lower()

    # 构建查询条件
    query = {}

    # 应用筛选条件
    if category:
        query['category'] = category
    if user_id:
        query['user_id'] = user_id
    if tag:
        query['tags'] = tag

    # 构建排序
    sort_dir = -1 if sort_order == 'desc' else 1
    sort_options = {sort_field: sort_dir}

    # 执行查询
    db = get_db()
    collection = db.voices

    # 计算总数
    total = collection.count_documents(query)

    # 计算分页
    skip = (page - 1) * per_page

    # 执行分页查询
    cursor = collection.find(query) \
        .sort(list(sort_options.items())) \
        .skip(skip) \
        .limit(per_page)

    # 构建结果
    voices = []
    for doc in cursor:
        voices.append(VoiceCollection.to_dict(doc))

    # 计算总页数
    pages = (total + per_page - 1) // per_page

    # 构建响应
    return jsonify({
        'success': True,
        'data': voices,
        'pagination': {
            'page': page,
            'per_page': per_page,
            'total': total,
            'pages': pages,
            'has_next': page < pages,
            'has_prev': page > 1
        }
    }), 200


@voices_bp.route('', methods=['POST'])
def create_voice():
    """
    创建新语音
    ---
    Request Body (JSON):
        - title: 必填，标题
        - description: 可选，描述
        - audio_url: 必填，音频URL
        - cover_url: 可选，封面图URL
        - user_id: 必填，用户ID
        - category: 可选，分类
        - tags: 可选，标签列表或逗号分隔字符串
    """
    data = request.get_json()

    # 验证必填字段
    if not data:
        return jsonify({'success': False, 'error': '请求体不能为空'}), 400

    required_fields = ['title', 'audio_url', 'user_id']
    missing_fields = [field for field in required_fields if field not in data or not data[field]]
    if missing_fields:
        return jsonify({
            'success': False,
            'error': f'缺少必填字段: {", ".join(missing_fields)}'
        }), 400

    # 处理标签
    tags = data.get('tags', [])
    if isinstance(tags, str):
        tags = [t.strip() for t in tags.split(',') if t.strip()]
    elif isinstance(tags, list):
        tags = [t.strip() for t in tags if isinstance(t, str) and t.strip()]

    # 创建文档
    now = datetime.utcnow()
    voice_doc = {
        'title': data['title'],
        'description': data.get('description', ''),
        'audio_url': data['audio_url'],
        'cover_url': data.get('cover_url', ''),
        'user_id': data['user_id'],
        'category': data.get('category', ''),
        'tags': tags,
        'likes_count': 0,
        'created_at': now,
        'updated_at': now
    }

    # 插入数据库
    db = get_db()
    collection = db.voices
    result = collection.insert_one(voice_doc)

    # 获取插入的文档
    voice_doc['_id'] = result.inserted_id

    return jsonify({
        'success': True,
        'message': '语音创建成功',
        'data': VoiceCollection.to_dict(voice_doc)
    }), 201


# ==================== 单个语音操作 ====================

@voices_bp.route('/<string:voice_id>', methods=['GET'])
def get_voice(voice_id):
    """
    获取单个语音详情
    ---
    Path Parameters:
        - voice_id: 语音ID
    """
    try:
        oid = ObjectId(voice_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的语音ID格式'
        }), 400

    db = get_db()
    collection = db.voices
    voice = collection.find_one({'_id': oid})

    if not voice:
        return jsonify({
            'success': False,
            'error': '语音不存在'
        }), 404

    return jsonify({
        'success': True,
        'data': VoiceCollection.to_dict(voice)
    }), 200


@voices_bp.route('/<string:voice_id>', methods=['PUT'])
def update_voice(voice_id):
    """
    更新语音信息
    ---
    Path Parameters:
        - voice_id: 语音ID
    Request Body (JSON):
        - title: 可选，标题
        - description: 可选，描述
        - audio_url: 可选，音频URL
        - cover_url: 可选，封面图URL
        - category: 可选，分类
        - tags: 可选，标签列表或逗号分隔字符串
    """
    try:
        oid = ObjectId(voice_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的语音ID格式'
        }), 400

    db = get_db()
    collection = db.voices

    # 检查语音是否存在
    voice = collection.find_one({'_id': oid})
    if not voice:
        return jsonify({
            'success': False,
            'error': '语音不存在'
        }), 404

    data = request.get_json()

    if not data:
        return jsonify({'success': False, 'error': '请求体不能为空'}), 400

    # 构建更新文档
    update_fields = {'updated_at': datetime.utcnow()}

    if 'title' in data and data['title']:
        update_fields['title'] = data['title']
    if 'description' in data:
        update_fields['description'] = data['description']
    if 'audio_url' in data and data['audio_url']:
        update_fields['audio_url'] = data['audio_url']
    if 'cover_url' in data:
        update_fields['cover_url'] = data['cover_url']
    if 'category' in data:
        update_fields['category'] = data['category']
    if 'tags' in data:
        tags = data['tags']
        if isinstance(tags, str):
            tags = [t.strip() for t in tags.split(',') if t.strip()]
        elif isinstance(tags, list):
            tags = [t.strip() for t in tags if isinstance(t, str) and t.strip()]
        update_fields['tags'] = tags

    # 执行更新
    collection.update_one({'_id': oid}, {'$set': update_fields})

    # 获取更新后的文档
    updated_voice = collection.find_one({'_id': oid})

    return jsonify({
        'success': True,
        'message': '语音更新成功',
        'data': VoiceCollection.to_dict(updated_voice)
    }), 200


@voices_bp.route('/<string:voice_id>', methods=['DELETE'])
def delete_voice(voice_id):
    """
    删除语音
    ---
    Path Parameters:
        - voice_id: 语音ID
    """
    try:
        oid = ObjectId(voice_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的语音ID格式'
        }), 400

    db = get_db()
    collection = db.voices

    # 检查语音是否存在
    voice = collection.find_one({'_id': oid})
    if not voice:
        return jsonify({
            'success': False,
            'error': '语音不存在'
        }), 404

    # 删除语音及其相关的评论和点赞
    collection.delete_one({'_id': oid})
    db.voice_comments.delete_many({'voice_id': voice_id})
    db.voice_likes.delete_many({'voice_id': voice_id})

    return jsonify({
        'success': True,
        'message': '语音删除成功'
    }), 200


# ==================== 点赞功能 ====================

@voices_bp.route('/<string:voice_id>/like', methods=['POST'])
def like_voice(voice_id):
    """
    点赞语音
    ---
    Path Parameters:
        - voice_id: 语音ID
    Request Body (JSON):
        - user_id: 必填，用户ID
    """
    try:
        oid = ObjectId(voice_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的语音ID格式'
        }), 400

    data = request.get_json()

    if not data or 'user_id' not in data:
        return jsonify({
            'success': False,
            'error': '缺少user_id参数'
        }), 400

    user_id = data['user_id']

    db = get_db()

    # 检查语音是否存在
    voice_collection = db.voices
    voice = voice_collection.find_one({'_id': oid})
    if not voice:
        return jsonify({
            'success': False,
            'error': '语音不存在'
        }), 404

    # 检查是否已经点赞
    like_collection = db.voice_likes
    existing_like = like_collection.find_one({
        'voice_id': voice_id,
        'user_id': user_id
    })
    if existing_like:
        return jsonify({
            'success': False,
            'error': '已经点赞过该语音'
        }), 400

    # 创建点赞记录
    like_doc = {
        'voice_id': voice_id,
        'user_id': user_id,
        'created_at': datetime.utcnow()
    }
    like_collection.insert_one(like_doc)

    # 更新点赞数
    new_likes_count = (voice.get('likes_count') or 0) + 1
    voice_collection.update_one({'_id': oid}, {'$set': {'likes_count': new_likes_count}})

    return jsonify({
        'success': True,
        'message': '点赞成功',
        'data': {
            'voice_id': voice_id,
            'user_id': user_id,
            'likes_count': new_likes_count
        }
    }), 201


# ==================== 评论功能 ====================

@voices_bp.route('/<string:voice_id>/comments', methods=['GET'])
def get_comments(voice_id):
    """
    获取语音的评论列表
    ---
    Path Parameters:
        - voice_id: 语音ID
    Query Parameters:
        - page: 页码，默认1
        - per_page: 每页数量，默认20，最大100
    """
    # 检查语音是否存在
    try:
        oid = ObjectId(voice_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的语音ID格式'
        }), 400

    db = get_db()
    voice_collection = db.voices

    voice = voice_collection.find_one({'_id': oid})
    if not voice:
        return jsonify({
            'success': False,
            'error': '语音不存在'
        }), 404

    # 获取分页参数
    page = request.args.get('page', 1, type=int)
    per_page = min(
        request.args.get('per_page', 20, type=int),
        100
    )

    # 查询评论
    comment_collection = db.voice_comments
    query = {'voice_id': voice_id}

    # 计算总数
    total = comment_collection.count_documents(query)

    # 计算分页
    skip = (page - 1) * per_page

    # 执行分页查询
    cursor = comment_collection.find(query) \
        .sort('created_at', -1) \
        .skip(skip) \
        .limit(per_page)

    # 构建结果
    comments = []
    for doc in cursor:
        comments.append(VoiceCommentCollection.to_dict(doc))

    # 计算总页数
    pages = (total + per_page - 1) // per_page

    return jsonify({
        'success': True,
        'data': comments,
        'pagination': {
            'page': page,
            'per_page': per_page,
            'total': total,
            'pages': pages,
            'has_next': page < pages,
            'has_prev': page > 1
        }
    }), 200


@voices_bp.route('/<string:voice_id>/comments', methods=['POST'])
def add_comment(voice_id):
    """
    添加评论
    ---
    Path Parameters:
        - voice_id: 语音ID
    Request Body (JSON):
        - user_id: 必填，用户ID
        - content: 必填，评论内容
    """
    try:
        oid = ObjectId(voice_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的语音ID格式'
        }), 400

    # 检查语音是否存在
    db = get_db()
    voice_collection = db.voices
    voice = voice_collection.find_one({'_id': oid})
    if not voice:
        return jsonify({
            'success': False,
            'error': '语音不存在'
        }), 404

    data = request.get_json()

    # 验证必填字段
    if not data:
        return jsonify({'success': False, 'error': '请求体不能为空'}), 400

    if 'user_id' not in data or 'content' not in data:
        return jsonify({
            'success': False,
            'error': '缺少必填字段: user_id, content'
        }), 400

    if not data['content'].strip():
        return jsonify({
            'success': False,
            'error': '评论内容不能为空'
        }), 400

    # 创建评论
    comment_doc = {
        'voice_id': voice_id,
        'user_id': data['user_id'],
        'content': data['content'].strip(),
        'created_at': datetime.utcnow()
    }

    comment_collection = db.voice_comments
    result = comment_collection.insert_one(comment_doc)
    comment_doc['_id'] = result.inserted_id

    return jsonify({
        'success': True,
        'message': '评论添加成功',
        'data': VoiceCommentCollection.to_dict(comment_doc)
    }), 201


# ==================== 错误处理 ====================

@voices_bp.errorhandler(404)
def not_found(error):
    """404错误处理"""
    return jsonify({
        'success': False,
        'error': '资源未找到'
    }), 404


@voices_bp.errorhandler(500)
def internal_error(error):
    """500错误处理"""
    return jsonify({
        'success': False,
        'error': '服务器内部错误'
    }), 500