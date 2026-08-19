"""
Community业务路由
RESTful API实现 - 社区模块
"""
from flask import Blueprint, request, jsonify, current_app
from models import db, MockDB

# 创建蓝图
community_bp = Blueprint('community', __name__, url_prefix='/api/community')


def get_db():
    """获取MongoDB数据库实例"""
    from flask import current_app
    # 尝试获取mongo实例
    if hasattr(current_app, 'mongo'):
        return current_app.mongo.db if hasattr(current_app.mongo, 'db') else None
    # 备用：从config获取
    config_db = current_app.config.get('mongo')
    if config_db and hasattr(config_db, 'db'):
        return config_db.db
    return None


# ==================== 帖子列表相关接口 ====================

@community_bp.route('', methods=['GET'])
def get_posts():
    """
    获取社区帖子列表
    支持分页、筛选和排序
    ---
    Query Parameters:
        - page (int): 页码，默认1
        - per_page (int): 每页数量，默认20
        - category (str): 分类筛选
        - sort (str): 排序方式，latest/hot
    Returns:
        JSON响应，包含帖子列表和分页信息
    """
    # 获取查询参数
    page = request.args.get('page', 1, type=int)
    per_page = request.args.get('per_page', 20, type=int)
    category = request.args.get('category', '')
    sort = request.args.get('sort', 'latest')
    
    # 构建查询
    query = {}
    if category:
        query['category'] = category
    
    # 确定排序
    sort_order = -1 if sort == 'latest' else 1
    
    # 分页查询
    skip = (page - 1) * per_page
    mongodb = get_db()
    if not mongodb:
        return jsonify({'success': False, 'error': '数据库未连接'}), 500
    
    posts = list(mongodb.posts.find(query).sort('created_at', sort_order).skip(skip).limit(per_page))
    total = mongodb.posts.count_documents(query)
    
    return jsonify({
        'success': True,
        'data': posts,
        'pagination': {
            'page': page,
            'per_page': per_page,
            'total': total,
            'pages': (total + per_page - 1) // per_page
        }
    })


@community_bp.route('', methods=['POST'])
def create_post():
    """
    创建新帖子
    ---
    Request Body:
        - title (str): 帖子标题
        - content (str): 帖子内容
        - category (str): 帖子分类
        - tags (list): 标签列表
    Returns:
        JSON响应，包含创建的帖子
    """
    data = request.get_json()
    if not data:
        return jsonify({'success': False, 'error': '请求体不能为空'}), 400
    
    title = data.get('title')
    content = data.get('content')
    
    if not title or not content:
        return jsonify({'success': False, 'error': '标题和内容不能为空'}), 400
    
    mongodb = get_db()
    if not mongodb:
        return jsonify({'success': False, 'error': '数据库未连接'}), 500
    
    import datetime
    post = {
        'title': title,
        'content': content,
        'category': data.get('category', 'general'),
        'tags': data.get('tags', []),
        'user_id': data.get('user_id', 1),
        'likes_count': 0,
        'comments_count': 0,
        'created_at': datetime.datetime.utcnow(),
        'updated_at': datetime.datetime.utcnow()
    }
    
    result = mongodb.posts.insert_one(post)
    post['_id'] = str(result.inserted_id)
    
    return jsonify({
        'success': True,
        'data': post
    }), 201


@community_bp.route('/<post_id>', methods=['GET'])
def get_post(post_id):
    """
    获取单个帖子详情
    ---
    Path Parameters:
        - post_id (str): 帖子ID
    Returns:
        JSON响应，包含帖子详情
    """
    from bson import ObjectId
    mongodb = get_db()
    if not mongodb:
        return jsonify({'success': False, 'error': '数据库未连接'}), 500
    
    try:
        post = mongodb.posts.find_one({'_id': ObjectId(post_id)})
    except:
        return jsonify({'success': False, 'error': '无效的帖子ID'}), 400
    
    if not post:
        return jsonify({'success': False, 'error': '帖子不存在'}), 404
    
    post['_id'] = str(post['_id'])
    return jsonify({
        'success': True,
        'data': post
    })


@community_bp.route('/<post_id>', methods=['PUT'])
def update_post(post_id):
    """
    更新帖子
    ---
    Path Parameters:
        - post_id (str): 帖子ID
    Request Body:
        - title (str): 帖子标题
        - content (str): 帖子内容
        - tags (list): 标签列表
    Returns:
        JSON响应，包含更新的帖子
    """
    from bson import ObjectId
    data = request.get_json()
    if not data:
        return jsonify({'success': False, 'error': '请求体不能为空'}), 400
    
    mongodb = get_db()
    if not mongodb:
        return jsonify({'success': False, 'error': '数据库未连接'}), 500
    
    update_fields = {}
    for field in ['title', 'content', 'tags', 'category']:
        if field in data:
            update_fields[field] = data[field]
    
    if not update_fields:
        return jsonify({'success': False, 'error': '没有要更新的字段'}), 400
    
    import datetime
    update_fields['updated_at'] = datetime.datetime.utcnow()
    
    try:
        result = mongodb.posts.update_one(
            {'_id': ObjectId(post_id)},
            {'$set': update_fields}
        )
    except:
        return jsonify({'success': False, 'error': '无效的帖子ID'}), 400
    
    if result.matched_count == 0:
        return jsonify({'success': False, 'error': '帖子不存在'}), 404
    
    post = mongodb.posts.find_one({'_id': ObjectId(post_id)})
    post['_id'] = str(post['_id'])
    
    return jsonify({
        'success': True,
        'data': post
    })


@community_bp.route('/<post_id>', methods=['DELETE'])
def delete_post(post_id):
    """
    删除帖子
    ---
    Path Parameters:
        - post_id (str): 帖子ID
    Returns:
        JSON响应
    """
    from bson import ObjectId
    mongodb = get_db()
    if not mongodb:
        return jsonify({'success': False, 'error': '数据库未连接'}), 500
    
    try:
        result = mongodb.posts.delete_one({'_id': ObjectId(post_id)})
    except:
        return jsonify({'success': False, 'error': '无效的帖子ID'}), 400
    
    if result.deleted_count == 0:
        return jsonify({'success': False, 'error': '帖子不存在'}), 404
    
    return jsonify({
        'success': True,
        'message': '帖子已删除'
    })


@community_bp.route('/<post_id>/like', methods=['POST'])
def like_post(post_id):
    """
    点赞帖子
    ---
    Path Parameters:
        - post_id (str): 帖子ID
    Returns:
        JSON响应
    """
    from bson import ObjectId
    mongodb = get_db()
    if not mongodb:
        return jsonify({'success': False, 'error': '数据库未连接'}), 500
    
    user_id = request.get_json().get('user_id', 1) if request.get_json() else 1
    
    try:
        post = mongodb.posts.find_one({'_id': ObjectId(post_id)})
    except:
        return jsonify({'success': False, 'error': '无效的帖子ID'}), 400
    
    if not post:
        return jsonify({'success': False, 'error': '帖子不存在'}), 404
    
    import datetime
    # 检查是否已点赞
    existing_like = mongodb.post_likes.find_one({'post_id': post_id, 'user_id': user_id})
    if existing_like:
        # 取消点赞
        mongodb.post_likes.delete_one({'_id': existing_like['_id']})
        mongodb.posts.update_one({'_id': ObjectId(post_id)}, {'$inc': {'likes_count': -1}})
        return jsonify({'success': True, 'liked': False, 'message': '取消点赞成功'})
    
    # 添加点赞
    mongodb.post_likes.insert_one({
        'post_id': post_id,
        'user_id': user_id,
        'created_at': datetime.datetime.utcnow()
    })
    mongodb.posts.update_one({'_id': ObjectId(post_id)}, {'$inc': {'likes_count': 1}})
    
    return jsonify({
        'success': True,
        'liked': True,
        'message': '点赞成功'
    })


@community_bp.route('/<post_id>/comments', methods=['GET'])
def get_post_comments(post_id):
    """
    获取帖子的评论列表
    ---
    Path Parameters:
        - post_id (str): 帖子ID
    Returns:
        JSON响应，包含评论列表
    """
    from bson import ObjectId
    mongodb = get_db()
    if not mongodb:
        return jsonify({'success': False, 'error': '数据库未连接'}), 500
    
    page = request.args.get('page', 1, type=int)
    per_page = request.args.get('per_page', 20, type=int)
    skip = (page - 1) * per_page
    
    comments = list(mongodb.post_comments.find({'post_id': post_id}).sort('created_at', -1).skip(skip).limit(per_page))
    total = mongodb.post_comments.count_documents({'post_id': post_id})
    
    for c in comments:
        c['_id'] = str(c['_id'])
    
    return jsonify({
        'success': True,
        'data': comments,
        'pagination': {
            'page': page,
            'per_page': per_page,
            'total': total,
            'pages': (total + per_page - 1) // per_page
        }
    })


@community_bp.route('/<post_id>/comments', methods=['POST'])
def create_post_comment(post_id):
    """
    添加评论
    ---
    Path Parameters:
        - post_id (str): 帖子ID
    Request Body:
        - content (str): 评论内容
        - user_id (int): 用户ID
    Returns:
        JSON响应
    """
    from bson import ObjectId
    data = request.get_json()
    if not data:
        return jsonify({'success': False, 'error': '请求体不能为空'}), 400
    
    content = data.get('content')
    if not content:
        return jsonify({'success': False, 'error': '评论内容不能为空'}), 400
    
    mongodb = get_db()
    if not mongodb:
        return jsonify({'success': False, 'error': '数据库未连接'}), 500
    
    import datetime
    comment = {
        'post_id': post_id,
        'content': content,
        'user_id': data.get('user_id', 1),
        'created_at': datetime.datetime.utcnow()
    }
    
    result = mongodb.post_comments.insert_one(comment)
    comment['_id'] = str(result.inserted_id)
    
    # 更新帖子评论数
    try:
        mongodb.posts.update_one({'_id': ObjectId(post_id)}, {'$inc': {'comments_count': 1}})
    except:
        pass
    
    return jsonify({
        'success': True,
        'data': comment
    }), 201