"""
评分社区业务路由
RESTful API实现 - 使用MongoDB
"""
from datetime import datetime
from bson import ObjectId
from flask import Blueprint, request, jsonify, current_app
from models import (
    RatingCategoryCollection,
    RatingCollection,
    RatingCommentCollection,
    RatingLikeCollection,
    serialize_doc
)

# 创建蓝图
rating_bp = Blueprint('ratings', __name__, url_prefix='/api/ratings')

# 获取数据库连接的辅助函数
def get_db():
    """获取MongoDB数据库实例"""
    return current_app.mongo.db


# ==================== 评分分类相关接口 ====================

@rating_bp.route('/categories', methods=['GET'])
def get_categories():
    """
    获取所有评分分类
    ---
    Query Parameters:
        - active_only: 是否只返回激活的分类，默认true
    """
    active_only = request.args.get('active_only', 'true').lower() == 'true'

    db = get_db()
    collection = db.rating_categories

    # 构建查询条件
    query = {}
    if active_only:
        query['is_active'] = True

    # 查询并按创建时间排序
    cursor = collection.find(query).sort('created_at', -1)

    # 构建结果
    categories = []
    for doc in cursor:
        categories.append(RatingCategoryCollection.to_dict(doc))

    return jsonify({
        'success': True,
        'data': categories
    }), 200


@rating_bp.route('/categories', methods=['POST'])
def create_category():
    """
    创建评分分类
    ---
    Request Body (JSON):
        - name: 必填，分类名称
        - description: 可选，分类描述
        - icon: 可选，图标
    """
    data = request.get_json()

    if not data:
        return jsonify({'success': False, 'error': '请求体不能为空'}), 400

    if 'name' not in data or not data['name']:
        return jsonify({
            'success': False,
            'error': '缺少必填字段: name'
        }), 400

    db = get_db()
    collection = db.rating_categories

    # 检查分类是否已存在
    existing = collection.find_one({'name': data['name']})
    if existing:
        return jsonify({
            'success': False,
            'error': f'分类"{data["name"]}"已存在'
        }), 400

    # 创建分类
    category_doc = {
        'name': data['name'],
        'description': data.get('description', ''),
        'icon': data.get('icon', ''),
        'is_active': True,
        'created_at': datetime.utcnow()
    }

    result = collection.insert_one(category_doc)
    category_doc['_id'] = result.inserted_id

    return jsonify({
        'success': True,
        'message': '分类创建成功',
        'data': RatingCategoryCollection.to_dict(category_doc)
    }), 201


# ==================== 评分列表相关接口 ====================

@rating_bp.route('', methods=['GET'])
def get_ratings():
    """
    获取评分列表
    支持分页、分类筛选、排序
    ---
    Query Parameters:
        - page: 页码，默认1
        - per_page: 每页数量，默认20，最大100
        - category_id: 按分类ID筛选
        - target_id: 按目标对象ID筛选
        - user_id: 按用户ID筛选
        - sort: 排序字段，默认created_at (可选: created_at, likes_count, score)
        - order: 排序方向，asc或desc，默认desc
    """
    # 获取分页参数
    page = request.args.get('page', 1, type=int)
    per_page = min(
        request.args.get('per_page', current_app.config.get('ITEMS_PER_PAGE', 20), type=int),
        current_app.config.get('MAX_ITEMS_PER_PAGE', 100)
    )

    # 获取筛选参数
    category_id = request.args.get('category_id', type=str)
    target_id = request.args.get('target_id', type=int)
    user_id = request.args.get('user_id', type=int)

    # 获取排序参数
    sort_field = request.args.get('sort', 'created_at')
    sort_order = request.args.get('order', 'desc').lower()

    # 构建查询条件
    query = {}

    # 应用筛选条件
    if category_id:
        query['category_id'] = category_id
    if target_id:
        query['target_id'] = target_id
    if user_id:
        query['user_id'] = user_id

    # 构建排序
    sort_dir = -1 if sort_order == 'desc' else 1
    valid_sort_fields = ['created_at', 'likes_count', 'score', 'updated_at']
    if sort_field not in valid_sort_fields:
        sort_field = 'created_at'
    sort_options = {sort_field: sort_dir}

    # 执行查询
    db = get_db()
    collection = db.ratings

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
    ratings = []
    for doc in cursor:
        ratings.append(RatingCollection.to_dict(doc))

    # 计算总页数
    pages = (total + per_page - 1) // per_page

    # 构建响应
    return jsonify({
        'success': True,
        'data': ratings,
        'pagination': {
            'page': page,
            'per_page': per_page,
            'total': total,
            'pages': pages,
            'has_next': page < pages,
            'has_prev': page > 1
        }
    }), 200


@rating_bp.route('', methods=['POST'])
def create_rating():
    """
    创建新评分
    ---
    Request Body (JSON):
        - category_id: 必填，分类ID
        - target_id: 必填，被评分对象ID
        - target_name: 必填，被评分对象名称
        - user_id: 必填，用户ID
        - score: 必填，评分(1-5)
        - comment: 可选，评价内容
    """
    data = request.get_json()

    # 验证必填字段
    if not data:
        return jsonify({'success': False, 'error': '请求体不能为空'}), 400

    required_fields = ['category_id', 'target_id', 'target_name', 'user_id', 'score']
    missing_fields = [field for field in required_fields if field not in data or not data[field]]
    if missing_fields:
        return jsonify({
            'success': False,
            'error': f'缺少必填字段: {", ".join(missing_fields)}'
        }), 400

    # 验证评分范围
    score = data['score']
    if not isinstance(score, int) or score < 1 or score > 5:
        return jsonify({
            'success': False,
            'error': '评分必须在1-5之间'
        }), 400

    db = get_db()

    # 检查分类是否存在
    category_collection = db.rating_categories
    try:
        category_oid = ObjectId(data['category_id'])
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的分类ID格式'
        }), 400

    category = category_collection.find_one({'_id': category_oid})
    if not category:
        return jsonify({
            'success': False,
            'error': '分类不存在'
        }), 404

    # 检查用户是否已评分过该对象
    rating_collection = db.ratings
    existing = rating_collection.find_one({
        'category_id': data['category_id'],
        'target_id': data['target_id'],
        'user_id': data['user_id']
    })
    if existing:
        return jsonify({
            'success': False,
            'error': '您已经对该对象评过分了'
        }), 400

    # 创建评分记录
    now = datetime.utcnow()
    rating_doc = {
        'category_id': data['category_id'],
        'target_id': data['target_id'],
        'target_name': data['target_name'],
        'user_id': data['user_id'],
        'score': score,
        'comment': data.get('comment', ''),
        'likes_count': 0,
        'created_at': now,
        'updated_at': now
    }

    # 保存到数据库
    result = rating_collection.insert_one(rating_doc)
    rating_doc['_id'] = result.inserted_id

    return jsonify({
        'success': True,
        'message': '评分创建成功',
        'data': RatingCollection.to_dict(rating_doc)
    }), 201


# ==================== 单个评分操作 ====================

@rating_bp.route('/<string:rating_id>', methods=['GET'])
def get_rating(rating_id):
    """
    获取单个评分详情
    ---
    Path Parameters:
        - rating_id: 评分ID
    """
    try:
        oid = ObjectId(rating_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的评分ID格式'
        }), 400

    db = get_db()
    collection = db.ratings
    rating = collection.find_one({'_id': oid})

    if not rating:
        return jsonify({
            'success': False,
            'error': '评分不存在'
        }), 404

    return jsonify({
        'success': True,
        'data': RatingCollection.to_dict(rating)
    }), 200


@rating_bp.route('/<string:rating_id>', methods=['PUT'])
def update_rating(rating_id):
    """
    更新评分信息
    ---
    Path Parameters:
        - rating_id: 评分ID
    Request Body (JSON):
        - score: 可选，评分(1-5)
        - comment: 可选，评价内容
    """
    try:
        oid = ObjectId(rating_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的评分ID格式'
        }), 400

    db = get_db()
    collection = db.ratings

    # 检查评分是否存在
    rating = collection.find_one({'_id': oid})
    if not rating:
        return jsonify({
            'success': False,
            'error': '评分不存在'
        }), 404

    data = request.get_json()

    if not data:
        return jsonify({'success': False, 'error': '请求体不能为空'}), 400

    # 构建更新文档
    update_fields = {'updated_at': datetime.utcnow()}

    # 更新字段
    if 'score' in data:
        score = data['score']
        if not isinstance(score, int) or score < 1 or score > 5:
            return jsonify({
                'success': False,
                'error': '评分必须在1-5之间'
            }), 400
        update_fields['score'] = score

    if 'comment' in data:
        update_fields['comment'] = data['comment']

    # 执行更新
    collection.update_one({'_id': oid}, {'$set': update_fields})

    # 获取更新后的文档
    updated_rating = collection.find_one({'_id': oid})

    return jsonify({
        'success': True,
        'message': '评分更新成功',
        'data': RatingCollection.to_dict(updated_rating)
    }), 200


@rating_bp.route('/<string:rating_id>', methods=['DELETE'])
def delete_rating(rating_id):
    """
    删除评分
    ---
    Path Parameters:
        - rating_id: 评分ID
    """
    try:
        oid = ObjectId(rating_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的评分ID格式'
        }), 400

    db = get_db()
    collection = db.ratings

    # 检查评分是否存在
    rating = collection.find_one({'_id': oid})
    if not rating:
        return jsonify({
            'success': False,
            'error': '评分不存在'
        }), 404

    # 删除评分及其相关的评论和点赞
    collection.delete_one({'_id': oid})
    db.rating_comments.delete_many({'rating_id': rating_id})
    db.rating_likes.delete_many({'rating_id': rating_id})

    return jsonify({
        'success': True,
        'message': '评分删除成功'
    }), 200


# ==================== 点赞功能 ====================

@rating_bp.route('/<string:rating_id>/like', methods=['POST'])
def like_rating(rating_id):
    """
    点赞评分
    ---
    Path Parameters:
        - rating_id: 评分ID
    Request Body (JSON):
        - user_id: 必填，用户ID
    """
    try:
        oid = ObjectId(rating_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的评分ID格式'
        }), 400

    data = request.get_json()

    if not data or 'user_id' not in data:
        return jsonify({
            'success': False,
            'error': '缺少user_id参数'
        }), 400

    user_id = data['user_id']

    db = get_db()

    # 检查评分是否存在
    rating_collection = db.ratings
    rating = rating_collection.find_one({'_id': oid})
    if not rating:
        return jsonify({
            'success': False,
            'error': '评分不存在'
        }), 404

    # 检查是否已经点赞
    like_collection = db.rating_likes
    existing_like = like_collection.find_one({
        'rating_id': rating_id,
        'user_id': user_id
    })
    if existing_like:
        return jsonify({
            'success': False,
            'error': '已经点赞过该评分'
        }), 400

    # 创建点赞记录
    like_doc = {
        'rating_id': rating_id,
        'user_id': user_id,
        'created_at': datetime.utcnow()
    }
    like_collection.insert_one(like_doc)

    # 更新点赞数
    new_likes_count = (rating.get('likes_count') or 0) + 1
    rating_collection.update_one({'_id': oid}, {'$set': {'likes_count': new_likes_count}})

    return jsonify({
        'success': True,
        'message': '点赞成功',
        'data': {
            'rating_id': rating_id,
            'user_id': user_id,
            'likes_count': new_likes_count
        }
    }), 201


# ==================== 评论功能 ====================

@rating_bp.route('/<string:rating_id>/comments', methods=['GET'])
def get_comments(rating_id):
    """
    获取评分的评论列表
    ---
    Path Parameters:
        - rating_id: 评分ID
    Query Parameters:
        - page: 页码，默认1
        - per_page: 每页数量，默认20，最大100
    """
    try:
        oid = ObjectId(rating_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的评分ID格式'
        }), 400

    db = get_db()

    # 检查评分是否存在
    rating_collection = db.ratings
    rating = rating_collection.find_one({'_id': oid})
    if not rating:
        return jsonify({
            'success': False,
            'error': '评分不存在'
        }), 404

    # 获取分页参数
    page = request.args.get('page', 1, type=int)
    per_page = min(
        request.args.get('per_page', 20, type=int),
        100
    )

    # 查询评论
    comment_collection = db.rating_comments
    query = {'rating_id': rating_id}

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
        comments.append(RatingCommentCollection.to_dict(doc))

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


@rating_bp.route('/<string:rating_id>/comments', methods=['POST'])
def add_comment(rating_id):
    """
    添加评论
    ---
    Path Parameters:
        - rating_id: 评分ID
    Request Body (JSON):
        - user_id: 必填，用户ID
        - content: 必填，评论内容
    """
    try:
        oid = ObjectId(rating_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的评分ID格式'
        }), 400

    # 检查评分是否存在
    db = get_db()
    rating_collection = db.ratings
    rating = rating_collection.find_one({'_id': oid})
    if not rating:
        return jsonify({
            'success': False,
            'error': '评分不存在'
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
        'rating_id': rating_id,
        'user_id': data['user_id'],
        'content': data['content'].strip(),
        'created_at': datetime.utcnow()
    }

    comment_collection = db.rating_comments
    result = comment_collection.insert_one(comment_doc)
    comment_doc['_id'] = result.inserted_id

    return jsonify({
        'success': True,
        'message': '评论添加成功',
        'data': RatingCommentCollection.to_dict(comment_doc)
    }), 201


# ==================== 统计功能 ====================

@rating_bp.route('/stats/<string:category_id>', methods=['GET'])
def get_category_stats(category_id):
    """
    获取分类统计信息
    ---
    Path Parameters:
        - category_id: 分类ID
    Query Parameters:
        - target_id: 可选，按目标对象ID筛选
    """
    try:
        category_oid = ObjectId(category_id)
    except Exception:
        return jsonify({
            'success': False,
            'error': '无效的分类ID格式'
        }), 400

    db = get_db()

    # 检查分类是否存在
    category_collection = db.rating_categories
    category = category_collection.find_one({'_id': category_oid})
    if not category:
        return jsonify({
            'success': False,
            'error': '分类不存在'
        }), 404

    # 构建基础查询
    query = {'category_id': category_id}

    # 可选的目标对象筛选
    target_id = request.args.get('target_id', type=int)
    if target_id:
        query['target_id'] = target_id

    # 查询评分
    rating_collection = db.ratings
    cursor = rating_collection.find(query)
    ratings = list(cursor)

    if not ratings:
        return jsonify({
            'success': True,
            'data': {
                'category_id': category_id,
                'category_name': category.get('name', ''),
                'target_id': target_id,
                'total_count': 0,
                'average_score': 0,
                'score_distribution': {
                    '1': 0,
                    '2': 0,
                    '3': 0,
                    '4': 0,
                    '5': 0
                }
            }
        }), 200

    # 计算平均分
    total_score = sum(r.get('score', 0) for r in ratings)
    average_score = round(total_score / len(ratings), 2)

    # 计算评分分布
    score_distribution = {str(i): 0 for i in range(1, 6)}
    for r in ratings:
        score_distribution[str(r.get('score'))] = score_distribution.get(str(r.get('score')), 0) + 1

    return jsonify({
        'success': True,
        'data': {
            'category_id': category_id,
            'category_name': category.get('name', ''),
            'target_id': target_id,
            'total_count': len(ratings),
            'average_score': average_score,
            'score_distribution': score_distribution
        }
    }), 200


@rating_bp.route('/stats/all', methods=['GET'])
def get_all_stats():
    """
    获取全部分类的统计信息
    """
    db = get_db()

    # 查询所有激活的分类
    category_collection = db.rating_categories
    cursor = category_collection.find({'is_active': True})

    stats = []
    rating_collection = db.ratings

    for category in cursor:
        category_id = str(category.get('_id'))

        # 获取该分类的所有评分
        ratings_cursor = rating_collection.find({'category_id': category_id})
        ratings = list(ratings_cursor)

        if ratings:
            total_score = sum(r.get('score', 0) for r in ratings)
            average_score = round(total_score / len(ratings), 2)
            total_count = len(ratings)
        else:
            average_score = 0
            total_count = 0

        stats.append({
            'category_id': category_id,
            'category_name': category.get('name', ''),
            'total_count': total_count,
            'average_score': average_score
        })

    return jsonify({
        'success': True,
        'data': stats
    }), 200


# ==================== 错误处理 ====================

@rating_bp.errorhandler(404)
def not_found(error):
    """404错误处理"""
    return jsonify({
        'success': False,
        'error': '资源未找到'
    }), 404


@rating_bp.errorhandler(500)
def internal_error(error):
    """500错误处理"""
    return jsonify({
        'success': False,
        'error': '服务器内部错误'
    }), 500