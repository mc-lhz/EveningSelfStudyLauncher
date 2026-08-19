"""
Community业务路由
RESTful API实现 - 评分社区模块
"""
from flask import Blueprint, request, jsonify, current_app
from models import db, Post, PostComment, PostLike

# 创建蓝图
community_bp = Blueprint('community', __name__, url_prefix='/api/community')


# ==================== 帖子列表相关接口 ====================

@community_bp.route('', methods=['GET'])
def get_posts():
    """
    获取社区帖子列表
    支持分页、筛选和排序
    ---
    Query Parameters:
        - page: 页码，默认1
        - per_page: 每页数量，默认20，最大100
        - category: 按分类筛选
        - author_id: 按作者ID筛选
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
    author_id = request.args.get('author_id', type=int)

    # 获取排序参数
    sort_field = request.args.get('sort', 'created_at')
    sort_order = request.args.get('order', 'desc').lower()

    # 构建查询
    query = Post.query

    # 应用筛选条件
    if category:
        query = query.filter(Post.category == category)
    if author_id:
        query = query.filter(Post.author_id == author_id)

    # 应用排序
    if hasattr(Post, sort_field):
        sort_column = getattr(Post, sort_field)
        if sort_order == 'asc':
            query = query.order_by(sort_column.asc())
        else:
            query = query.order_by(sort_column.desc())

    # 执行分页查询
    pagination = query.paginate(page=page, per_page=per_page, error_out=False)

    # 构建响应
    return jsonify({
        'success': True,
        'data': [post.to_dict() for post in pagination.items],
        'pagination': {
            'page': page,
            'per_page': per_page,
            'total': pagination.total,
            'pages': pagination.pages,
            'has_next': pagination.has_next,
            'has_prev': pagination.has_prev
        }
    }), 200


@community_bp.route('', methods=['POST'])
def create_post():
    """
    创建新帖子
    ---
    Request Body (JSON):
        - title: 必填，标题
        - content: 必填，内容
        - author_id: 必填，作者ID
        - category: 可选，分类
        - image_urls: 可选，图片URL列表或逗号分隔字符串
    """
    data = request.get_json()

    # 验证必填字段
    if not data:
        return jsonify({'success': False, 'error': '请求体不能为空'}), 400

    required_fields = ['title', 'content', 'author_id']
    missing_fields = [field for field in required_fields if field not in data or not data[field]]
    if missing_fields:
        return jsonify({
            'success': False,
            'error': f'缺少必填字段: {", ".join(missing_fields)}'
        }), 400

    # 处理图片URLs
    image_urls = data.get('image_urls', '')
    if isinstance(image_urls, list):
        image_urls = ','.join(image_urls)

    # 创建帖子对象
    post = Post(
        title=data['title'],
        content=data['content'],
        author_id=data['author_id'],
        category=data.get('category', ''),
        image_urls=image_urls,
        likes_count=0,
        shares_count=0,
        views_count=0
    )

    # 保存到数据库
    db.session.add(post)
    db.session.commit()

    return jsonify({
        'success': True,
        'message': '帖子创建成功',
        'data': post.to_dict()
    }), 201


# ==================== 单个帖子操作 ====================

@community_bp.route('/<int:post_id>', methods=['GET'])
def get_post(post_id):
    """
    获取单个帖子详情
    ---
    Path Parameters:
        - post_id: 帖子ID

    Query Parameters:
        - user_id: 可选，用户ID（用于判断是否已点赞）
    """
    post = Post.query.get(post_id)

    if not post:
        return jsonify({
            'success': False,
            'error': '帖子不存在'
        }), 404

    # 增加浏览次数
    post.views_count = (post.views_count or 0) + 1
    db.session.commit()

    # 获取当前登录用户的点赞状态
    user_id = request.args.get('user_id', type=int)
    is_liked = False
    if user_id:
        existing_like = PostLike.query.filter_by(post_id=post_id, user_id=user_id).first()
        is_liked = True if existing_like else False

    post_data = post.to_dict()
    post_data['is_liked'] = is_liked

    return jsonify({
        'success': True,
        'data': post_data
    }), 200


@community_bp.route('/<int:post_id>', methods=['PUT'])
def update_post(post_id):
    """
    更新帖子信息
    ---
    Path Parameters:
        - post_id: 帖子ID
    Request Body (JSON):
        - title: 可选，标题
        - content: 可选，内容
        - category: 可选，分类
        - image_urls: 可选，图片URL列表或逗号分隔字符串
    """
    post = Post.query.get(post_id)

    if not post:
        return jsonify({
            'success': False,
            'error': '帖子不存在'
        }), 404

    data = request.get_json()

    if not data:
        return jsonify({'success': False, 'error': '请求体不能为空'}), 400

    # 更新字段
    if 'title' in data and data['title']:
        post.title = data['title']
    if 'content' in data:
        post.content = data['content']
    if 'category' in data:
        post.category = data['category']
    if 'image_urls' in data:
        image_urls = data['image_urls']
        if isinstance(image_urls, list):
            image_urls = ','.join(image_urls)
        post.image_urls = image_urls

    db.session.commit()

    return jsonify({
        'success': True,
        'message': '帖子更新成功',
        'data': post.to_dict()
    }), 200


@community_bp.route('/<int:post_id>', methods=['DELETE'])
def delete_post(post_id):
    """
    删除帖子
    ---
    Path Parameters:
        - post_id: 帖子ID
    """
    post = Post.query.get(post_id)

    if not post:
        return jsonify({
            'success': False,
            'error': '帖子不存在'
        }), 404

    # 删除帖子（通过级联删除自动删除相关评论和点赞）
    db.session.delete(post)
    db.session.commit()

    return jsonify({
        'success': True,
        'message': '帖子删除成功'
    }), 200


# ==================== 点赞功能 ====================

@community_bp.route('/<int:post_id>/like', methods=['POST'])
def like_post(post_id):
    """
    点赞帖子
    ---
    Path Parameters:
        - post_id: 帖子ID
    Request Body (JSON):
        - user_id: 必填，用户ID
    """
    post = Post.query.get(post_id)

    if not post:
        return jsonify({
            'success': False,
            'error': '帖子不存在'
        }), 404

    data = request.get_json()

    if not data or 'user_id' not in data:
        return jsonify({
            'success': False,
            'error': '缺少user_id参数'
        }), 400

    user_id = data['user_id']

    # 检查是否已经点赞
    existing_like = PostLike.query.filter_by(post_id=post_id, user_id=user_id).first()
    if existing_like:
        return jsonify({
            'success': False,
            'error': '已经点赞过该帖子'
        }), 400

    # 创建点赞记录
    like = PostLike(post_id=post_id, user_id=user_id)
    db.session.add(like)

    # 更新点赞数
    post.likes_count = (post.likes_count or 0) + 1

    db.session.commit()

    return jsonify({
        'success': True,
        'message': '点赞成功',
        'data': {
            'post_id': post_id,
            'user_id': user_id,
            'likes_count': post.likes_count
        }
    }), 201


# ==================== 分享功能 ====================

@community_bp.route('/<int:post_id>/share', methods=['POST'])
def share_post(post_id):
    """
    分享帖子（分享数+1）
    ---
    Path Parameters:
        - post_id: 帖子ID
    Request Body (JSON):
        - user_id: 可选，用户ID
    """
    post = Post.query.get(post_id)

    if not post:
        return jsonify({
            'success': False,
            'error': '帖子不存在'
        }), 404

    # 更新分享数
    post.shares_count = (post.shares_count or 0) + 1

    db.session.commit()

    return jsonify({
        'success': True,
        'message': '分享成功',
        'data': {
            'post_id': post_id,
            'shares_count': post.shares_count
        }
    }), 200


# ==================== 评论功能 ====================

@community_bp.route('/<int:post_id>/comments', methods=['GET'])
def get_comments(post_id):
    """
    获取帖子的评论列表
    ---
    Path Parameters:
        - post_id: 帖子ID
    Query Parameters:
        - page: 页码，默认1
        - per_page: 每页数量，默认20，最大100
        - parent_comment_id: 可选，筛选顶级评论或回复
    """
    post = Post.query.get(post_id)

    if not post:
        return jsonify({
            'success': False,
            'error': '帖子不存在'
        }), 404

    # 获取分页参数
    page = request.args.get('page', 1, type=int)
    per_page = min(
        request.args.get('per_page', 20, type=int),
        100
    )

    # 获取父评论筛选参数
    parent_comment_id = request.args.get('parent_comment_id', type=int)

    # 构建查询
    query = PostComment.query.filter_by(post_id=post_id)

    # 如果指定了parent_comment_id，则筛选回复；否则筛选顶级评论
    if parent_comment_id is not None:
        query = query.filter_by(parent_comment_id=parent_comment_id)

    # 按创建时间降序排列
    pagination = query.order_by(PostComment.created_at.desc()) \
        .paginate(page=page, per_page=per_page, error_out=False)

    return jsonify({
        'success': True,
        'data': [comment.to_dict() for comment in pagination.items],
        'pagination': {
            'page': page,
            'per_page': per_page,
            'total': pagination.total,
            'pages': pagination.pages,
            'has_next': pagination.has_next,
            'has_prev': pagination.has_prev
        }
    }), 200


@community_bp.route('/<int:post_id>/comments', methods=['POST'])
def add_comment(post_id):
    """
    添加评论
    ---
    Path Parameters:
        - post_id: 帖子ID
    Request Body (JSON):
        - user_id: 必填，用户ID
        - content: 必填，评论内容
        - parent_comment_id: 可选，父评论ID（用于回复）
    """
    post = Post.query.get(post_id)

    if not post:
        return jsonify({
            'success': False,
            'error': '帖子不存在'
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

    # 检查父评论是否存在（如果提供了parent_comment_id）
    parent_comment_id = data.get('parent_comment_id')
    if parent_comment_id:
        parent_comment = PostComment.query.get(parent_comment_id)
        if not parent_comment:
            return jsonify({
                'success': False,
                'error': '父评论不存在'
            }), 400
        if parent_comment.post_id != post_id:
            return jsonify({
                'success': False,
                'error': '父评论不属于该帖子'
            }), 400

    # 创建评论
    comment = PostComment(
        post_id=post_id,
        user_id=data['user_id'],
        content=data['content'].strip(),
        parent_comment_id=parent_comment_id
    )

    db.session.add(comment)
    db.session.commit()

    return jsonify({
        'success': True,
        'message': '评论添加成功',
        'data': comment.to_dict()
    }), 201


# ==================== 删除评论 ====================

@community_bp.route('/comments/<int:comment_id>', methods=['DELETE'])
def delete_comment(comment_id):
    """
    删除评论
    ---
    Path Parameters:
        - comment_id: 评论ID
    """
    comment = PostComment.query.get(comment_id)

    if not comment:
        return jsonify({
            'success': False,
            'error': '评论不存在'
        }), 404

    db.session.delete(comment)
    db.session.commit()

    return jsonify({
        'success': True,
        'message': '评论删除成功'
    }), 200


# ==================== 错误处理 ====================

@community_bp.errorhandler(404)
def not_found(error):
    """404错误处理"""
    return jsonify({
        'success': False,
        'error': '资源未找到'
    }), 404


@community_bp.errorhandler(500)
def internal_error(error):
    """500错误处理"""
    db.session.rollback()
    return jsonify({
        'success': False,
        'error': '服务器内部错误'
    }), 500