"""
Flask后端 - MongoDB版本
基于 https://github.com/mc-lhz/XMYZStudent 分析重构
排除 tally 模块
"""

from flask import Flask, jsonify
from flask_cors import CORS
from config_mongo import config_by_name
import os
from bson import ObjectId
from datetime import datetime


app = Flask(__name__)
CORS(app, resources={r"/api/*": {"origins": "*"}})

# 配置
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', 'xmyz-secret-key-2024')
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
app.config['MONGO_URI'] = os.environ.get('MONGO_URI', 'mongodb://localhost:27017/xmyz_student')
app.config['USE_MOCK'] = os.environ.get('USE_MOCK', 'true').lower() == 'true'
app.config['MONGO_DB'] = 'xmyz_student'

# 初始化MongoDB
def init_db():
    global db
    if app.config.get('USE_MOCK'):
        import mongomock
        db = mongomock.MongoClient()[app.config['MONGO_DB']]
    else:
        from pymongo import MongoClient
        client = MongoClient(app.config['MONGO_URI'])
        db = client[app.config['MONGO_DB']]
    
    # 挂载到app
    app.db = db
    return db

db = init_db()


def to_json(obj):
    """转换ObjectId和datetime为字符串"""
    if obj is None:
        return None
    if isinstance(obj, list):
        return [to_json(d) for d in obj]
    if isinstance(obj, dict):
        result = {}
        for k, v in obj.items():
            if isinstance(v, ObjectId):
                result[k] = str(v)
            elif isinstance(v, datetime):
                result[k] = v.isoformat()
            else:
                result[k] = to_json(v)
        return result
    if isinstance(obj, ObjectId):
        return str(obj)
    return obj


# 错误处理
@app.errorhandler(404)
def not_found(e):
    return jsonify({'error': 'Not found'}), 404


@app.errorhandler(500)
def server_error(e):
    return jsonify({'error': 'Internal server error'}), 500


# 根路由
@app.route('/')
def index():
    return jsonify({
        'name': 'XMYZ Student Platform API (MongoDB)',
        'version': '2.0.0',
        'database': 'MongoDB',
        'mock': app.config.get('USE_MOCK'),
        'docs': '/api/docs'
    })


@app.route('/health')
def health():
    return jsonify({'status': 'ok', 'db': 'MongoDB'})


# ==================== 认证相关 ====================
@app.route('/api/auth/login', methods=['POST'])
def auth_login():
    from flask import request
    data = request.get_json() or {}
    username = data.get('username', '')
    password = data.get('password', '')
    
    # 从MongoDB查找用户
    user = db.users.find_one({'username': username})
    if user:
        return jsonify({
            'code': 200,
            'message': '登录成功',
            'data': {
                'token': f'mongo_token_{user["_id"]}',
                'user': to_json(user)
            }
        })
    else:
        # 创建新用户（演示用）
        new_user = {
            'username': username,
            'nickname': username,
            'email': f'{username}@example.com',
            'avatar': 'https://example.com/avatar/default.png',
            'created_at': datetime.utcnow()
        }
        result = db.users.insert_one(new_user)
        new_user['_id'] = result.inserted_id
        return jsonify({
            'code': 200,
            'message': '登录成功（新用户）',
            'data': {
                'token': f'mongo_token_{result.inserted_id}',
                'user': to_json(new_user)
            }
        })


@app.route('/api/auth/register', methods=['POST'])
def auth_register():
    from flask import request
    data = request.get_json() or {}
    username = data.get('username', '')
    email = data.get('email', '')
    
    user = {
        'username': username,
        'email': email,
        'nickname': username,
        'avatar': 'https://example.com/avatar/default.png',
        'created_at': datetime.utcnow()
    }
    result = db.users.insert_one(user)
    user['_id'] = result.inserted_id
    
    return jsonify({
        'code': 200,
        'message': '注册成功',
        'data': to_json(user)
    })


@app.route('/api/auth/qq/authorize-url', methods=['GET'])
def auth_qq_url():
    return jsonify({
        'code': 200,
        'data': {'url': 'https://graph.qq.com/oauth2.0/authorize?client_id=xxx'}
    })


# ==================== 用户相关 ====================
@app.route('/api/user/profile', methods=['GET'])
def user_profile():
    user_id = '1'  # 模拟当前用户
    user = db.users.find_one({'_id': ObjectId(user_id) if ObjectId.is_valid(user_id) else user_id})
    if user:
        return jsonify({'code': 200, 'data': to_json(user)})
    return jsonify({'code': 404, 'message': '用户不存在'})


# ==================== 评分社区 ====================
@app.route('/api/rating-community/categories', methods=['GET'])
def rating_categories():
    categories = list(db.rating_categories.find())
    return jsonify({'code': 200, 'data': to_json(categories)})


@app.route('/api/rating-community/categories', methods=['POST'])
def rating_category_create():
    from flask import request
    data = request.get_json() or {}
    data['created_at'] = datetime.utcnow()
    result = db.rating_categories.insert_one(data)
    data['_id'] = result.inserted_id
    return jsonify({'code': 200, 'data': to_json(data)})


@app.route('/api/rating-community/categories/<cat_id>', methods=['PUT'])
def rating_category_update(cat_id):
    from flask import request
    data = request.get_json() or {}
    db.rating_categories.update_one({'_id': ObjectId(cat_id)}, {'$set': data})
    return jsonify({'code': 200, 'message': '更新成功'})


@app.route('/api/rating-community/rating-items', methods=['GET'])
def rating_items():
    category_id = request.args.get('category_id')
    query = {}
    if category_id:
        query['category_id'] = ObjectId(category_id) if ObjectId.is_valid(category_id) else category_id
    items = list(db.rating_items.find(query).limit(20))
    return jsonify({'code': 200, 'data': to_json(items)})


@app.route('/api/rating-community/rating-items', methods=['POST'])
def rating_item_create():
    from flask import request
    data = request.get_json() or {}
    data['rating'] = 0.0
    data['rating_count'] = 0
    data['created_at'] = datetime.utcnow()
    result = db.rating_items.insert_one(data)
    data['_id'] = result.inserted_id
    return jsonify({'code': 200, 'data': to_json(data)})


@app.route('/api/rating-community/hot-items', methods=['GET'])
def rating_hot_items():
    items = list(db.rating_items.find().sort('rating', -1).limit(10))
    return jsonify({'code': 200, 'data': to_json(items)})


@app.route('/api/rating-community/random-items', methods=['GET'])
def rating_random_items():
    # 简单随机：取前20条然后shuffle
    import random
    items = list(db.rating_items.find().limit(20))
    random.shuffle(items)
    return jsonify({'code': 200, 'data': to_json(items[:5])})


@app.route('/api/rating-community/ratings', methods=['POST'])
def rating_submit():
    from flask import request
    data = request.get_json() or {}
    data['created_at'] = datetime.utcnow()
    result = db.ratings.insert_one(data)
    
    # 更新评分项的平均分
    item = db.rating_items.find_one({'_id': ObjectId(data.get('item_id'))})
    if item:
        ratings = list(db.ratings.find({'item_id': ObjectId(data.get('item_id'))}))
        avg = sum(r.get('rating', 0) for r in ratings) / len(ratings) if ratings else 0
        db.rating_items.update_one(
            {'_id': ObjectId(data.get('item_id'))},
            {'$set': {'rating': avg, 'rating_count': len(ratings)}}
        )
    
    return jsonify({'code': 200, 'message': '评分成功'})


@app.route('/api/rating-community/comments', methods=['GET'])
def rating_comments():
    item_id = request.args.get('item_id')
    query = {'item_id': ObjectId(item_id)} if ObjectId.is_valid(item_id) else {'item_id': item_id}
    comments = list(db.rating_comments.find(query).limit(50))
    return jsonify({'code': 200, 'data': to_json(comments)})


@app.route('/api/rating-community/comments', methods=['POST'])
def rating_comment_create():
    from flask import request
    data = request.get_json() or {}
    data['created_at'] = datetime.utcnow()
    result = db.rating_comments.insert_one(data)
    data['_id'] = result.inserted_id
    return jsonify({'code': 200, 'data': to_json(data)})


@app.route('/api/rating-community/collections', methods=['GET'])
def collections_list():
    collections = list(db.collections.find())
    return jsonify({'code': 200, 'data': to_json(collections)})


@app.route('/api/rating-community/collections', methods=['POST'])
def collection_create():
    from flask import request
    data = request.get_json() or {}
    data['item_count'] = 0
    data['items'] = []
    data['created_at'] = datetime.utcnow()
    result = db.collections.insert_one(data)
    data['_id'] = result.inserted_id
    return jsonify({'code': 200, 'data': to_json(data)})


# ==================== 活动/比赛 ====================
@app.route('/api/campaigns', methods=['GET'])
def campaigns_list():
    campaigns = list(db.campaigns.find().limit(20))
    total = db.campaigns.count_documents({})
    return jsonify({'code': 200, 'list': to_json(campaigns), 'total': total})


@app.route('/api/campaigns/<camp_id>', methods=['GET'])
def campaigns_detail(camp_id):
    campaign = db.campaigns.find_one({'_id': ObjectId(camp_id)})
    return jsonify({'code': 200, 'data': to_json(campaign)})


@app.route('/api/admin/campaigns', methods=['POST'])
def campaigns_create():
    from flask import request
    data = request.get_json() or {}
    data['created_at'] = datetime.utcnow()
    data['current_participants'] = 0
    result = db.campaigns.insert_one(data)
    data['_id'] = result.inserted_id
    return jsonify({'code': 200, 'data': to_json(data)})


# ==================== 票务 ====================
@app.route('/api/ticket-activities', methods=['GET'])
def ticket_activities():
    activities = list(db.ticket_activities.find())
    return jsonify(to_json(activities))


@app.route('/api/tickets/grab', methods=['POST'])
def tickets_grab():
    from flask import request
    data = request.get_json() or {}
    activity_id = data.get('activity_id')
    user_id = '1'  # 模拟当前用户
    
    activity = db.ticket_activities.find_one({'_id': ObjectId(activity_id)})
    if not activity:
        return jsonify({'success': False, 'message': '活动不存在'})
    
    if activity.get('remaining_tickets', 0) <= 0:
        return jsonify({'success': False, 'message': '票已售罄'})
    
    # 抢票
    db.ticket_activities.update_one(
        {'_id': ObjectId(activity_id)},
        {'$inc': {'remaining_tickets': -1}}
    )
    
    ticket = {
        'activity_id': ObjectId(activity_id),
        'user_id': user_id,
        'status': 'valid',
        'grab_time': datetime.utcnow(),
        'qr_code': f'TICKET_{activity_id}_{user_id}'
    }
    result = db.tickets.insert_one(ticket)
    ticket['_id'] = result.inserted_id
    
    return jsonify({
        'success': True,
        'message': '抢票成功',
        'ticket': to_json(ticket),
        'activity': to_json(db.ticket_activities.find_one({'_id': ObjectId(activity_id)}))
    })


@app.route('/api/tickets/my', methods=['GET'])
def tickets_my():
    user_id = '1'
    tickets = list(db.tickets.find({'user_id': user_id}))
    return jsonify({'code': 200, 'data': to_json(tickets)})


# ==================== 辩论 ====================
@app.route('/api/debate/active', methods=['GET'])
def debate_active():
    debates = list(db.debates.find({'status': 'active'}))
    return jsonify({
        'code': 200,
        'active': to_json(debates),
        'total': len(debates)
    })


@app.route('/api/debate/me', methods=['GET'])
def debate_me():
    user_id = '1'
    debates = list(db.debates.find({'participants.user_id': user_id}))
    return jsonify({'code': 200, 'data': to_json(debates)})


# ==================== 声音问答 ====================
@app.route('/api/voices/questions', methods=['GET'])
def voices_questions():
    questions = list(db.voice_questions.find().sort('created_at', -1).limit(20))
    return jsonify({'code': 200, 'data': to_json(questions)})


@app.route('/api/voices/questions', methods=['POST'])
def voice_question_create():
    from flask import request
    data = request.get_json() or {}
    data['created_at'] = datetime.utcnow()
    data['answer_count'] = 0
    data['view_count'] = 0
    result = db.voice_questions.insert_one(data)
    data['_id'] = result.inserted_id
    return jsonify({'code': 200, 'data': to_json(data)})


@app.route('/api/voices/mine', methods=['GET'])
def voices_mine():
    user_id = '1'
    questions = list(db.voice_questions.find({'user_id': user_id}))
    answers = list(db.voice_answers.find({'user_id': user_id}))
    return jsonify({
        'code': 200,
        'data': {
            'questions': to_json(questions),
            'answers': to_json(answers)
        }
    })


# ==================== 博物馆 ====================
@app.route('/api/museum/events', methods=['GET'])
def museum_events():
    events = list(db.museum_events.find())
    return jsonify({'code': 200, 'data': to_json(events)})


@app.route('/api/museum/events/<event_id>', methods=['GET'])
def museum_event_detail(event_id):
    event = db.museum_events.find_one({'_id': ObjectId(event_id)})
    return jsonify({'code': 200, 'data': to_json(event)})


# ==================== 宿舍 ====================
@app.route('/api/dorm/buildings', methods=['GET'])
def dorm_buildings():
    buildings = list(db.buildings.find())
    return jsonify({'code': 200, 'data': to_json(buildings)})


@app.route('/api/dorm/time-periods', methods=['GET'])
def dorm_time_periods():
    periods = list(db.time_periods.find())
    return jsonify({'code': 200, 'data': to_json(periods)})


@app.route('/api/dorm/time-periods', methods=['POST'])
def dorm_time_period_create():
    from flask import request
    data = request.get_json() or {}
    result = db.time_periods.insert_one(data)
    data['_id'] = result.inserted_id
    return jsonify({'code': 200, 'data': to_json(data)})


@app.route('/api/ringtone', methods=['GET'])
def ringtone_list():
    ringtones = list(db.ringtones.find())
    return jsonify({'code': 200, 'data': to_json(ringtones)})


# ==================== 消息 ====================
@app.route('/api/messages', methods=['GET'])
def messages_list():
    user_id = '1'
    messages = list(db.messages.find({'user_id': user_id}).sort('created_at', -1).limit(20))
    return jsonify({'code': 200, 'data': to_json(messages)})


@app.route('/api/messages/unread-count', methods=['GET'])
def messages_unread():
    user_id = '1'
    count = db.messages.count_documents({'user_id': user_id, 'read': False})
    return jsonify({'code': 200, 'data': {'count': count}})


@app.route('/api/messages/<msg_id>/read', methods=['POST'])
def message_mark_read(msg_id):
    db.messages.update_one({'_id': ObjectId(msg_id)}, {'$set': {'read': True}})
    return jsonify({'code': 200, 'message': '已标记为已读'})


# ==================== 万能墙 ====================
@app.route('/api/wall/posts', methods=['GET'])
def wall_posts():
    posts = list(db.wall_posts.find().sort('created_at', -1).limit(20))
    return jsonify({'code': 200, 'data': to_json(posts)})


@app.route('/api/wall/posts', methods=['POST'])
def wall_post_create():
    from flask import request
    data = request.get_json() or {}
    data['created_at'] = datetime.utcnow()
    data['likes'] = 0
    data['comments_count'] = 0
    data['comments'] = []
    result = db.wall_posts.insert_one(data)
    data['_id'] = result.inserted_id
    return jsonify({'code': 200, 'data': to_json(data)})


# ==================== 成绩 ====================
@app.route('/api/grade/exams', methods=['GET'])
def grade_exams():
    exams = list(db.exams.find())
    return jsonify({'code': 200, 'data': to_json(exams)})


@app.route('/api/grade/status', methods=['GET'])
def grade_status():
    user_id = '1'
    grades = list(db.grades.find({'user_id': user_id}))
    return jsonify({'code': 200, 'data': to_json(grades)})


# ==================== 投票 ====================
@app.route('/api/voting/campaigns/<camp_id>/options', methods=['GET'])
def voting_options(camp_id):
    options = list(db.vote_options.find({'campaign_id': ObjectId(camp_id)}))
    return jsonify({'code': 200, 'data': to_json(options)})


@app.route('/api/voting/vote', methods=['POST'])
def voting_vote():
    from flask import request
    data = request.get_json() or {}
    option_id = data.get('option_id')
    
    db.vote_options.update_one(
        {'_id': ObjectId(option_id)},
        {'$inc': {'vote_count': 1}}
    )
    return jsonify({'code': 200, 'message': '投票成功'})


# ==================== 其他 ====================
@app.route('/api/banners', methods=['GET'])
def banners():
    banners = list(db.banners.find())
    return jsonify({'code': 200, 'data': to_json(banners)})


@app.route('/api/campuses', methods=['GET'])
def campuses():
    campuses = list(db.campuses.find())
    return jsonify({'code': 200, 'data': to_json(campuses)})


@app.route('/api/permissions/my', methods=['GET'])
def permissions_my():
    return jsonify({'code': 200, 'data': {'permissions': ['read', 'write']}})


# 初始化一些示例数据
def init_sample_data():
    """初始化示例数据"""
    if db.rating_categories.count_documents({}) == 0:
        sample_categories = [
            {'name': '语文', 'icon': 'book', 'status': 'active'},
            {'name': '数学', 'icon': 'calculator', 'status': 'active'},
            {'name': '英语', 'icon': 'globe', 'status': 'active'},
            {'name': '物理', 'icon': 'atom', 'status': 'active'},
        ]
        db.rating_categories.insert_many(sample_categories)
    
    if db.campaigns.count_documents({}) == 0:
        sample_campaigns = [
            {
                'title': '校园创意设计大赛',
                'type': 'competition',
                'description': '发挥你的创意，设计校园文创产品',
                'status': 'active',
                'current_participants': 45,
                'max_participants': 100,
                'tags': ['设计', '创意']
            },
            {
                'title': '年度摄影展征集',
                'type': 'exhibition',
                'description': '用镜头记录校园美好瞬间',
                'status': 'active',
                'current_participants': 78,
                'max_participants': 200,
                'tags': ['摄影', '校园']
            },
        ]
        db.campaigns.insert_many(sample_campaigns)
    
    if db.ticket_activities.count_documents({}) == 0:
        sample_activities = [
            {'title': '校园歌手大赛决赛', 'total_tickets': 500, 'remaining_tickets': 342, 'status': 'ongoing'},
            {'title': '学术讲座：AI未来展望', 'total_tickets': 200, 'remaining_tickets': 45, 'status': 'ongoing'},
            {'title': '篮球赛决赛', 'total_tickets': 300, 'remaining_tickets': 120, 'status': 'ongoing'},
        ]
        db.ticket_activities.insert_many(sample_activities)


# 启动时初始化
with app.app_context():
    init_sample_data()


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=True)