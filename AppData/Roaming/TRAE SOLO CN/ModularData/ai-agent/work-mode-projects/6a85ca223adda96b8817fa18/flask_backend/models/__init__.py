"""
MongoDB 数据模型
"""
from datetime import datetime
from bson import ObjectId

# 全局MongoDB客户端（稍后由app初始化）
mongo = None


def init_mongo(mongo_client):
    """初始化MongoDB连接"""
    global mongo
    mongo = mongo_client


def serialize_doc(doc):
    """将MongoDB文档转换为可序列化格式"""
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


# ==================== 用户模型 ====================
class UserModel:
    """用户集合"""
    COLLECTION = 'users'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        data['updated_at'] = datetime.utcnow()
        return mongo.db.users.insert_one(data)

    @staticmethod
    def find_by_id(user_id):
        return mongo.db.users.find_one({'_id': ObjectId(user_id) if ObjectId.is_valid(user_id) else user_id})

    @staticmethod
    def find_by_username(username):
        return mongo.db.users.find_one({'username': username})

    @staticmethod
    def find_by_phone(phone):
        return mongo.db.users.find_one({'phone': phone})

    @staticmethod
    def find_all(page=1, page_size=20):
        skip = (page - 1) * page_size
        return list(mongo.db.users.find().skip(skip).limit(page_size))

    @staticmethod
    def update(user_id, data):
        data['updated_at'] = datetime.utcnow()
        return mongo.db.users.update_one(
            {'_id': ObjectId(user_id)},
            {'$set': data}
        )

    @staticmethod
    def delete(user_id):
        return mongo.db.users.delete_one({'_id': ObjectId(user_id)})


# ==================== 活动/比赛模型 ====================
class CampaignModel:
    """活动集合"""
    COLLECTION = 'campaigns'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        return mongo.db.campaigns.insert_one(data)

    @staticmethod
    def find_by_id(campaign_id):
        return mongo.db.campaigns.find_one({'_id': ObjectId(campaign_id) if ObjectId.is_valid(campaign_id) else campaign_id})

    @staticmethod
    def find_all(status=None, page=1, page_size=20):
        query = {}
        if status:
            query['status'] = status
        skip = (page - 1) * page_size
        return list(mongo.db.campaigns.find(query).skip(skip).limit(page_size))

    @staticmethod
    def update(campaign_id, data):
        return mongo.db.campaigns.update_one(
            {'_id': ObjectId(campaign_id)},
            {'$set': data}
        )

    @staticmethod
    def delete(campaign_id):
        return mongo.db.campaigns.delete_one({'_id': ObjectId(campaign_id)})

    @staticmethod
    def count(status=None):
        query = {}
        if status:
            query['status'] = status
        return mongo.db.campaigns.count_documents(query)


# ==================== 评分社区模型 ====================
class RatingCategoryModel:
    """评分分类"""
    COLLECTION = 'rating_categories'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        return mongo.db.rating_categories.insert_one(data)

    @staticmethod
    def find_all(status=None):
        query = {}
        if status:
            query['status'] = status
        return list(mongo.db.rating_categories.find(query))

    @staticmethod
    def find_by_id(cat_id):
        return mongo.db.rating_categories.find_one({'_id': ObjectId(cat_id)})

    @staticmethod
    def update(cat_id, data):
        return mongo.db.rating_categories.update_one(
            {'_id': ObjectId(cat_id)},
            {'$set': data}
        )

    @staticmethod
    def delete(cat_id):
        return mongo.db.rating_categories.delete_one({'_id': ObjectId(cat_id)})


class RatingItemModel:
    """评分项"""
    COLLECTION = 'rating_items'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        data['rating'] = 0.0
        data['rating_count'] = 0
        return mongo.db.rating_items.insert_one(data)

    @staticmethod
    def find_all(category_id=None, page=1, page_size=20):
        query = {}
        if category_id:
            query['category_id'] = ObjectId(category_id) if ObjectId.is_valid(category_id) else category_id
        skip = (page - 1) * page_size
        return list(mongo.db.rating_items.find(query).skip(skip).limit(page_size))

    @staticmethod
    def find_by_id(item_id):
        return mongo.db.rating_items.find_one({'_id': ObjectId(item_id)})

    @staticmethod
    def update(item_id, data):
        return mongo.db.rating_items.update_one(
            {'_id': ObjectId(item_id)},
            {'$set': data}
        )

    @staticmethod
    def delete(item_id):
        return mongo.db.rating_items.delete_one({'_id': ObjectId(item_id)})

    @staticmethod
    def find_hot(limit=10):
        return list(mongo.db.rating_items.find().sort('rating', -1).limit(limit))

    @staticmethod
    def find_random(limit=5):
        return list(mongo.db.rating_items.aggregate([
            {'$sample': {'size': limit}}
        ]))


class RatingModel:
    """评分"""
    COLLECTION = 'ratings'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        return mongo.db.ratings.insert_one(data)

    @staticmethod
    def find_by_item(item_id):
        return list(mongo.db.ratings.find({'item_id': ObjectId(item_id) if ObjectId.is_valid(item_id) else item_id}))

    @staticmethod
    def find_by_user(user_id):
        return list(mongo.db.ratings.find({'user_id': user_id}))


class RatingCommentModel:
    """评分评论"""
    COLLECTION = 'rating_comments'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        return mongo.db.rating_comments.insert_one(data)

    @staticmethod
    def find_by_item(item_id, page=1, page_size=20):
        query = {'item_id': ObjectId(item_id) if ObjectId.is_valid(item_id) else item_id}
        skip = (page - 1) * page_size
        return list(mongo.db.rating_comments.find(query).skip(skip).limit(page_size))

    @staticmethod
    def delete(comment_id):
        return mongo.db.rating_comments.delete_one({'_id': ObjectId(comment_id)})


class CollectionModel:
    """收藏夹"""
    COLLECTION = 'collections'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        data['item_count'] = 0
        return mongo.db.collections.insert_one(data)

    @staticmethod
    def find_by_user(user_id):
        return list(mongo.db.collections.find({'user_id': user_id}))

    @staticmethod
    def find_by_id(collection_id):
        return mongo.db.collections.find_one({'_id': ObjectId(collection_id)})

    @staticmethod
    def add_item(collection_id, item_id):
        return mongo.db.collections.update_one(
            {'_id': ObjectId(collection_id)},
            {
                '$push': {'items': item_id},
                '$inc': {'item_count': 1}
            }
        )


# ==================== 声音问答模型 ====================
class VoiceQuestionModel:
    """声音问答问题"""
    COLLECTION = 'voice_questions'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        data['answer_count'] = 0
        data['view_count'] = 0
        return mongo.db.voice_questions.insert_one(data)

    @staticmethod
    def find_all(page=1, page_size=20):
        skip = (page - 1) * page_size
        return list(mongo.db.voice_questions.find().sort('created_at', -1).skip(skip).limit(page_size))

    @staticmethod
    def find_by_id(qid):
        return mongo.db.voice_questions.find_one({'_id': ObjectId(qid)})

    @staticmethod
    def find_by_user(user_id):
        return list(mongo.db.voice_questions.find({'user_id': user_id}))

    @staticmethod
    def update(qid, data):
        return mongo.db.voice_questions.update_one(
            {'_id': ObjectId(qid)},
            {'$set': data}
        )

    @staticmethod
    def delete(qid):
        return mongo.db.voice_questions.delete_one({'_id': ObjectId(qid)})


class VoiceAnswerModel:
    """声音问答回答"""
    COLLECTION = 'voice_answers'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        data['votes'] = 0
        return mongo.db.voice_answers.insert_one(data)

    @staticmethod
    def find_by_question(question_id):
        return list(mongo.db.voice_answers.find({'question_id': ObjectId(question_id)}))

    @staticmethod
    def vote(answer_id, delta=1):
        return mongo.db.voice_answers.update_one(
            {'_id': ObjectId(answer_id)},
            {'$inc': {'votes': delta}}
        )


# ==================== 票务模型 ====================
class TicketActivityModel:
    """票务活动"""
    COLLECTION = 'ticket_activities'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        data['remaining_tickets'] = data.get('total_tickets', 0)
        return mongo.db.ticket_activities.insert_one(data)

    @staticmethod
    def find_all(status=None):
        query = {}
        if status:
            query['status'] = status
        return list(mongo.db.ticket_activities.find(query))

    @staticmethod
    def find_by_id(activity_id):
        return mongo.db.ticket_activities.find_one({'_id': ObjectId(activity_id)})

    @staticmethod
    def grab(activity_id, user_id):
        """抢票操作"""
        result = mongo.db.ticket_activities.update_one(
            {'_id': ObjectId(activity_id), 'remaining_tickets': {'$gt': 0}},
            {'$inc': {'remaining_tickets': -1}}
        )
        if result.modified_count > 0:
            ticket_data = {
                'activity_id': ObjectId(activity_id),
                'user_id': user_id,
                'status': 'valid',
                'grab_time': datetime.utcnow()
            }
            mongo.db.tickets.insert_one(ticket_data)
            return True
        return False


class TicketModel:
    """票券"""
    COLLECTION = 'tickets'

    @staticmethod
    def find_by_user(user_id):
        return list(mongo.db.tickets.find({'user_id': user_id}))

    @staticmethod
    def find_by_activity(activity_id):
        return list(mongo.db.tickets.find({'activity_id': ObjectId(activity_id)}))


# ==================== 辩论模型 ====================
class DebateModel:
    """辩论"""
    COLLECTION = 'debates'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        data['audience_count'] = 0
        data['positive_score'] = 0
        data['negative_score'] = 0
        return mongo.db.debates.insert_one(data)

    @staticmethod
    def find_active():
        return list(mongo.db.debates.find({'status': 'active'}))

    @staticmethod
    def find_by_id(debate_id):
        return mongo.db.debates.find_one({'_id': ObjectId(debate_id)})

    @staticmethod
    def update(debate_id, data):
        return mongo.db.debates.update_one(
            {'_id': ObjectId(debate_id)},
            {'$set': data}
        )


# ==================== 消息模型 ====================
class MessageModel:
    """消息"""
    COLLECTION = 'messages'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        data['read'] = False
        return mongo.db.messages.insert_one(data)

    @staticmethod
    def find_by_user(user_id, page=1, page_size=20):
        skip = (page - 1) * page_size
        return list(mongo.db.messages.find({'user_id': user_id}).sort('created_at', -1).skip(skip).limit(page_size))

    @staticmethod
    def unread_count(user_id):
        return mongo.db.messages.count_documents({'user_id': user_id, 'read': False})

    @staticmethod
    def mark_read(message_id):
        return mongo.db.messages.update_one(
            {'_id': ObjectId(message_id)},
            {'$set': {'read': True}}
        )


# ==================== 万能墙模型 ====================
class WallPostModel:
    """万能墙帖子"""
    COLLECTION = 'wall_posts'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        data['likes'] = 0
        data['comments_count'] = 0
        return mongo.db.wall_posts.insert_one(data)

    @staticmethod
    def find_all(page=1, page_size=20):
        skip = (page - 1) * page_size
        return list(mongo.db.wall_posts.find().sort('created_at', -1).skip(skip).limit(page_size))

    @staticmethod
    def find_by_id(post_id):
        return mongo.db.wall_posts.find_one({'_id': ObjectId(post_id)})

    @staticmethod
    def like(post_id):
        return mongo.db.wall_posts.update_one(
            {'_id': ObjectId(post_id)},
            {'$inc': {'likes': 1}}
        )

    @staticmethod
    def comment(post_id, comment_data):
        comment_data['created_at'] = datetime.utcnow()
        result = mongo.db.wall_posts.update_one(
            {'_id': ObjectId(post_id)},
            {'$push': {'comments': comment_data}, '$inc': {'comments_count': 1}}
        )
        return result


# ==================== 博物馆模型 ====================
class MuseumEventModel:
    """博物馆活动"""
    COLLECTION = 'museum_events'

    @staticmethod
    def create(data):
        data['created_at'] = datetime.utcnow()
        return mongo.db.museum_events.insert_one(data)

    @staticmethod
    def find_all(status=None):
        query = {}
        if status:
            query['status'] = status
        return list(mongo.db.museum_events.find(query))

    @staticmethod
    def find_by_id(event_id):
        return mongo.db.museum_events.find_one({'_id': ObjectId(event_id)})


# ==================== 宿舍模型 ====================
class BuildingModel:
    """宿舍楼"""
    COLLECTION = 'buildings'

    @staticmethod
    def find_all():
        return list(mongo.db.buildings.find())

    @staticmethod
    def find_by_id(building_id):
        return mongo.db.buildings.find_one({'_id': ObjectId(building_id)})


class TimePeriodModel:
    """时段"""
    COLLECTION = 'time_periods'

    @staticmethod
    def find_all():
        return list(mongo.db.time_periods.find())

    @staticmethod
    def create(data):
        return mongo.db.time_periods.insert_one(data)


class RingtoneModel:
    """铃声"""
    COLLECTION = 'ringtones'

    @staticmethod
    def find_all():
        return list(mongo.db.ringtones.find())

    @staticmethod
    def create(data):
        return mongo.db.ringtones.insert_one(data)

    @staticmethod
    def update(ring_id, data):
        return mongo.db.ringtones.update_one({'_id': ObjectId(ring_id)}, {'$set': data})


# ==================== 成绩模型 ====================
class GradeModel:
    """成绩"""
    COLLECTION = 'grades'

    @staticmethod
    def create(data):
        return mongo.db.grades.insert_one(data)

    @staticmethod
    def find_by_user(user_id):
        return list(mongo.db.grades.find({'user_id': user_id}))


class ExamModel:
    """考试"""
    COLLECTION = 'exams'

    @staticmethod
    def find_all(status=None):
        query = {}
        if status:
            query['status'] = status
        return list(mongo.db.exams.find(query))


# ==================== 投票模型 ====================
class VoteOptionModel:
    """投票选项"""
    COLLECTION = 'vote_options'

    @staticmethod
    def create(data):
        data['vote_count'] = 0
        return mongo.db.vote_options.insert_one(data)

    @staticmethod
    def find_by_campaign(campaign_id):
        return list(mongo.db.vote_options.find({'campaign_id': ObjectId(campaign_id)}))

    @staticmethod
    def vote(option_id):
        return mongo.db.vote_options.update_one(
            {'_id': ObjectId(option_id)},
            {'$inc': {'vote_count': 1}}
        )


# ==================== 收藏模型 ====================
class FavoriteModel:
    """收藏"""
    COLLECTION = 'favorites'

    @staticmethod
    def add(user_id, item_id, item_type):
        data = {
            'user_id': user_id,
            'item_id': ObjectId(item_id),
            'item_type': item_type,
            'created_at': datetime.utcnow()
        }
        return mongo.db.favorites.insert_one(data)

    @staticmethod
    def find_by_user(user_id, item_type=None):
        query = {'user_id': user_id}
        if item_type:
            query['item_type'] = item_type
        return list(mongo.db.favorites.find(query))


# 导出所有模型
__all__ = [
    'mongo', 'init_mongo', 'serialize_doc',
    'UserModel', 'CampaignModel',
    'RatingCategoryModel', 'RatingItemModel', 'RatingModel', 'RatingCommentModel', 'CollectionModel',
    'VoiceQuestionModel', 'VoiceAnswerModel',
    'TicketActivityModel', 'TicketModel',
    'DebateModel', 'MessageModel', 'WallPostModel',
    'MuseumEventModel', 'BuildingModel', 'TimePeriodModel', 'RingtoneModel',
    'GradeModel', 'ExamModel', 'VoteOptionModel', 'FavoriteModel'
]