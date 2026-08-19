"""
routes包
初始化文件
"""
from .voices import voices_bp
from .rating import rating_bp

__all__ = ['voices_bp', 'rating_bp']