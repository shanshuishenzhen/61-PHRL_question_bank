#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
数据库表创建脚本
"""

from sqlalchemy import create_engine
from models import Base

def create_tables():
    """创建数据库表"""
    # 使用SQLite数据库
    engine = create_engine('sqlite:///question_bank.db', echo=True)
    
    # 创建所有表
    Base.metadata.create_all(engine)
    
    print("✅ 数据库表创建成功！")

if __name__ == "__main__":
    create_tables()