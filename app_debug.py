#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
调试版本的Flask应用，用于诊断主页问题
"""

from flask import Flask, request, render_template_string, redirect, url_for, flash, jsonify, send_file, send_from_directory
from sqlalchemy import create_engine, text
from sqlalchemy.orm import sessionmaker, joinedload
from werkzeug.utils import secure_filename
from flask_wtf.csrf import CSRFProtect
import os
import pandas as pd
from io import BytesIO
import sqlite3
import mimetypes
import re
import time
from models import Base, Question, Paper, PaperQuestion, QuestionGroup, QuestionBank
from excel_importer import import_questions_from_excel, REQUIRED_FIELDS as EXPECTED_COLUMNS
from excel_exporter import export_db_questions_to_excel
from paper_generator import PaperGenerator
import datetime
import json
from openpyxl import Workbook
from docx import Document
from json_importer import import_questions_from_json

# 创建Flask应用
app = Flask(__name__)
app.secret_key = 'phrl_question_bank_fixed_secret_key'

# 暂时禁用CSRF保护来测试
# csrf = CSRFProtect(app)
app.config['UPLOAD_FOLDER'] = 'uploads'
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# 数据库配置
DATABASE_URL = os.environ.get('DATABASE_URL', 'sqlite:///local_dev.db')

try:
    engine = create_engine(DATABASE_URL)
    with engine.connect() as connection:
        print("Database connection successful")
    Base.metadata.create_all(engine)
    SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
except Exception as e:
    print(f"Database connection failed: {e}")
    raise

def get_db():
    """获取数据库会话"""
    return SessionLocal()

def close_db(db):
    """关闭数据库会话"""
    if db:
        try:
            db.close()
        except:
            pass

# 简化的主页模板
simple_index_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>题库管理系统</title>
    <style>
        body { 
            font-family: 'Microsoft YaHei', sans-serif; 
            margin: 20px; 
            background-color: #f5f5f5;
        }
        .container {
            max-width: 1200px;
            margin: 0 auto;
            background: white;
            padding: 20px;
            border-radius: 8px;
            box-shadow: 0 2px 10px rgba(0,0,0,0.1);
        }
        .header {
            text-align: center;
            margin-bottom: 30px;
            padding-bottom: 20px;
            border-bottom: 2px solid #007bff;
        }
        .stats {
            display: flex;
            justify-content: space-around;
            margin: 20px 0;
            padding: 20px;
            background: #f8f9fa;
            border-radius: 8px;
        }
        .stat-item {
            text-align: center;
        }
        .stat-number {
            font-size: 2em;
            font-weight: bold;
            color: #007bff;
        }
        .stat-label {
            color: #6c757d;
            margin-top: 5px;
        }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📚 题库管理系统</h1>
            <p>专业的题库导入和管理平台</p>
        </div>
        
        <div class="stats">
            <div class="stat-item">
                <div class="stat-number">{{ total_questions }}</div>
                <div class="stat-label">总题目数</div>
            </div>
            <div class="stat-item">
                <div class="stat-number">{{ total_papers }}</div>
                <div class="stat-label">总试卷数</div>
            </div>
            <div class="stat-item">
                <div class="stat-number">{{ total_banks }}</div>
                <div class="stat-label">总题库数</div>
            </div>
        </div>
        
        <div style="margin-top: 30px;">
            <h3>题库列表</h3>
            {% if banks %}
                <ul>
                    {% for bank in banks %}
                        <li>{{ bank['name'] }} ({{ bank['question_count'] }}题)</li>
                    {% endfor %}
                </ul>
            {% else %}
                <p>暂无题库</p>
            {% endif %}
        </div>
        
        <div style="margin-top: 30px; text-align: center;">
            <p>调试模式 - 简化版主页</p>
            <p>当前时间: {{ current_time }}</p>
        </div>
    </div>
</body>
</html>
"""

@app.route('/', methods=['GET'])
def index():
    """简化的主页，用于调试"""
    print(f"[DEBUG] 收到主页请求: {request.method} {request.path}")
    
    db = None
    try:
        print("[DEBUG] 开始获取数据库连接...")
        db = get_db()
        print("[DEBUG] 数据库连接成功")
        
        # 获取基本统计信息
        print("[DEBUG] 开始查询统计信息...")
        total_questions = db.query(Question).count()
        print(f"[DEBUG] 题目总数: {total_questions}")
        
        total_papers = db.query(Paper).count()
        print(f"[DEBUG] 试卷总数: {total_papers}")
        
        total_banks = db.query(QuestionBank).count()
        print(f"[DEBUG] 题库总数: {total_banks}")
        
        # 获取题库列表
        print("[DEBUG] 开始查询题库列表...")
        banks = []
        for bank in db.query(QuestionBank).order_by(QuestionBank.题库名称).limit(10).all():  # 限制只查询前10个
            question_count = db.query(Question).filter(Question.question_bank_id == bank.id).count()
            banks.append({
                'id': bank.id,
                'name': bank.题库名称,
                'question_count': question_count
            })
        print(f"[DEBUG] 题库列表查询完成，共{len(banks)}个题库")
        
        print("[DEBUG] 开始渲染模板...")
        result = render_template_string(
            simple_index_template, 
            total_questions=total_questions,
            total_papers=total_papers,
            total_banks=total_banks,
            banks=banks,
            current_time=datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        )
        print(f"[DEBUG] 模板渲染完成，内容长度: {len(result)}")
        
        return result
        
    except Exception as e:
        print(f"[ERROR] 主页处理出错: {e}")
        import traceback
        traceback.print_exc()
        
        # 返回错误页面
        error_template = """
        <!DOCTYPE html>
        <html>
        <head><title>错误</title></head>
        <body>
            <h1>页面加载出错</h1>
            <p>错误信息: {{ error }}</p>
            <p>请检查服务器日志获取详细信息</p>
        </body>
        </html>
        """
        return render_template_string(error_template, error=str(e)), 500
        
    finally:
        print("[DEBUG] 关闭数据库连接...")
        close_db(db)
        print("[DEBUG] 主页请求处理完成")

@app.route('/health')
def health_check():
    """健康检查端点"""
    return {"status": "ok", "timestamp": datetime.datetime.now().isoformat()}

if __name__ == '__main__':
    print("🚀 启动调试版Flask应用...")
    app.run(debug=True, host='0.0.0.0', port=5001)  # 使用不同端口避免冲突