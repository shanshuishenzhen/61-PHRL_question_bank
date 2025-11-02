from flask import Flask, request, render_template_string, redirect, url_for, flash, jsonify, send_file, send_from_directory
from sqlalchemy import create_engine, text
from sqlalchemy.orm import sessionmaker, joinedload
import os
from models import Base, Question, Paper, PaperQuestion, QuestionGroup, QuestionBank

app = Flask(__name__)
app.secret_key = 'phrl_question_bank_fixed_secret_key'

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
    db = SessionLocal()
    try:
        return db
    except Exception as e:
        db.close()
        raise

# 简化的主页模板
simple_template = """
<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>题库管理系统 - 简化版</title>
    <style>
        body { font-family: Arial, sans-serif; margin: 20px; }
        .container { max-width: 800px; margin: 0 auto; }
        .header { text-align: center; margin-bottom: 30px; }
        .stats { display: flex; justify-content: space-around; margin: 20px 0; }
        .stat-item { text-align: center; }
        .stat-number { font-size: 2em; font-weight: bold; color: #007bff; }
        table { width: 100%; border-collapse: collapse; margin-top: 20px; }
        th, td { border: 1px solid #ddd; padding: 12px; text-align: left; }
        th { background-color: #f8f9fa; }
    </style>
</head>
<body>
    <div class="container">
        <div class="header">
            <h1>📚 题库管理系统 (简化版)</h1>
            <p>测试版本 - 无CSRF保护</p>
        </div>
        
        <div class="stats">
            <div class="stat-item">
                <div class="stat-number">{{ stats.total_questions }}</div>
                <div>总题目数</div>
            </div>
            <div class="stat-item">
                <div class="stat-number">{{ stats.total_banks }}</div>
                <div>题库数量</div>
            </div>
            <div class="stat-item">
                <div class="stat-number">{{ stats.total_papers }}</div>
                <div>试卷数量</div>
            </div>
        </div>
        
        <h2>题库列表</h2>
        <table>
            <thead>
                <tr>
                    <th>题库名称</th>
                    <th>题目数量</th>
                </tr>
            </thead>
            <tbody>
                {% if banks %}
                    {% for bank in banks %}
                        <tr>
                            <td>{{ bank['name'] }}</td>
                            <td>{{ bank['question_count'] }}</td>
                        </tr>
                    {% endfor %}
                {% else %}
                    <tr>
                        <td colspan="2" style="text-align: center;">暂无题库</td>
                    </tr>
                {% endif %}
            </tbody>
        </table>
    </div>
</body>
</html>
"""

@app.route('/')
def index():
    print("Processing homepage request...")
    db = get_db()
    try:
        # 获取统计信息
        total_questions = db.query(Question).count()
        total_banks = db.query(QuestionBank).count()
        total_papers = db.query(Paper).count()
        
        stats = {
            'total_questions': total_questions,
            'total_banks': total_banks,
            'total_papers': total_papers
        }
        
        # 获取题库列表
        banks_query = db.query(QuestionBank).all()
        banks = []
        for bank in banks_query:
            question_count = db.query(Question).filter(Question.question_bank_id == bank.id).count()
            banks.append({
                'id': bank.id,
                'name': bank.name,
                'question_count': question_count
            })
        
        print(f"Stats: {stats}")
        print(f"Banks count: {len(banks)}")
        
        return render_template_string(simple_template, stats=stats, banks=banks)
        
    except Exception as e:
        print(f"Error in index route: {e}")
        return f"Error: {str(e)}", 500
    finally:
        db.close()

if __name__ == '__main__':
    print("Starting simple Flask app...")
    app.run(host='0.0.0.0', port=5002, debug=True)