import os

# 创建模板目录
templates_dir = 'templates'
try:
    os.makedirs(templates_dir, exist_ok=True)
    print(f"目录 '{templates_dir}' 创建成功")
except Exception as e:
    print(f"创建目录错误: {e}")

# 创建index.html文件
index_path = os.path.join(templates_dir, 'index.html')
try:
    with open(index_path, 'w', encoding='utf-8') as f:
        f.write("""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <title>题库管理系统</title>
    <style>
        body { font-family: sans-serif; margin: 20px; }
        .flashes { list-style-type: none; padding: 0; }
        .flashes li { margin-bottom: 10px; padding: 10px; border-radius: 4px; }
        .flashes .error { background-color: #f8d7da; color: #721c24; border: 1px solid #f5c6cb; }
        .flashes .success { background-color: #d4edda; color: #155724; border: 1px solid #c3e6cb; }
        .flashes .warning { background-color: #fff3cd; color: #856404; border: 1px solid #ffeeba; }
        table { width: 100%; border-collapse: collapse; margin-top: 20px; }
        th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
        th { background-color: #f2f2f2; }
        .stats { background: #f8f9fa; padding: 15px; border-radius: 4px; margin: 20px 0; }
        .stats h3 { margin-top: 0; }
        .stats ul { list-style-type: none; padding: 0; }
        .stats li { margin: 5px 0; }
        .actions { margin: 20px 0; }
    </style>
</head>
<body>
    <h1>题库管理系统</h1>
    <div class="stats">
        <h3>系统统计</h3>
        <ul>
            <li>题库总数：{{ total_banks }} 个</li>
            <li>题目总数：{{ total_questions }} 道</li>
            <li>试卷总数：{{ total_papers }} 份</li>
        </ul>
    </div>
    <div class="actions">
        <p><a href="{{ url_for('handle_import_excel') }}">导入题库</a></p>
    </div>
    
    {% with messages = get_flashed_messages(with_categories=true) %}
      {% if messages %}
        <ul class=flashes>
        {% for category, message in messages %}
          <li class="{{ category }}">{{ message }}</li>
        {% endfor %}
        </ul>
      {% endif %}
    {% endwith %}

    <h2>题库列表</h2>
    {% if banks %}
    <table>
        <thead>
            <tr>
                <th>题库名称</th>
                <th>题目数量</th>
                <th>题型种类</th>
                <th>操作</th>
            </tr>
        </thead>
        <tbody>
        {% for bank in banks %}
            <tr>
                <td>{{ bank.name }}</td>
                <td>{{ bank.question_count }}</td>
                <td>{{ bank.question_types | join(', ') }}</td>
                <td>
                    <a href="{{ url_for('view_bank', bank_id=bank.id) }}">查看</a>
                </td>
            </tr>
        {% endfor %}
        </tbody>
    </table>
    {% else %}
    <p>暂无题库</p>
    {% endif %}
</body>
</html>""")
    print(f"文件 '{index_path}' 创建成功")
except Exception as e:
    print(f"创建文件错误: {e}")

# 创建import_form.html文件
import_form_path = os.path.join(templates_dir, 'import_form.html')
try:
    with open(import_form_path, 'w', encoding='utf-8') as f:
        f.write("""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <title>导入Excel题库</title>
</head>
<body>
    <h1>导入Excel题库</h1>
    <form method="post" enctype="multipart/form-data">
      <p>
        <label for="excel_file">选择Excel文件 (.xlsx):</label><br>
        <input type="file" id="excel_file" name="excel_file" accept=".xlsx" required>
      </p>
      <p><input type="submit" value="上传并导入"></p>
    </form>
    <p><a href="{{ url_for('index') }}">返回首页</a></p>
</body>
</html>""")
    print(f"文件 '{import_form_path}' 创建成功")
except Exception as e:
    print(f"创建文件错误: {e}")
