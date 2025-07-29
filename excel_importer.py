
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
修正后的Excel导入器 - 严格按照标准模板执行
"""

import pandas as pd
import openpyxl
import os
import datetime
import time
from sqlalchemy.orm import sessionmaker
from sqlalchemy import create_engine, text
from sqlalchemy.exc import OperationalError
from models import Question, QuestionBank

# 从standard_field_config.json加载标准字段映射
import json
with open('standard_field_config.json', 'r', encoding='utf-8') as f:
    config = json.load(f)

# 实际Excel文件的列名映射到标准字段名
ACTUAL_TO_STANDARD_MAPPING = {
    '题库名称': '题库名称\nBank Name',
    '试题ID': 'ID\nID',
    '题型代码': '题型代码\nQuestion Type',
    '题号': '题号\nQuestion Number',
    '试题（题干）': '试题（题干）\nQuestion Stem',
    '试题（选项A）': '试题（选项A）\nOption A',
    '试题（选项B）': '试题（选项B）\nOption B',
    '试题（选项C）': '试题（选项C）\nOption C',
    '试题（选项D）': '试题（选项D）\nOption D',
    '试题（选项E）': '试题（选项E）\nOption E',
    '【图】及位置': '【图】及位置\nImage Location',
    '正确答案': '正确答案\nCorrect Answer',
    '难度代码': '难度代码\nDifficulty Code',
    '一致性代码': '一致性代码\nConsistency Code',
    '解析': '解析\nAnalysis'
}

STANDARD_EXPECTED_COLUMNS = {}
for std_field, db_field in config['standard_fields'].items():
    # 为每个标准字段创建可能的别名列表
    aliases = [std_field]
    # 添加不带\n的版本
    if '\n' in std_field:
        aliases.append(std_field.split('\n')[0])
    # 添加中文版本
    if '（' in std_field:
        aliases.append(std_field.split('（')[0])
    
    # 添加实际使用的列名映射
    if std_field == 'ID\nID':
        aliases.extend(['试题ID'])
    elif std_field == '题库名称\nBank Name':
        aliases.extend(['题库名称'])
    elif std_field == '题型代码\nQuestion Type':
        aliases.extend(['题型代码'])
    elif std_field == '题号\nQuestion Number':
        aliases.extend(['题号'])
    elif std_field == '试题（题干）\nQuestion Stem':
        aliases.extend(['试题（题干）'])
    elif std_field == '试题（选项A）\nOption A':
        aliases.extend(['试题（选项A）'])
    elif std_field == '试题（选项B）\nOption B':
        aliases.extend(['试题（选项B）'])
    elif std_field == '试题（选项C）\nOption C':
        aliases.extend(['试题（选项C）'])
    elif std_field == '试题（选项D）\nOption D':
        aliases.extend(['试题（选项D）'])
    elif std_field == '试题（选项E）\nOption E':
        aliases.extend(['试题（选项E）'])
    elif std_field == '【图】及位置\nImage Location':
        aliases.extend(['【图】及位置'])
    elif std_field == '正确答案\nCorrect Answer':
        aliases.extend(['正确答案'])
    elif std_field == '难度代码\nDifficulty Code':
        aliases.extend(['难度代码'])
    elif std_field == '一致性代码\nConsistency Code':
        aliases.extend(['一致性代码'])
    elif std_field == '解析\nAnalysis':
        aliases.extend(['解析'])
    
    STANDARD_EXPECTED_COLUMNS[std_field] = aliases

# 使用配置文件中的标准代码映射
STANDARD_QUESTION_TYPES = config['question_types']
STANDARD_DIFFICULTY_CODES = config['difficulty_codes']
STANDARD_CONSISTENCY_CODES = config['consistency_codes']

def validate_field_mapping(df, config):
    """验证Excel列名与配置映射是否匹配"""
    missing_mappings = []
    for std_field in config['standard_fields']:
        # 检查标准字段或其别名是否存在于Excel列中
        aliases = STANDARD_EXPECTED_COLUMNS.get(std_field, [std_field])
        found = any(alias in df.columns for alias in aliases)
        if not found:
            missing_mappings.append(std_field)
    return missing_mappings

def import_questions_from_excel_standard(filepath, db_session):
    """严格按照标准模板导入题目"""
    
    # 加载配置文件
    with open('standard_field_config.json', 'r', encoding='utf-8') as f:
        config = json.load(f)
    try:
        # 首先检查文件是否存在
        if not os.path.exists(filepath):
            return [], [{"type": "file", "message": f"文件未找到: {filepath}"}]
        
        # 检查文件扩展名
        if not filepath.lower().endswith(('.xlsx', '.xls')):
            return [], [{"type": "file", "message": "文件格式不支持，请使用.xlsx或.xls格式的Excel文件"}]
        
        # 使用pandas读取Excel文件，指定engine参数
        try:
            # 尝试使用openpyxl引擎读取xlsx文件
            if filepath.lower().endswith('.xlsx'):
                df = pd.read_excel(filepath, engine='openpyxl', header=0)
            else:
                # 对于xls文件使用xlrd引擎
                df = pd.read_excel(filepath, engine='xlrd', header=0)
            
            # 跳过英文表头行（如果第一行是英文表头）
            if len(df) > 0 and str(df.iloc[0, 0]).strip() in ['Bank Name', 'Question ID']:
                df = df.iloc[1:].reset_index(drop=True)
            
            # 填充空值
            df = df.fillna('')
            
            # 将实际列名映射到标准列名
            df = df.rename(columns=ACTUAL_TO_STANDARD_MAPPING)
            
        except Exception as e:
            return [], [{"type": "file", "message": f"读取Excel文件失败: {e}"}]
        
        # 检查数据是否为空
        if df.empty:
            return [], [{"type": "file", "message": "Excel文件中没有数据"}]
        
        print(f"使用标准模板读取Excel: 数据行数={len(df)}")
        
    except FileNotFoundError:
        return [], [{"type": "file", "message": f"文件未找到: {filepath}"}]
    except Exception as e:
        return [], [{"type": "file", "message": f"读取Excel文件错误: {e}"}]

    # 验证必需的标准列是否存在（映射后）
    required_standard_columns = [
        'ID\nID', '题库名称\nBank Name', '题型代码\nQuestion Type', 
        '试题（题干）\nQuestion Stem', '正确答案\nCorrect Answer', 
        '难度代码\nDifficulty Code'
    ]
    missing_columns = [col for col in required_standard_columns if col not in df.columns]
    if missing_columns:
        return [], [{
            "type": "validation",
            "message": f"Excel文件缺少必需列: {', '.join([col.split('\n')[0] for col in missing_columns])}"
        }]
    
    # 验证通过，开始处理数据

    questions_to_add = []
    detailed_errors = []
    bank_cache = {}  # 题库名称到ID的缓存

    # 查询数据库已存在ID
    try:
        db_existing_ids = set([row[0] for row in db_session.execute(text('SELECT id FROM questions')).fetchall()])
    except Exception:
        db_existing_ids = set()

    # 查询数据库已存在的试题ID（用于防重检查）
    try:
        existing_question_ids = set([row[0] for row in db_session.execute(text('SELECT id FROM questions')).fetchall()])
    except Exception:
        existing_question_ids = set()

    # 统计重复试题数量
    duplicate_count = 0

    # 自动同步题库表
    all_bank_names = set(str(row.get('题库名称\nBank Name', '')).strip() for index, row in df.iterrows() 
                        if str(row.get('题库名称\nBank Name', '')).strip() and str(row.get('题库名称\nBank Name', '')).strip() != '题库名称')
    if all_bank_names:
        try:
            existing_banks = db_session.query(QuestionBank).filter(QuestionBank.name.in_(all_bank_names)).all()
            existing_bank_names = {b.name for b in existing_banks}
            bank_cache = {b.name: b.id for b in existing_banks}

            for bank_name in all_bank_names:
                if bank_name and bank_name not in existing_bank_names:
                    new_bank = QuestionBank(name=bank_name)
                    db_session.add(new_bank)
                    db_session.flush()  # 刷新以获取ID
                    bank_cache[bank_name] = new_bank.id
                    existing_bank_names.add(bank_name)
            db_session.commit()
        except Exception as e:
            db_session.rollback()
            detailed_errors.append({"type": "db_sync", "message": f"同步题库表失败: {e}"})

    for index, row in df.iterrows():
        try:
            row_num = int(str(index)) + 3  # 双重转换确保类型安全
        except (ValueError, TypeError):
            row_num = 0  # 如果转换失败使用默认值
        try:
            # 基本字段验证
            question_id_str = str(row.get('ID\nID', '')).strip()
            bank_name = str(row.get('题库名称\nBank Name', '')).strip()

            if not question_id_str or not bank_name:
                detailed_errors.append({
                    "row": row_num,
                    "试题ID": question_id_str,
                    "type": "validation",
                    "message": "试题ID和题库名称不能为空"
                })
                continue
            
            # 从缓存获取 bank_id
            bank_id = bank_cache.get(bank_name)
            if not bank_id:
                detailed_errors.append({
                    "row": row_num,
                    "试题ID": question_id_str,
                    "type": "validation",
                    "message": f"无法找到或创建题库 '{bank_name}'"
                })
                continue
            
            # 验证题型代码（支持两种格式：'B' 或 'B（单选题）'）
            question_type_raw = str(row.get('题型代码\nQuestion Type', '')).strip()
            question_type = None
            
            # 首先尝试直接匹配完整格式
            if question_type_raw in STANDARD_QUESTION_TYPES.values():
                question_type = question_type_raw
            # 然后尝试匹配简单代码格式
            elif question_type_raw in STANDARD_QUESTION_TYPES:
                question_type = STANDARD_QUESTION_TYPES[question_type_raw]
            # 最后尝试提取括号前的代码进行匹配
            else:
                clean_code = question_type_raw.split('（')[0].strip()
                if clean_code in STANDARD_QUESTION_TYPES:
                    question_type = STANDARD_QUESTION_TYPES[clean_code]
            
            if not question_type:
                detailed_errors.append({
                    "row": row_num,
                    "试题ID": question_id_str,
                    "type": "validation",
                    "message": f"无效的题型代码 '{question_type_raw}'，应为: B（单选题）、G（多选题）、C（判断题）、T（填空题）、D（简答题）、U（计算题）、W（论述题）、E（案例分析题）、F（综合题）"
                })
                continue

            # 验证难度代码（支持两种格式：'1' 或 '1（很简单）'）
            difficulty_code_raw = str(row.get('难度代码\nDifficulty Code', '')).strip()
            difficulty_code = None
            
            # 首先尝试直接匹配完整格式
            if difficulty_code_raw in STANDARD_DIFFICULTY_CODES.values():
                difficulty_code = difficulty_code_raw
            # 然后尝试匹配简单代码格式
            elif difficulty_code_raw in STANDARD_DIFFICULTY_CODES:
                difficulty_code = STANDARD_DIFFICULTY_CODES[difficulty_code_raw]
            # 最后尝试提取括号前的代码进行匹配
            else:
                clean_code = difficulty_code_raw.split('（')[0].strip()
                if clean_code in STANDARD_DIFFICULTY_CODES:
                    difficulty_code = STANDARD_DIFFICULTY_CODES[clean_code]
            
            if not difficulty_code:
                detailed_errors.append({
                    "row": row_num,
                    "试题ID": question_id_str,
                    "type": "validation",
                    "message": f"无效的难度代码 '{difficulty_code_raw}'，应为: 1（很简单）、2（简单）、3（中等）、4（困难）、5（很难）"
                })
                continue

            # 验证一致性代码（支持两种格式：'1' 或 '1（很低）'，允许为空）
            consistency_code_raw = str(row.get('一致性代码\nConsistency Code', '')).strip()
            consistency_code = consistency_code_raw  # 默认保持原值
            
            # 如果不为空，则进行验证和转换
            if consistency_code_raw:
                # 首先尝试直接匹配完整格式
                if consistency_code_raw in STANDARD_CONSISTENCY_CODES.values():
                    consistency_code = consistency_code_raw
                # 然后尝试匹配简单代码格式
                elif consistency_code_raw in STANDARD_CONSISTENCY_CODES:
                    consistency_code = STANDARD_CONSISTENCY_CODES[consistency_code_raw]
                # 最后尝试提取括号前的代码进行匹配
                else:
                    clean_code = consistency_code_raw.split('（')[0].strip()
                    if clean_code in STANDARD_CONSISTENCY_CODES:
                        consistency_code = STANDARD_CONSISTENCY_CODES[clean_code]

            # 检查试题ID是否重复
            if question_id_str in existing_question_ids:
                duplicate_count += 1
                detailed_errors.append({
                    "row": row_num,
                    "试题ID": question_id_str,
                    "type": "duplicate",
                    "message": f"检测到重复试题ID，已跳过导入（试题ID: {question_id_str}）"
                })
                continue
            
            # 将当前试题ID添加到已存在集合中
            existing_question_ids.add(question_id_str)

            # 创建问题数据（使用Question模型的实际字段名）
            question_data = {
                'id': question_id_str,
                'question_bank_id': bank_id,
                'question_type_code': question_type,
                'question_number': str(row.get('题号\nQuestion Number', '')).strip(),
                'question_stem': str(row.get('试题（题干）\nQuestion Stem', '')).strip(),
                'option_a': str(row.get('试题（选项A）\nOption A', '')).strip(),
                'option_b': str(row.get('试题（选项B）\nOption B', '')).strip(),
                'option_c': str(row.get('试题（选项C）\nOption C', '')).strip(),
                'option_d': str(row.get('试题（选项D）\nOption D', '')).strip(),
                'option_e': str(row.get('试题（选项E）\nOption E', '')).strip(),
                'image_location': str(row.get('【图】及位置\nImage Location', '')).strip(),
                'correct_answer': str(row.get('正确答案\nCorrect Answer', '')).strip(),
                'difficulty_code': difficulty_code,
                'consistency_code': consistency_code,
                'analysis': str(row.get('解析\nAnalysis', '')).strip(),
            }

            # 必填字段验证
            if not question_data['question_stem']:
                detailed_errors.append({
                    "row": row_num,
                    "试题ID": question_id_str,
                    "type": "validation",
                    "message": "试题（题干）不能为空"
                })
                continue
                
            if not question_data['correct_answer']:
                detailed_errors.append({
                    "row": row_num,
                    "试题ID": question_id_str,
                    "type": "validation",
                    "message": "正确答案不能为空"
                })
                continue

            questions_to_add.append(question_data)
            print(f"标准导入ID: {question_id_str}")

        except Exception as e:
            detailed_errors.append({
                "row": row_num,
                "试题ID": str(row.get('ID\nID', '')).strip(),
                "type": "processing",
                "message": f"处理行数据时出错: {e}"
            })

    # 批量插入数据库
    if questions_to_add:
        try:
            for question_data in questions_to_add:
                question = Question(**question_data)
                db_session.add(question)
            db_session.commit()
            # 导入完成
        except Exception as e:
            db_session.rollback()
            detailed_errors.append({"type": "db_insert", "message": f"批量插入失败: {e}"})
            return [], detailed_errors
    
    # 添加重复试题统计信息到结果中
    if duplicate_count > 0:
        detailed_errors.insert(0, {
            "type": "info", 
            "message": f"共跳过 {duplicate_count} 道重复试题（基于试题ID判断）"
        })

    return questions_to_add, detailed_errors

def export_error_report(errors, original_filename):
    """
    导出错误报告到Excel文件
    
    Args:
        errors: 错误列表
        original_filename: 原始文件名
    
    Returns:
        str: 错误报告文件路径
    """
    import os
    from datetime import datetime
    
    # 生成错误报告文件名
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base_name = os.path.splitext(original_filename)[0]
    error_filename = f"error_report_{base_name}_{timestamp}.txt"
    error_filepath = os.path.join('error_reports', error_filename)
    
    # 确保error_reports目录存在
    os.makedirs('error_reports', exist_ok=True)
    
    # 写入错误报告
    with open(error_filepath, 'w', encoding='utf-8') as f:
        f.write(f"错误报告 - {original_filename}\n")
        f.write(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
        f.write("=" * 50 + "\n\n")
        
        for i, error in enumerate(errors, 1):
            f.write(f"错误 {i}:\n")
            if isinstance(error, dict):
                if 'row' in error:
                    f.write(f"  行号: {error['row']}\n")
                if '试题ID' in error:
                    f.write(f"  题目ID: {error['试题ID']}\n")
                if 'type' in error:
                    f.write(f"  错误类型: {error['type']}\n")
                if 'message' in error:
                    f.write(f"  错误信息: {error['message']}\n")
            else:
                f.write(f"  错误信息: {str(error)}\n")
            f.write("\n")
    
    return error_filepath
