#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
查重服务模块 - PHRL题库系统集成

功能：
- 封装查重功能，适配PHRL题库系统
- 提供Web API接口
- 支持异步处理和进度跟踪
- 与现有Excel导入导出功能集成

作者：PHRL题库系统开发团队
版本：1.0.0
更新时间：2024年
"""

import os
import sys
import uuid
import json
import time
import threading
from datetime import datetime
from typing import Dict, Any, Optional, List, Callable
from pathlib import Path
import tempfile
import shutil

# 导入查重核心算法
from duplicate_checker import DuplicateChecker, TableMatcher, DEFAULT_CONFIG

# 导入PHRL系统模块
from excel_exporter import export_db_questions_to_excel
from models import Question, QuestionBank
from sqlalchemy.orm import sessionmaker
from sqlalchemy import create_engine


class DuplicateService:
    """查重服务类 - 适配PHRL题库系统"""
    
    def __init__(self, upload_dir: str = "uploads", db_session=None):
        """
        初始化查重服务
        
        Args:
            upload_dir: 文件上传目录
            db_session: 数据库会话
        """
        self.upload_dir = Path(upload_dir)
        self.upload_dir.mkdir(exist_ok=True)
        self.db_session = db_session
        
        # 任务状态管理
        self.tasks = {}  # 存储任务状态
        self.task_lock = threading.Lock()
        
        # PHRL系统列名配置 - 与现有模板完全兼容
        self.phrl_config = {
            'type_col': '题型代码',
            'stem_col': '试题（题干）',
            'option_cols': [
                '试题（选项A）', '试题（选项B）', '试题（选项C）', 
                '试题（选项D）', '试题（选项E）'
            ],
            'answer_col': '正确答案',
            'bank_name_col': '题库名称',
            'id_col': 'ID',
            'seq_col': '序号',
            'assessment_col': '认定点代码',
            'number_col': '题号',
            'image_col': '图片位置',
            'difficulty_col': '难度代码',
            'consistency_col': '一致性代码',
            'analysis_col': '解析'
        }
    
    def create_task(self, task_type: str, **kwargs) -> str:
        """
        创建新的查重任务
        
        Args:
            task_type: 任务类型 ('single_check', 'table_compare', 'bank_check')
            **kwargs: 任务参数
            
        Returns:
            str: 任务ID
        """
        task_id = str(uuid.uuid4())
        
        with self.task_lock:
            self.tasks[task_id] = {
                'id': task_id,
                'type': task_type,
                'status': 'created',
                'progress': 0,
                'message': '任务已创建',
                'created_at': datetime.now(),
                'updated_at': datetime.now(),
                'result': None,
                'error': None,
                'params': kwargs
            }
        
        return task_id
    
    def update_task_status(self, task_id: str, status: str, progress: int = None, 
                          message: str = None, result: Any = None, error: str = None):
        """更新任务状态"""
        with self.task_lock:
            if task_id in self.tasks:
                task = self.tasks[task_id]
                task['status'] = status
                task['updated_at'] = datetime.now()
                
                if progress is not None:
                    task['progress'] = progress
                if message is not None:
                    task['message'] = message
                if result is not None:
                    task['result'] = result
                if error is not None:
                    task['error'] = error
    
    def get_task_status(self, task_id: str) -> Optional[Dict[str, Any]]:
        """获取任务状态"""
        with self.task_lock:
            return self.tasks.get(task_id, None)
    
    def get_progress(self, task_id: str) -> Dict[str, Any]:
        """获取任务进度"""
        task = self.get_task_status(task_id)
        if not task:
            return {'success': False, 'message': '任务不存在'}
        
        return {
            'success': True,
            'status': task['status'],
            'progress': task['progress'],
            'message': task['message'],
            'logs': task.get('logs', []),
            'error': task.get('error')
        }
    
    def get_result_file(self, task_id: str) -> Optional[str]:
        """获取结果文件路径"""
        task = self.get_task_status(task_id)
        if not task or task['status'] != 'completed':
            return None
        
        result = task.get('result')
        if result and isinstance(result, dict):
            # 尝试多个可能的键名
            return result.get('output_file') or result.get('output_path')
        
        return None
    
    def stop_task(self, task_id: str) -> Dict[str, Any]:
        """停止查重任务"""
        task = self.get_task_status(task_id)
        if not task:
            return {'success': False, 'message': '任务不存在'}
        
        if task['status'] in ['completed', 'failed', 'stopped']:
            return {'success': False, 'message': '任务已结束，无法停止'}
        
        # 更新任务状态为停止
        with self.task_lock:
            task['status'] = 'stopped'
            task['message'] = '任务已被用户停止'
            task['progress'] = task.get('progress', 0)  # 保持当前进度
        
        return {'success': True, 'message': '任务已停止'}
    
    def cleanup_old_tasks(self, max_age_hours: int = 24):
        """清理旧任务"""
        cutoff_time = datetime.now().timestamp() - (max_age_hours * 3600)
        
        with self.task_lock:
            to_remove = []
            for task_id, task in self.tasks.items():
                if task['created_at'].timestamp() < cutoff_time:
                    to_remove.append(task_id)
            
            for task_id in to_remove:
                del self.tasks[task_id]
    
    def check_single_file(self, file_path: str, threshold: int = 75, 
                         mode: str = 'smart_match', task_id: str = None) -> Dict[str, Any]:
        """
        单文件查重检测
        
        Args:
            file_path: Excel文件路径
            threshold: 相似度阈值 (0-100)
            mode: 检测模式 ('full', 'question_only', 'options_only', 'smart_match')
            task_id: 任务ID
            
        Returns:
            Dict: 查重结果
        """
        def progress_callback(current, total, message):
            if task_id:
                # 检查任务是否被停止
                task = self.get_task_status(task_id)
                if task and task['status'] == 'stopped':
                    raise InterruptedError("任务已被用户停止")
                
                progress = int((current / total) * 100) if total > 0 else 0
                self.update_task_status(task_id, 'running', progress, message)
        
        try:
            # 更新任务状态
            if task_id:
                self.update_task_status(task_id, 'running', 0, '开始加载数据...')
            
            # 配置查重器
            config = {
                **self.phrl_config,
                'threshold': threshold,
                'mode': mode
            }
            
            checker = DuplicateChecker(config)
            
            # 加载数据
            if not checker.load_data(file_path):
                error_msg = "数据加载失败，请检查文件格式"
                if task_id:
                    self.update_task_status(task_id, 'failed', 100, error_msg, error=error_msg)
                return {'success': False, 'error': error_msg}
            
            # 执行查重
            if task_id:
                self.update_task_status(task_id, 'running', 10, '开始查重检测...')
            
            if not checker.find_duplicates(progress_callback):
                error_msg = "查重检测失败"
                if task_id:
                    self.update_task_status(task_id, 'failed', 100, error_msg, error=error_msg)
                return {'success': False, 'error': error_msg}
            
            # 生成输出文件名
            output_path = self._generate_output_path(file_path, f"_查重结果_{threshold}%")
            
            # 保存结果
            if task_id:
                self.update_task_status(task_id, 'running', 90, '保存查重结果...')
            
            if not checker.save_results(output_path):
                error_msg = "结果保存失败"
                if task_id:
                    self.update_task_status(task_id, 'failed', 100, error_msg, error=error_msg)
                return {'success': False, 'error': error_msg}
            
            # 获取统计信息
            summary = checker.get_summary()
            
            result = {
                'success': True,
                'output_path': output_path,
                'summary': summary,
                'threshold': threshold,
                'mode': mode
            }
            
            if task_id:
                self.update_task_status(task_id, 'completed', 100, '查重完成', result)
            
            return result
            
        except InterruptedError as e:
            # 任务被用户停止
            if task_id:
                self.update_task_status(task_id, 'stopped', None, str(e))
            return {'success': False, 'error': str(e), 'stopped': True}
        except Exception as e:
            error_msg = f"查重过程出错: {str(e)}"
            if task_id:
                self.update_task_status(task_id, 'failed', 100, error_msg, error=error_msg)
            return {'success': False, 'error': error_msg}
    
    def compare_tables(self, table_a_path: str, table_b_path: str, 
                      threshold: int = 75, task_id: str = None) -> Dict[str, Any]:
        """
        双表格比较
        
        Args:
            table_a_path: 表格A路径
            table_b_path: 表格B路径
            threshold: 相似度阈值
            task_id: 任务ID
            
        Returns:
            Dict: 比较结果
        """
        def progress_callback(current, total, message):
            if task_id:
                # 检查任务是否被停止
                task = self.get_task_status(task_id)
                if task and task['status'] == 'stopped':
                    raise InterruptedError("任务已被用户停止")
                
                progress = int((current / total) * 100) if total > 0 else 0
                self.update_task_status(task_id, 'running', progress, message)
        
        try:
            if task_id:
                self.update_task_status(task_id, 'running', 0, '开始加载表格数据...')
            
            # 配置比较器
            config = {
                **self.phrl_config,
                'threshold': threshold
            }
            
            matcher = TableMatcher(config)
            
            # 加载表格
            if not matcher.load_tables(table_a_path, table_b_path):
                error_msg = "表格数据加载失败"
                if task_id:
                    self.update_task_status(task_id, 'failed', 100, error_msg, error=error_msg)
                return {'success': False, 'error': error_msg}
            
            # 执行比较
            if task_id:
                self.update_task_status(task_id, 'running', 10, '开始表格比较...')
            
            if not matcher.find_matches(progress_callback):
                error_msg = "表格比较失败"
                if task_id:
                    self.update_task_status(task_id, 'failed', 100, error_msg, error=error_msg)
                return {'success': False, 'error': error_msg}
            
            # 生成输出文件名
            output_path = self._generate_output_path(table_a_path, f"_比较结果_{threshold}%")
            
            # 保存结果
            if task_id:
                self.update_task_status(task_id, 'running', 90, '保存比较结果...')
            
            if not matcher.save_results(output_path):
                error_msg = "结果保存失败"
                if task_id:
                    self.update_task_status(task_id, 'failed', 100, error_msg, error=error_msg)
                return {'success': False, 'error': error_msg}
            
            # 获取统计信息
            summary = matcher.get_summary()
            
            result = {
                'success': True,
                'output_path': output_path,
                'summary': summary,
                'threshold': threshold
            }
            
            if task_id:
                self.update_task_status(task_id, 'completed', 100, '比较完成', result)
            
            return result
            
        except InterruptedError as e:
            # 任务被用户停止
            if task_id:
                self.update_task_status(task_id, 'stopped', None, str(e))
            return {'success': False, 'error': str(e), 'stopped': True}
        except Exception as e:
            error_msg = f"表格比较过程出错: {str(e)}"
            if task_id:
                self.update_task_status(task_id, 'failed', 100, error_msg, error=error_msg)
            return {'success': False, 'error': error_msg}
    
    def check_question_bank(self, bank_id: str, threshold: int = 75, 
                           mode: str = 'smart_match', task_id: str = None) -> Dict[str, Any]:
        """
        检查数据库中的题库
        
        Args:
            bank_id: 题库ID
            threshold: 相似度阈值
            mode: 检测模式
            task_id: 任务ID
            
        Returns:
            Dict: 查重结果
        """
        try:
            if task_id:
                self.update_task_status(task_id, 'running', 0, '导出题库数据...')
            
            # 导出题库到临时Excel文件
            temp_file = self._export_bank_to_temp_file(bank_id)
            if not temp_file:
                error_msg = "题库导出失败"
                if task_id:
                    self.update_task_status(task_id, 'failed', 100, error_msg, error=error_msg)
                return {'success': False, 'error': error_msg}
            
            try:
                # 执行查重
                result = self.check_single_file(temp_file, threshold, mode, task_id)
                
                # 如果成功，将结果文件移动到正确位置
                if result['success']:
                    bank_name = self._get_bank_name(bank_id)
                    final_output = self._generate_output_path(
                        f"{bank_name}_题库", f"_查重结果_{threshold}%"
                    )
                    
                    if os.path.exists(result['output_path']):
                        shutil.move(result['output_path'], final_output)
                        result['output_path'] = final_output
                
                return result
                
            finally:
                # 清理临时文件
                if os.path.exists(temp_file):
                    os.unlink(temp_file)
                    
        except InterruptedError as e:
            # 任务被用户停止
            if task_id:
                self.update_task_status(task_id, 'stopped', None, str(e))
            return {'success': False, 'error': str(e), 'stopped': True}
        except Exception as e:
            error_msg = f"题库查重过程出错: {str(e)}"
            if task_id:
                self.update_task_status(task_id, 'failed', 100, error_msg, error=error_msg)
            return {'success': False, 'error': error_msg}
    
    def _export_bank_to_temp_file(self, bank_id: str) -> Optional[str]:
        """导出题库到临时文件"""
        if not self.db_session:
            return None
        
        try:
            # 获取题库信息
            bank = self.db_session.query(QuestionBank).filter_by(id=bank_id).first()
            if not bank:
                return None
            
            # 创建临时文件
            temp_fd, temp_path = tempfile.mkstemp(suffix='.xlsx', prefix='bank_export_')
            os.close(temp_fd)
            
            # 导出题库数据
            export_db_questions_to_excel(self.db_session, temp_path, bank.name)
            
            return temp_path
            
        except Exception as e:
            print(f"导出题库失败: {e}")
            return None
    
    def _get_bank_name(self, bank_id: str) -> str:
        """获取题库名称"""
        if not self.db_session:
            return f"题库_{bank_id}"
        
        try:
            bank = self.db_session.query(QuestionBank).filter_by(id=bank_id).first()
            return bank.name if bank else f"题库_{bank_id}"
        except:
            return f"题库_{bank_id}"
    
    def _generate_output_path(self, input_path: str, suffix: str) -> str:
        """生成输出文件路径"""
        input_path = Path(input_path)
        stem = input_path.stem
        ext = input_path.suffix
        
        output_name = f"{stem}{suffix}{ext}"
        return str(self.upload_dir / output_name)
    
    def start_duplicate_check(self, file_path: str, check_mode: str = 'single', 
                             detection_mode: str = 'smart', stem_threshold: float = 0.8, 
                             options_threshold: float = 0.8) -> str:
        """
        启动单文件查重任务
        
        Args:
            file_path: 文件路径
            check_mode: 检查模式 (single/double)
            detection_mode: 检测模式
            stem_threshold: 题干阈值
            options_threshold: 选项阈值
            
        Returns:
            str: 任务ID
        """
        # 转换阈值为百分比
        threshold = int(stem_threshold * 100)
        
        return self.run_async_task(
            'single_check',
            file_path=file_path,
            threshold=threshold,
            mode=detection_mode
        )
    
    def start_table_compare(self, file_path_a: str, file_path_b: str, 
                           detection_mode: str = 'smart', stem_threshold: float = 0.8, 
                           options_threshold: float = 0.8) -> str:
        """
        启动AB表对比任务
        
        Args:
            file_path_a: A表文件路径
            file_path_b: B表文件路径
            detection_mode: 检测模式
            stem_threshold: 题干阈值
            options_threshold: 选项阈值
            
        Returns:
            str: 任务ID
        """
        # 转换阈值为百分比
        threshold = int(stem_threshold * 100)
        
        return self.run_async_task(
            'table_compare',
            table_a_path=file_path_a,
            table_b_path=file_path_b,
            threshold=threshold
        )
    
    def start_bank_check(self, bank_id: str, detection_mode: str = 'smart', 
                        stem_threshold: float = 0.8, options_threshold: float = 0.8) -> str:
        """
        启动题库查重任务
        
        Args:
            bank_id: 题库ID
            detection_mode: 检测模式
            stem_threshold: 题干阈值
            options_threshold: 选项阈值
            
        Returns:
            str: 任务ID
        """
        # 转换阈值为百分比
        threshold = int(stem_threshold * 100)
        
        return self.run_async_task(
            'bank_check',
            bank_id=bank_id,
            threshold=threshold,
            mode=detection_mode
        )

    def run_async_task(self, task_type: str, **kwargs) -> str:
        """
        异步执行查重任务
        
        Args:
            task_type: 任务类型
            **kwargs: 任务参数
            
        Returns:
            str: 任务ID
        """
        task_id = self.create_task(task_type, **kwargs)
        
        def run_task():
            try:
                if task_type == 'single_check':
                    self.check_single_file(task_id=task_id, **kwargs)
                elif task_type == 'table_compare':
                    self.compare_tables(task_id=task_id, **kwargs)
                elif task_type == 'bank_check':
                    self.check_question_bank(task_id=task_id, **kwargs)
                else:
                    self.update_task_status(task_id, 'failed', 100, 
                                          f'未知任务类型: {task_type}', 
                                          error=f'未知任务类型: {task_type}')
            except Exception as e:
                self.update_task_status(task_id, 'failed', 100, 
                                      f'任务执行失败: {str(e)}', 
                                      error=str(e))
        
        # 启动后台线程
        thread = threading.Thread(target=run_task)
        thread.daemon = True
        thread.start()
        
        return task_id
    
    def get_available_modes(self) -> List[Dict[str, str]]:
        """获取可用的检测模式"""
        return [
            {'value': 'smart_match', 'label': '智能匹配（推荐）', 'description': '综合题干和选项，智能调整阈值'},
            {'value': 'full', 'label': '完整匹配', 'description': '题干和选项都必须达到阈值'},
            {'value': 'question_only', 'label': '仅题干', 'description': '只检测题干相似度'},
            {'value': 'options_only', 'label': '仅选项', 'description': '只检测选项相似度'}
        ]
    
    def validate_file(self, file_path: str) -> Dict[str, Any]:
        """
        验证上传的文件
        
        Args:
            file_path: 文件路径
            
        Returns:
            Dict: 验证结果
        """
        try:
            # 检查文件是否存在
            if not os.path.exists(file_path):
                return {'valid': False, 'error': '文件不存在'}
            
            # 检查文件大小
            file_size = os.path.getsize(file_path)
            if file_size > 50 * 1024 * 1024:  # 50MB
                return {'valid': False, 'error': '文件大小超过50MB限制'}
            
            # 检查文件格式
            if not file_path.lower().endswith(('.xlsx', '.xls')):
                return {'valid': False, 'error': '文件格式不支持，请使用Excel格式'}
            
            # 尝试读取文件
            import pandas as pd
            try:
                df = pd.read_excel(file_path, nrows=5)  # 只读取前5行进行验证
                
                # 检查必需列
                required_cols = [self.phrl_config['stem_col']]
                missing_cols = []
                
                for col in required_cols:
                    if col not in df.columns:
                        missing_cols.append(col)
                
                if missing_cols:
                    return {
                        'valid': False, 
                        'error': f'缺少必需列: {", ".join(missing_cols)}'
                    }
                
                return {
                    'valid': True, 
                    'rows': len(df),
                    'columns': list(df.columns)
                }
                
            except Exception as e:
                return {'valid': False, 'error': f'文件读取失败: {str(e)}'}
                
        except Exception as e:
            return {'valid': False, 'error': f'文件验证失败: {str(e)}'}


# 全局服务实例
_service_instance = None

def get_duplicate_service(upload_dir: str = "uploads", db_session=None) -> DuplicateService:
    """获取查重服务实例（单例模式）"""
    global _service_instance
    if _service_instance is None:
        _service_instance = DuplicateService(upload_dir, db_session)
    return _service_instance


if __name__ == '__main__':
    # 测试代码
    service = DuplicateService()
    print("查重服务初始化完成")
    print("可用检测模式:", service.get_available_modes())