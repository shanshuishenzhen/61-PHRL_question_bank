#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
题库管理系统一键启动脚本
自动检查环境、安装依赖、初始化数据库并启动服务
"""

import os
import sys
import subprocess
import platform
import time
import webbrowser
import threading
from pathlib import Path

def print_banner():
    """打印启动横幅"""
    print("="*60)
    print("🎓 题库管理系统 - 一键启动脚本")
    print("📚 Question Bank Management System")
    print("="*60)
    print()

def check_python_version():
    """检查Python版本"""
    print("🔍 检查Python版本...")
    version = sys.version_info
    if version.major < 3 or (version.major == 3 and version.minor < 7):
        print(f"❌ Python版本过低: {version.major}.{version.minor}")
        print("   需要Python 3.7或更高版本")
        return False
    print(f"✅ Python版本: {version.major}.{version.minor}.{version.micro}")
    return True

def check_pip():
    """检查pip是否可用"""
    print("🔍 检查pip...")
    try:
        subprocess.run([sys.executable, "-m", "pip", "--version"], 
                      check=True, capture_output=True, text=True)
        print("✅ pip可用")
        return True
    except subprocess.CalledProcessError:
        print("❌ pip不可用")
        return False

def install_dependencies():
    """安装项目依赖"""
    print("📦 检查并安装依赖包...")
    requirements_file = Path("requirements.txt")
    
    if not requirements_file.exists():
        print("⚠️  requirements.txt文件不存在，跳过依赖安装")
        return True
    
    try:
        # 升级pip
        print("   升级pip...")
        subprocess.run([sys.executable, "-m", "pip", "install", "--upgrade", "pip"], 
                      check=True, capture_output=True, text=True)
        
        # 安装依赖
        print("   安装项目依赖...")
        subprocess.run([sys.executable, "-m", "pip", "install", "-r", "requirements.txt"], 
                      check=True, capture_output=True, text=True)
        print("✅ 依赖安装完成")
        return True
    except subprocess.CalledProcessError as e:
        print(f"❌ 依赖安装失败: {e}")
        print("   请手动运行: pip install -r requirements.txt")
        return False

def create_directories():
    """创建必要的目录"""
    print("📁 创建必要目录...")
    directories = ['uploads', 'error_reports', 'templates']
    
    for directory in directories:
        dir_path = Path(directory)
        if not dir_path.exists():
            dir_path.mkdir(parents=True, exist_ok=True)
            print(f"   创建目录: {directory}")
        else:
            print(f"   目录已存在: {directory}")
    
    print("✅ 目录检查完成")

def initialize_database():
    """初始化数据库"""
    print("🗄️  初始化数据库...")
    
    try:
        # 导入数据库创建模块
        from create_tables import create_tables
        create_tables()
        print("✅ 数据库初始化完成")
        return True
    except ImportError:
        print("⚠️  create_tables模块不存在，跳过数据库初始化")
        return True
    except Exception as e:
        print(f"❌ 数据库初始化失败: {e}")
        return False

def check_port(port=5000):
    """检查端口是否被占用"""
    print(f"🔍 检查端口 {port}...")
    
    try:
        import socket
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            result = s.connect_ex(('localhost', port))
            if result == 0:
                print(f"⚠️  端口 {port} 已被占用")
                return False
            else:
                print(f"✅ 端口 {port} 可用")
                return True
    except Exception as e:
        print(f"⚠️  端口检查失败: {e}")
        return True

def open_browser():
    """延迟打开浏览器"""
    time.sleep(3)  # 等待服务器启动
    try:
        webbrowser.open('http://localhost:5000')
        print("🌐 已自动打开浏览器访问系统")
    except Exception as e:
        print(f"⚠️  自动打开浏览器失败: {e}")
        print("   请手动访问: http://localhost:5000")

def start_application():
    """启动应用程序"""
    print("🚀 启动题库管理系统...")
    print()
    
    # 处理打包环境的路径问题
    if getattr(sys, 'frozen', False):
        # 打包环境：设置工作目录为_internal目录
        bundle_dir = os.path.dirname(sys.executable)
        internal_dir = os.path.join(bundle_dir, '_internal')
        if os.path.exists(internal_dir):
            os.chdir(internal_dir)
            print(f"📁 切换到内部目录: {internal_dir}")
    
    print("📊 系统信息:")
    print(f"   操作系统: {platform.system()} {platform.release()}")
    print(f"   Python版本: {sys.version.split()[0]}")
    print(f"   工作目录: {os.getcwd()}")
    print()
    print("🌐 访问地址: http://localhost:5000")
    print("📱 移动端访问: http://你的IP地址:5000")
    print("⏹️  按 Ctrl+C 停止服务")
    print("-" * 60)
    
    try:
        # 导入Flask应用
        from app import app
        
        # 启动浏览器线程
        browser_thread = threading.Thread(target=open_browser, daemon=True)
        browser_thread.start()
        
        # 启动应用
        app.run(debug=False, host='0.0.0.0', port=5000, threaded=True)
        
    except ImportError as e:
        print(f"❌ 导入应用失败: {e}")
        print("   请确保app.py文件存在且无语法错误")
        return False
    except KeyboardInterrupt:
        print("\n👋 服务已停止")
        return True
    except Exception as e:
        print(f"❌ 启动失败: {e}")
        return False

def main():
    """主函数 - 一键启动流程"""
    print_banner()
    
    # 环境检查
    if not check_python_version():
        sys.exit(1)
    
    # 检测是否为打包环境
    is_packaged = getattr(sys, 'frozen', False)
    
    if not is_packaged:
        # 只在非打包环境中检查pip和安装依赖
        if not check_pip():
            sys.exit(1)
        
        # 安装依赖
        if not install_dependencies():
            print("⚠️  依赖安装失败，但继续尝试启动...")
    else:
        print("🔍 检测到打包环境，跳过依赖检查...")
        print("✅ 所有依赖已内置")
    
    # 创建目录
    create_directories()
    
    # 初始化数据库
    if not initialize_database():
        print("⚠️  数据库初始化失败，但继续尝试启动...")
    
    # 检查端口
    if not check_port():
        print("⚠️  端口被占用，但继续尝试启动...")
    
    print()
    print("🎉 环境检查完成，准备启动服务...")
    time.sleep(2)
    print()
    
    # 启动应用
    if not start_application():
        sys.exit(1)

if __name__ == '__main__':
    main()