#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
用户管理命令行工具
用于添加、删除、列出用户

使用方法：
    python add_user.py add <用户名> <密码> [角色]
    python add_user.py delete <用户名>
    python add_user.py list
    python add_user.py change-password <用户名> <新密码>
"""

import sys
from app import create_app
from database import db
from models import User

def add_user(username, password, role='user'):
    """添加新用户"""
    app = create_app()
    with app.app_context():
        # 检查用户是否已存在
        existing_user = User.query.filter_by(username=username).first()
        if existing_user:
            print(f"❌ 错误：用户 '{username}' 已存在")
            return False
        
        # 验证角色
        if role not in ['user', 'admin']:
            print(f"❌ 错误：角色必须是 'user' 或 'admin'，当前为 '{role}'")
            return False
        
        # 创建新用户
        new_user = User(username=username, role=role)
        new_user.set_password(password)
        db.session.add(new_user)
        db.session.commit()
        
        print(f"✅ 成功添加用户：")
        print(f"   用户名: {username}")
        print(f"   角色: {role}")
        return True

def delete_user(username):
    """删除用户"""
    app = create_app()
    with app.app_context():
        user = User.query.filter_by(username=username).first()
        if not user:
            print(f"❌ 错误：用户 '{username}' 不存在")
            return False
        
        db.session.delete(user)
        db.session.commit()
        print(f"✅ 成功删除用户：{username}")
        return True

def list_users():
    """列出所有用户"""
    app = create_app()
    with app.app_context():
        users = User.query.all()
        if not users:
            print("📋 当前没有用户")
            return
        
        print("\n📋 用户列表：")
        print("-" * 50)
        print(f"{'ID':<5} {'用户名':<20} {'角色':<10}")
        print("-" * 50)
        for user in users:
            print(f"{user.id:<5} {user.username:<20} {user.role:<10}")
        print("-" * 50)
        print(f"总共 {len(users)} 个用户\n")

def change_password(username, new_password):
    """修改用户密码"""
    app = create_app()
    with app.app_context():
        user = User.query.filter_by(username=username).first()
        if not user:
            print(f"❌ 错误：用户 '{username}' 不存在")
            return False
        
        user.set_password(new_password)
        db.session.commit()
        print(f"✅ 成功修改用户 '{username}' 的密码")
        return True

def show_usage():
    """显示使用说明"""
    print("""
╔══════════════════════════════════════════════════════════╗
║          尽职调查报告系统 - 用户管理工具                ║
╚══════════════════════════════════════════════════════════╝

使用方法：

  📝 添加用户：
     python add_user.py add <用户名> <密码> [角色]
     
     示例：
       python add_user.py add zhangsan 123456 user
       python add_user.py add lisi 888888 admin

  🗑️  删除用户：
     python add_user.py delete <用户名>
     
     示例：
       python add_user.py delete zhangsan

  📋 列出所有用户：
     python add_user.py list

  🔑 修改密码：
     python add_user.py change-password <用户名> <新密码>
     
     示例：
       python add_user.py change-password admin newpassword123

参数说明：
  - 用户名：4-20个字符
  - 密码：至少6个字符（建议8位以上）
  - 角色：user（普通用户）或 admin（管理员）
  
默认用户（初始化数据库时创建）：
  - admin / admin（管理员）
  - user / user（普通用户）
""")

def main():
    if len(sys.argv) < 2:
        show_usage()
        sys.exit(1)
    
    command = sys.argv[1].lower()
    
    if command == 'add':
        if len(sys.argv) < 4:
            print("❌ 错误：缺少参数")
            print("用法：python add_user.py add <用户名> <密码> [角色]")
            sys.exit(1)
        
        username = sys.argv[2]
        password = sys.argv[3]
        role = sys.argv[4] if len(sys.argv) > 4 else 'user'
        
        # 验证输入
        if len(username) < 4 or len(username) > 20:
            print("❌ 错误：用户名长度必须在4-20个字符之间")
            sys.exit(1)
        
        if len(password) < 6:
            print("❌ 错误：密码至少需要6个字符")
            sys.exit(1)
        
        add_user(username, password, role)
    
    elif command == 'delete':
        if len(sys.argv) < 3:
            print("❌ 错误：缺少参数")
            print("用法：python add_user.py delete <用户名>")
            sys.exit(1)
        
        username = sys.argv[2]
        
        # 确认删除
        confirm = input(f"⚠️  确认要删除用户 '{username}' 吗？(yes/no): ")
        if confirm.lower() != 'yes':
            print("❌ 已取消删除操作")
            sys.exit(0)
        
        delete_user(username)
    
    elif command == 'list':
        list_users()
    
    elif command == 'change-password':
        if len(sys.argv) < 4:
            print("❌ 错误：缺少参数")
            print("用法：python add_user.py change-password <用户名> <新密码>")
            sys.exit(1)
        
        username = sys.argv[2]
        new_password = sys.argv[3]
        
        if len(new_password) < 6:
            print("❌ 错误：密码至少需要6个字符")
            sys.exit(1)
        
        change_password(username, new_password)
    
    else:
        print(f"❌ 错误：未知命令 '{command}'")
        show_usage()
        sys.exit(1)

if __name__ == '__main__':
    main()

