import os
from flask import Flask
from database import db
from flask_login import LoginManager

def create_app():
    app = Flask(__name__)

    # 从 config.py 加载配置
    app.config.from_object('config.Config')

    # 初始化数据库
    db.init_app(app)

    # 初始化 Flask-Login
    login_manager = LoginManager()
    login_manager.init_app(app)
    login_manager.login_view = 'login'

    @login_manager.user_loader
    def load_user(user_id):
        from models import User
        return User.query.get(int(user_id))

    # 注册路由和命令
    with app.app_context():
        import routes
        
        # 创建数据库表的命令
        @app.cli.command("init-db")
        def init_db_command():
            """Clear the existing data and create new tables."""
            from models import User
            db.create_all()
            print("Initialized the database.")
            # 创建默认用户
            User.create_default_users()
            print("Created default users (admin/admin, user/user).")

    return app
