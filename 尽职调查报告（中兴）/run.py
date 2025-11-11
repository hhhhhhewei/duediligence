#!/usr/bin/env python3
"""
Flask应用启动文件，用于VSCode调试和生产环境部署
"""

from app import create_app

# 创建Flask应用实例
app = create_app()

if __name__ == '__main__':
    # 开发环境下启动应用
    app.run(
        host='127.0.0.1',
        port=5000,
        debug=True,  # 启用调试模式
        use_reloader=True,  # 启用自动重载
        use_debugger=True   # 启用调试器
    )
