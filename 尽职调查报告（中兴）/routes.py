from flask import current_app as app, render_template, request, redirect, url_for, flash, send_file
from flask_login import login_user, logout_user, login_required, current_user
from models import User
from database import db
import report_generator
from document_generator import DueDiligenceReportGenerator
import os
import tempfile

@app.route('/')
@login_required
def index():
    return render_template('index.html')

@app.route('/login', methods=['GET', 'POST'])
def login():
    if current_user.is_authenticated:
        return redirect(url_for('index'))
    
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        user = User.query.filter_by(username=username).first()
        
        if user is None or not user.check_password(password):
            flash('无效的用户名或密码', 'error')
            return redirect(url_for('login'))
        
        login_user(user)
        return redirect(url_for('index'))
        
    return render_template('login.html')

@app.route('/logout')
def logout():
    logout_user()
    return redirect(url_for('login'))

@app.route('/generate', methods=['POST'])
@login_required
def generate_report():
    # 从表单获取数据
    company_name = request.form.get('company_name')
    is_listed = request.form.get('is_listed')
    ecss_hit = request.form.get('ecss_hit')
    ecss_reason = request.form.get('ecss_reason', '')
    ecss_risk_type = request.form.get('ecss_risk_type', '')
    report_type = request.form.get('report_type')

    # 检查PDF权限
    if report_type == 'pdf' and not current_user.is_admin:
        flash('您没有权限生成PDF报告', 'error')
        return redirect(url_for('index'))

    flash(f'已收到您的请求，正在为“{company_name}”生成 {report_type.upper()} 报告，请稍候...', 'success')
    
    # 调用核心逻辑
    report_data = report_generator.generate_report_data(
        company_name=company_name,
        is_listed=is_listed,
        ecss_hit=ecss_hit,
        ecss_reason=ecss_reason,
        ecss_risk_type=ecss_risk_type
    )

    # 打印接收到的数据用于调试
    import json
    print("---------- 报告数据 ----------")
    # print(json.dumps(report_data, indent=2, ensure_ascii=False))
    print("----------------------------")

    # 检查是否有关键数据获取失败
    # if "error" in report_data.get("basic_info", {}):
    #     flash(f'生成报告失败: {report_data["basic_info"]["error"]}', 'error')
    #     return redirect(url_for('index'))

    # 生成报告文档
    try:
        print("开始生成报告文档...")
        doc_generator = DueDiligenceReportGenerator()
        
        # ZTE logo路径（如果存在）
        logo_path = os.path.join(os.path.dirname(__file__), 'static', 'zte_logo.png')
        if not os.path.exists(logo_path):
            logo_path = None  # 如果logo不存在，传None
        
        # 生成Word文档
        word_file_path = doc_generator.generate_report(report_data, logo_path=logo_path)
        print(f"Word文档生成成功: {word_file_path}")
        
        # 如果用户请求PDF且有权限
        if report_type == 'pdf' and current_user.is_admin:
            try:
                import pythoncom
                from docx2pdf import convert
                
                # 重新初始化COM（因为generate_report中已经释放了COM）
                pythoncom.CoInitialize()
                try:
                    pdf_file_path = word_file_path.replace('.docx', '.pdf')
                    convert(word_file_path, pdf_file_path)
                    print(f"PDF文档生成成功: {pdf_file_path}")
                finally:
                    # 释放COM
                    pythoncom.CoUninitialize()
                
                # 删除临时Word文件
                os.remove(word_file_path)
                file_to_send = pdf_file_path
                mimetype = 'application/pdf'
                
            except ImportError:
                flash('PDF转换功能需要安装docx2pdf库', 'error')
                file_to_send = word_file_path
                mimetype = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
            except Exception as e:
                flash(f'PDF转换失败: {e}', 'error')
                file_to_send = word_file_path
                mimetype = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        else:
            file_to_send = word_file_path
            mimetype = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        
        # 发送文件给用户下载
        filename = os.path.basename(file_to_send)
        return send_file(
            file_to_send,
            as_attachment=True,
            download_name=filename,
            mimetype=mimetype
        )
        
    except Exception as e:
        print(f"报告生成失败: {e}")
        flash(f'报告生成失败: {e}', 'error')
        return redirect(url_for('index'))
