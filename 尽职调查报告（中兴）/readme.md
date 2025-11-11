# 尽职调查报告自动化生成工具

这是一个基于 Flask 的 Web 应用程序，用于根据用户输入自动生成尽职调查报告。

## 项目设置与启动指南

请遵循以下步骤来设置和运行本项目。

### 1. 创建并激活 Conda 虚拟环境

为了保持项目依赖的隔离，使用 Anaconda 创建独立的虚拟环境。

```bash
# 创建一个名为 duediligence-env 并指定 Python 版本为 3.9 的虚拟环境
conda create --name duediligence-env python=3.9

# 激活虚拟环境
conda activate duediligence-env
```

### 2. 安装项目依赖

所有必需的 Python 库都记录在 `requirements.txt` 文件中。

```bash
pip install -r requirements.txt
```

### 3. 初始化数据库

在首次运行应用之前，您需要创建数据库文件并添加初始用户。

```bash
# 确保你已激活 conda 环境 (duediligence-env)
# 在终端中运行以下命令
flask init-db
```
该命令将执行以下操作：
- 在 `instance` 目录下创建一个名为 `duediligence.sqlite` 的数据库文件。
- 创建两个初始用户，用于测试不同的权限：
  - **管理员账号 (可生成Word和PDF):**
    - 用户名: `admin`
    - 密码: `admin`
  - **普通用户 (只能生成Word):**
    - 用户名: `user`
    - 密码: `user`

### 3.1 用户管理（添加/删除用户）

系统提供了用户管理命令行工具 `add_user.py`，方便管理员添加、删除和管理用户。

#### 📝 添加新用户

```bash
# 添加普通用户
python add_user.py add zhangsan 123456 user

# 添加管理员用户
python add_user.py add lisi 888888 admin
```

#### 📋 查看所有用户

```bash
python add_user.py list
```

#### 🔑 修改用户密码

```bash
python add_user.py change-password admin newpassword123
```

#### 🗑️ 删除用户

```bash
python add_user.py delete zhangsan
```

#### 💡 查看帮助信息

```bash
python add_user.py
```

**参数说明：**
- **用户名**：4-20个字符
- **密码**：至少6个字符（建议8位以上）
- **角色**：
  - `user` - 普通用户（只能生成Word报告）
  - `admin` - 管理员（可以生成Word和PDF报告）

### 4. 运行 Flask 应用

现在您可以启动 Web 服务器了。

```bash
# 确保你已激活 conda 环境 (duediligence-env)
flask run
```

应用启动后，您可以在浏览器中访问 `http://127.0.0.1:5000`。您将被引导至登录页面，可以使用上一步创建的账号进行登录。

### 6. 使用应用

#### 报告生成流程
1. 登录后，填写企业的基本信息：
   - 尽调主体公司全称（必填）
   - 是否上市公司（选择）
   - ECSS扫描结果（选择）
   - 如选择"是"，需填写命中原因和风险类型

2. 选择报告格式：
   - **普通用户**：只能生成Word格式
   - **管理员用户**：可以生成Word或PDF格式

3. 点击"生成Word"或"生成PDF"按钮

4. 系统将：
   - 调用15个不同的API获取企业全方位信息
   - 进行风险评估和分析
   - 生成格式化的报告文档
   - 自动下载到您的电脑

#### 报告内容
生成的报告包含以下章节：
- 标题页和免责声明
- 风险目录及风险解读（包含智能亮灯系统）
- 企业基本信息（工商、年报、社保）
- 股东及人员信息
- 诉讼信息分析
- 行政监管记录
- 负面媒体报道

#### 预期时间
- 数据获取：15-30秒（调用15个API）
- 报告生成：5-10秒
- PDF转换（如适用）：5-10秒

### 5. 配置API密钥

为了使应用能够从启信宝获取数据，您需要在项目根目录下配置您的API密钥。

1.  在项目根目录下创建一个 `.env` 文件。
2.  在 `.env` 文件中添加以下内容，并将占位符替换为您的实际密钥：

```bash
# 在这里填入您的启信宝API Key 和 Secret Key
QIXIN_API_KEY="YOUR_API_KEY_HERE"
QIXIN_SECRET_KEY="YOUR_SECRET_KEY_HERE"

# 在这里填入您的通义千问API Key（用于AI提炼判决结果、负面新闻去重和风险解读）
QIANWEN_API_KEY="YOUR_QIANWEN_API_KEY_HERE"
QIANWEN_BASE_URL="https://dashscope.aliyuncs.com/compatible-mode/v1"
QIANWEN_MODEL="qwen-turbo"
```

**注意**：您需要从以下平台获取API密钥：

**启信宝API密钥**：
- **QIXIN_API_KEY**：在个人中心-安全中心-API密钥中获取
- **QIXIN_SECRET_KEY**：与API Key一起获取的Secret密钥

**通义千问API密钥**（可选，用于AI提炼判决结果、负面新闻去重和风险解读）：
- **QIANWEN_API_KEY**：从阿里云DashScope控制台获取
- **QIANWEN_BASE_URL**：通义千问兼容OpenAI格式的API地址
- **QIANWEN_MODEL**：使用的通义千问模型（可选择：qwen-turbo、qwen-plus、qwen-max等）
- **AI功能说明**：
  1. **判决结果提炼**：对裁判文书的判决结果进行AI提炼，使其更简洁易读
     - **一审判决书**：仅提取金钱给付类关键信息，合并同一支付方的多笔支付义务，清晰包含支付方、统一履行时间、各接收方、对应金额、支付事由
     - **二审判决书**：按"维持一审判决项、撤销一审判决项、变更一审判决项、新增给付项"分类提炼，包含一审法院名称及案号
     - **裁定书/决定书**：直接使用API输出全文，不进行AI处理
  2. **负面新闻去重**：自动识别并去除内容重复或高度相似的负面报道，只保留时间最早的一条
  3. **AI风险解读**：基于报告数据自动生成全面的风险分析，包含风险总览、分维度风险详情（基本信息、诉讼执行、行政监管、负面舆情等）和通用核查建议

**重要**：请确保已完成IP白名单的配置（个人中心-安全中心-API IP白名单），否则API调用会报错"104 未添加IP白名单"。

`.env` 文件是一个特殊的文件，用于存储敏感信息（如API密钥），它不会被提交到版本控制系统中。

---

---

## VSCode 调试支持

本项目已配置好VSCode调试环境，您可以：

### 启动调试
1. 在VSCode中打开项目
2. 按 `F5` 或点击调试面板的"开始调试"按钮
3. 选择 "Flask Debug" 配置
4. 应用将在调试模式下启动

### 设置断点
- 在任意Python文件的代码行号左侧点击，设置断点
- 推荐在以下位置设置断点进行调试：
  - `routes.py` 的 `/generate` 路由函数
  - `report_generator.py` 的 `get_company_basic_info` 函数
  - `models.py` 的用户认证相关函数

### 调试变量
- 在断点处可以查看所有局部变量和全局变量
- 可以在"调试控制台"中执行Python表达式
- 支持监视特定变量的值变化

---

## 项目结构

```
.
├── .vscode/
│   └── launch.json         (VSCode调试配置)
├── instance/
│   └── duediligence.sqlite   (数据库文件)
├── static/                 (CSS, JS 等静态文件)
│   ├── zte_logo.png        (封面页Logo图片，需手动放置)
│   └── README_LOGO.md      (Logo放置说明)
├── templates/              (HTML 模板)
│   ├── base.html
│   ├── index.html
│   └── login.html
├── app.py                  (主应用逻辑)
├── config.py               (配置)
├── database.py             (数据库实例)
├── document_generator.py   (Word/PDF文档生成引擎)
├── models.py               (数据库模型)
├── readme.md               (本项目说明)
├── report_generator.py     (核心报告数据获取逻辑)
├── requirements.txt        (Python 依赖)
├── routes.py               (路由和视图逻辑)
├── run.py                  (应用启动入口，支持调试)
└── .env                    (API密钥配置文件)
```

## 封面页Logo配置

报告封面页支持显示ZTE logo图片。使用方法：

1. 将logo图片命名为 `zte_logo.png`
2. 放置在 `static/` 目录下
3. 推荐尺寸：宽度200-300像素
4. 如果没有logo文件，程序会自动跳过，不影响报告生成

详细说明请参考 `static/README_LOGO.md`

## 封面页格式说明（根据修改意见V1）

封面页包含以下元素，所有文字使用宋体：

- **ZTE Logo**：左上角显示（如果提供图片）
- **主标题**："尽职调查报告" - 宋体20号加粗，居中，段前空一行
- **副标题**："中兴通讯反商业贿赂合规部尽职调查报告" - 宋体四号靠左，段前空三行
- **报告日期**："202X年XX月XX日（报告出具日期）" - 宋体四号靠左，段前空一行
- **第三方名称**："第三方名称：XXX" - 宋体小四靠左，段前空两行
- **报告等级**："报告等级：商业伙伴标准报告" - 宋体小四靠左，段前空一行

