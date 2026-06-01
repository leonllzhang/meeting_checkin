# 会议签到系统（移动优先）

## 功能
- 管理员创建会议并生成专属二维码
- 医生微信扫码进入签到页，输入姓名/工号签到（自动缓存上次信息）
- 后台仪表盘按医生姓名搜索，统计本年度参会次数
- 一键导出本年度 Excel 签到明细（支持当前搜索条件）

## 快速启动
```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

启动后访问：
- 管理端会议管理：`http://127.0.0.1:5000/admin/meetings`
- 管理端签到统计：`http://127.0.0.1:5000/admin/dashboard`

数据库文件会自动创建在项目根目录：`meeting_checkin.db`
