# 批量邮件工具
Python + Tkinter GUI，读取Excel名单批量发送邮箱

## ✨功能
- 支持 xls / xlsx 收件列表读取
- 邮箱SMTP发送，自定义标题、正文
- 邮箱配置自动保存到 config.json

## 📥 使用方法
1. 在 Releases 下载 `批量邮件工具.exe`
2. 打开程序，填入邮箱 + 邮箱授权码（不是密码）
3. 选择Excel收件名单，填写标题正文，开始发送
   
## ⚠️重要提醒
1.邮箱需要先登录网页邮箱，开启SMTP服务，再获取授权码

2. 不要把带授权码的 config.json 分享出去
3. 
4. 批量发邮件注意频率，避免被邮箱风控封号


## 🔧源码运行
```bash
pip install xlrd openpyxl
python 批量发邮件2.py

