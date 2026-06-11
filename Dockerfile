FROM python:3.9-slim

WORKDIR /app

# 复制依赖文件并安装
COPY requirements.txt .
RUN pip install -r requirements.txt -i https://mirrors.tencent.com/pypi/simple/

# 复制整个项目
COPY . .

# 暴露端口
EXPOSE 3000

# 启动命令
CMD ["python", "app.py"]