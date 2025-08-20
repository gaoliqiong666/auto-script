1. 初始化 Git 仓库
cd d:\app_auto_to_script_2025-07-18
git init

2. 创建 .gitignore 文件
# .gitignore
__pycache__/
*.pyc
临时文件/
功能用例库/
脚本素材库/
*.xlsx
*.log

这样被列出的内容就不会被上传到 GitHub。

3. 添加文件到 Git
git add .

4. 检查状态，确认未被忽略的文件
git status

5. 提交代码

git commit -m "初始化项目"

6. 创建 GitHub 仓库
在 GitHub 网站新建一个仓库（不要勾选初始化 README）

7. 关联远程仓库并推送
git remote add origin https://github.com/你的用户名/你的仓库名.git
git branch -M main
git push -u origin main


没有配置 Git 的用户名和邮箱。请在命令行依次输入以下命令（用你的真实信息替换）
git config --global user.name "你的名字"
git config --global user.email "你的邮箱@example.com"


后续有文件修改时，推送到 GitHub 的常规流程如下：
查看修改状态
git status
添加修改的文件
git add .
或只添加指定文件：
git add 文件名
提交修改
git commit -m "你的修改说明"
推送到 GitHub
git push
