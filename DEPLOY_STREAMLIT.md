# Streamlit Cloud + Neon 部署

适用网站：https://tc-label-generator.streamlit.app/
代码支持已准备；配置完成且通过重启验收后，才代表云端持久化已启用。

## 1. 备份当前设置

若现有网站已经填了 CDU 清单，先在侧栏导出 CSV。数据库连接切换不会自动复制旧服务器上的 SQLite 文件或当前会话数据。

## 2. 创建 Neon 数据库

1. 打开 https://console.neon.tech/ ，登录或注册。
2. 创建一个项目，例如 `tesco-labels`，按控制台提供的选项选择区域和方案。套餐与费用以控制台为准。
3. 打开项目的 Connect，选择数据库及角色，复制 PostgreSQL 连接地址，保留 `sslmode=require`。连接地址含密码，不要放进 GitHub、聊天或截图。
4. 使用专门供此应用使用的数据库；连接角色需要建表和读写该表的权限。程序首次连接会自动建立 `cdu` 表，无需手工执行 SQL。

官方连接说明：https://neon.com/docs/get-started/connect-neon

## 3. 配置 Streamlit Secrets

进入 https://share.streamlit.io/ ，找到当前网站 → App settings → Secrets。
保留已有配置，将下列内容填在文件顶部、任何 `[section]` 之前；用 Neon 实际地址替换示例：

```toml
CDU_DATABASE_URL = "postgresql://USER:PASSWORD@HOST/DATABASE?sslmode=require"
```

如果已有 `app_password`，继续保留。不要把连接地址写到代码里，也不要上传真实 `secrets.toml`。
Streamlit 会将顶层 Secrets 提供为环境变量，应用据此选择云数据库。

官方 Secrets 说明：https://docs.streamlit.io/deploy/streamlit-community-cloud/deploy-your-app/secrets-management

## 4. 更新应用代码

将本项目目录的内容同步到 Streamlit 设置中指定的 GitHub 仓库和分支。入口仍为 `app.py`（若仓库保留 project 子目录，则按实际位置选 `project/app.py`）。
必须一起更新 `app.py`、`rules.py`、`engine.py`、新增 `cdu_store.py` 和 `requirements.txt`，保留 Word 模板、字体和图片资源。
推荐 Python 3.12。`packages.txt` 包含生成 PDF 所需的 LibreOffice 等系统依赖；本项目新增 `psycopg[binary]` 以连接 PostgreSQL。
Streamlit 拉取代码并安装依赖后，侧栏应显示「CDU 云数据库已连接」。若显示本地存储，说明 Secrets 未生效，不能认为配置完成。

## 5. 恢复与验收

1. 在侧栏 CDU 表格直接填写，或从备份表复制三列数据粘贴进去，再点击「保存 CDU 表格」。
2. 用一款真实产品的 ITF 在主页面确认是/否，点击保存，检查显示成功。
3. 打开新的浏览器会话，输入相同 ITF，检查已记忆设置自动带出。
4. 在 Streamlit 后台 Reboot app 后再次验证。
5. 检查新产品待确认时禁止生成；选择「是」后标签包含 CDU 文案，选择「否」不包含。
6. 更改同一 ITF 的设置，保存并重新打开后验证更新生效。

数据库故障时页面会停止并提示检查连接，不会假装保存成功或回退到临时文件。仍可定期导出 CSV 作为额外备份。
