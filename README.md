# Excel 留言日期筛选台

一个可通过浏览器使用的 Excel 留言筛选工具。上传一份或多份表格，选择需要处理的工作表和精确日期时间范围，预览命中记录，再为每个原文件单独生成 `.xlsx` 结果。

## 功能

- 支持 `.xlsx`、`.xlsm` 和 `.xls` 文件。
- 一次最多上传 20 个文件，每份不超过 25 MB。
- 查看工作表并调整每张表的表头行、日期列和是否参与筛选。
- 在同一个日期时间选择面板中设置开始和结束时刻，精确到秒，起止时刻均包含在筛选范围内。
- 查看每个文件和工作表的筛选数量，并预览最多 5 条命中记录。
- 每个原文件生成一份独立 `.xlsx` 结果。支持单独下载或依次下载全部结果，不生成 ZIP 文件。
- 界面内提供完整使用说明，筛选结果 1 小时后自动清理。
- 不调用 AI 模型或第三方 AI 服务，日期识别和筛选由应用代码完成。

## 使用方式

1. 在浏览器中选择或拖入 Excel 文件。
2. 确认每个文件中需要处理的工作表、表头行和日期列。系统会根据表头提供建议，也可以手动修改。
3. 选择开始和结束日期时间。分钟和秒默认 `00`，也可以按需调整。
4. 点击“筛选并预览”，检查各文件和工作表的命中数量及预览记录。
5. 下载单个文件，或点击“下载全部结果”依次下载。若浏览器询问是否允许多个下载，请选择允许。

每个输入文件对应一个输出工作簿。选中的多个工作表会保留为独立结果工作表。

## 日期和 Excel 处理规则

- 自动识别常见的“日期”“时间”“date”“time”列名，表头行和日期列都可以手动调整。
- 支持 Excel 日期单元格、Excel 日期序列、带时刻的日期文本、`YYYY-MM-DD`、`YYYY/MM/DD`、`YYYYMMDD` 和常见中文年月日文本。
- 筛选使用实际日期和时刻比较。填写的开始、结束时刻均包含在结果范围内。
- 无法识别日期的非空数据行会跳过，并在结果中显示跳过数量。
- 每张工作表最多读取 100,000 行、256 列及 2,000,000 个单元格。
- 结果保留所选表头及范围内的记录。程序创建新的 `.xlsx` 文件，不保留原文件格式、样式、宏或公式定义。公式单元格使用源文件中已保存的计算值。

## 数据处理和访问说明

上传的表格会发送到运行本应用的服务器用于解析和筛选。源文件不作为结果文件保存。生成的结果暂存于容器的临时文件系统，1 小时后自动清理，容器重启后也会清除。部署者应按照自己的数据处理要求管理服务器和访问日志。

应用不设置用户名或密码，所有能够访问服务地址的访客都可以使用上传、筛选和下载接口。对外提供服务时，请为站点配置 HTTPS，并按预期用户范围设置服务器防火墙、云安全组或反向代理访问策略。

## Docker Compose 部署

需要 Docker Engine 或 Docker Desktop，以及 Docker Compose 插件。

```sh
docker compose up --build -d
```

浏览器访问 `http://localhost:8000`。服务器部署时将 `localhost` 替换为服务器地址。可通过 `.env` 修改监听地址和端口：

```dotenv
APP_BIND=0.0.0.0
APP_PORT=8000
```

查看容器状态和日志：

```sh
docker compose ps
docker compose logs -f message-filter
```

停止服务：

```sh
docker compose down
```

容器以非 root 用户运行，采用只读根文件系统、移除 Linux capabilities、`no-new-privileges` 和临时文件系统。`/tmp` 大小为 1 GB，应用容器限制为 1 GB 内存和 1.5 CPU。应用使用单个 Uvicorn worker，因为结果下载索引存储在进程内存中。

## 本地开发

需要 Python 3.12 或兼容版本。

Windows PowerShell：

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python -m uvicorn main:app --host 127.0.0.1 --port 8000
```

macOS 或 Linux：

```sh
python -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python -m uvicorn main:app --host 127.0.0.1 --port 8000
```

打开 `http://127.0.0.1:8000`。

运行测试：

```sh
python -m pip install -r requirements-test.txt
python -m unittest discover -s tests -v
```

## 项目结构

```text
main.py                  FastAPI 页面与上传、筛选、下载接口
excel_processor.py       Excel 读取、日期识别、筛选和结果生成
requirements.txt        应用运行依赖
requirements-test.txt   应用和测试依赖
static/index.html        页面结构与使用说明
static/app.js            上传、日期选择、预览和下载交互
static/styles.css        响应式 Apple 风格界面
static/favicon.svg       浏览器标签图标
tests/                   Excel 处理与 API 测试
Dockerfile               容器镜像
compose.yaml             Docker Compose 配置
```

## 许可证

本项目根据 [MIT License](LICENSE) 授权。使用、修改和再发布时，请保留版权声明与许可证文本。

## 参考资料

- [FastAPI 文件上传文档](https://github.com/fastapi/fastapi/blob/master/docs/en/docs/tutorial/request-files.md)
- [xlrd 项目](https://github.com/python-excel/xlrd)
- [Postgram 示例](https://github.com/ninenox/postgram)
