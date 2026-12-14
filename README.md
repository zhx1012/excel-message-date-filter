# Excel 留言日期筛选台

一个在浏览器本地处理 Excel/CSV 的留言筛选工具。选择一份或多份表格，设置精确日期时间范围，预览命中记录，再为每个原文件单独生成 `.xlsx` 结果。表格数据不会上传到应用服务器。

## 功能

- 支持 `.xlsx`、`.xlsm`、`.xls` 和 `.csv` 文件。
- 一次最多选择 20 个文件，每份不超过 25 MB。
- 查看工作表并调整每张表的表头行、日期列和是否参与筛选。
- 在同一个日期时间选择面板中设置开始和结束时刻，精确到秒，起止时刻均包含在筛选范围内。
- 查看每个文件和工作表的筛选数量，并预览最多 5 条命中记录。
- 每个原文件生成一份独立 `.xlsx` 结果。支持单独下载或依次下载全部结果，不生成 ZIP 文件。
- Excel 解析、预览、筛选和结果生成全部在浏览器 Worker 中完成，不调用 AI 模型或第三方处理服务。
- 表格库随项目静态托管，无 CDN、分析脚本或外部处理 API 依赖。

## 使用方式

1. 在浏览器中选择或拖入 Excel/CSV 文件；文件只在本机浏览器中读取。
2. 确认每个文件中需要处理的工作表、表头行和日期列。系统会根据表头提供建议，也可以手动修改。
3. 选择开始和结束日期时间。分钟和秒默认 `00`，也可以按需调整。
4. 点击“筛选并预览”，检查各文件和工作表的命中数量及预览记录。
5. 下载单个文件，或点击“下载全部结果”依次下载。若浏览器询问是否允许多个下载，请选择允许。

每个输入文件对应一个输出工作簿。选中的多个工作表会保留为独立结果工作表。

## 日期和 Excel 处理规则

- 自动识别常见的“日期”“时间”“date”“time”列名，表头行和日期列都可以手动调整。
- 支持 Excel 日期单元格、Excel 日期序列、带时刻的日期文本、`YYYY-MM-DD`、`YYYY/MM/DD`、`YYYYMMDD` 和常见中文年月日文本。
- CSV 支持 UTF-8（含 BOM）、UTF-16 和常见中文 GB18030 编码；CSV 结果统一生成 `.xlsx` 工作簿。
- 筛选使用实际日期和时刻比较。填写的开始、结束时刻均包含在结果范围内。
- 无法识别日期的非空数据行会跳过，并在结果中显示跳过数量。
- 每张工作表最多读取 100,000 行、256 列及 2,000,000 个单元格。
- 结果保留所选表头及范围内的记录。程序创建新的 `.xlsx` 文件，不保留原文件格式、样式、宏或公式定义。公式单元格使用源文件中已保存的计算值。

## 数据处理和隐私

表格内容仅保留在当前浏览器内存中，由浏览器 Worker 解析和处理；生成的文件通过本地 Blob 下载。应用没有接收 Excel 的上传、筛选或结果下载接口，内容不会发送给服务器。内容安全策略也禁止页面脚本发起网络连接。

浏览器访问服务时仍会从部署服务器加载网页、脚本、样式和随项目提供的 SheetJS 库，但这些请求不包含所选表格。页面由服务器提供的脚本会在浏览器中执行；若处理高度敏感数据，建议在 `localhost` 本机部署或使用自己信任并核验过的部署版本，同时注意浏览器扩展和本机恶意软件的风险。

## Docker Compose 部署

需要 Docker Engine 或 Docker Desktop，以及 Docker Compose 插件。

```sh
docker compose up --build -d
```

浏览器访问 `http://localhost:8000`。本地 Docker 默认只绑定 `127.0.0.1`，不会直接暴露给局域网；表格文件和结果均留在该浏览器，不会发往运行页面的服务。也可以部署到受信任的服务器：服务只托管页面和静态资源，表格仍由访问者自己的浏览器处理。确需局域网访问时，再通过 `.env` 将 `APP_BIND` 改为合适的地址：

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

容器以非 root 用户运行，采用只读根文件系统、移除 Linux capabilities、`no-new-privileges` 和临时文件系统。`/tmp` 大小为 1 GB，应用容器限制为 1 GB 内存和 1.5 CPU。表格计算使用用户浏览器的资源，应用容器只提供页面静态文件。

## 本地开发

需要 Python 3.12 或兼容版本，以及 Node.js 20 或兼容版本（仅用于运行处理逻辑测试）。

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
node --test tests/test_browser_processing.cjs
```

## 项目结构

```text
main.py                  FastAPI 页面与静态资源服务
requirements.txt        应用运行依赖
requirements-test.txt   应用和测试依赖
static/index.html        页面结构与使用说明
static/app.js            文件选择、日期选择、预览和本地下载交互
static/excel-processing.js 浏览器端 Excel 读取、日期识别、筛选和生成
static/processor-worker.js 浏览器后台处理 Worker
static/vendor/           本地托管的 SheetJS CE 0.20.3 及 Apache-2.0 许可证
static/styles.css        响应式 Apple 风格界面
static/favicon.svg       浏览器标签图标
tests/                   浏览器处理逻辑与静态页面接口测试
Dockerfile               容器镜像
compose.yaml             Docker Compose 配置
```

## 许可证

本项目根据 [MIT License](LICENSE) 授权。使用、修改和再发布时，请保留版权声明与许可证文本。

## 参考资料

- [SheetJS 项目](https://github.com/SheetJS/sheetjs)
- [Postgram 示例](https://github.com/ninenox/postgram)
