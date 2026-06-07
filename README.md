# work26 工作汇报 AI 分析工具

`work26` 是一个 Windows 桌面工具，用于把聊天记录中的工作安排交给 AI 分析，并写入 Excel 工作表。它适合小团队做每日工作记录、排班跟踪、无任务人员检查和工作安排汇总。

本仓库已经做过开源脱敏处理：真实 API Key、测试脚本、个人聊天记录、窗口状态、人名数据和 Excel 中的具体工作内容都已清理。`work26.xlsx` 仅保留表头日期和表格结构，作为空模板使用。

## 功能概览

- API 配置管理：在界面中新增、编辑、删除和测试多个 AI API 配置。
- 聊天记录分析：粘贴微信/群聊/工作消息，让 AI 提取姓名、日期和工作内容。
- Excel 写入：把 AI 返回的结构化结果写入 `work26.xlsx`。
- Excel 预览：在程序右侧直接查看和编辑当前表格内容。
- 自动保存：表格里修改单元格后会写回 Excel。
- 添加日期：可以自动追加未来一周日期列。
- 隐藏历史列：隐藏今天之前的日期列，让界面更聚焦。
- 今日无任务人员：根据今日日期列检查哪些人员还没有填写工作内容。
- API 可用性测试：支持批量测试配置的 API 地址、模型和响应速度。
- 辅助脚本：`nowork.py` 可在命令行查看今日无任务人员，`read_schedule.py` 可读取或写入指定日期安排。

## 适用场景

- 每日工作汇报整理
- 项目成员排班记录
- 从聊天记录中提取“谁、哪天、做什么”
- 统计当天未安排任务的人员
- 多个 AI 服务/API 的可用性测试

## Excel 模板

默认使用项目根目录的 `work26.xlsx`。

表格结构：

```text
第 1 行：表头
A 列：姓名
B 列及以后：日期，例如 6月4日（周四）
第 2 行开始：人员和工作内容
```

开源版本中的 `work26.xlsx` 已清空第 2 行开始的所有数据。你可以在 A 列填入自己的人员名单，再让程序写入每日工作内容。

## API 配置

程序运行时会在本地生成 `api_config.json` 或 `api_configs.json`，用于保存你的 API 地址、模型名和 API Key。这些文件已被 `.gitignore` 排除，不会提交到 GitHub。

可以参考 `api_config.example.json`：

```json
[
  {
    "alias": "example",
    "api_key": "sk-your-api-key",
    "api_url": "https://api.example.com/v1",
    "name": "your-model-name"
  }
]
```

请不要把真实 API Key、Token、Cookie、聊天记录或个人排班数据提交到仓库。

## 安装依赖

```powershell
pip install -r requirements.txt
```

如果国内网络安装较慢，可以使用镜像源：

```powershell
pip install -r requirements.txt -i https://mirrors.aliyun.com/pypi/simple/ --trusted-host mirrors.aliyun.com
```

## 启动方式

直接运行主程序：

```powershell
python work_reporter.py
```

也可以运行批处理：

```powershell
.\work26.bat
```

## 使用流程

1. 启动程序。
2. 在 API 管理里添加你的 API 地址、API Key 和模型名。
3. 在 `work26.xlsx` 的 A 列填入自己的人员名单。
4. 粘贴聊天记录到左侧输入框。
5. 点击“分析写入Excel”。
6. 检查 AI 返回内容和右侧 Excel 预览。
7. 必要时手动修改单元格，程序会自动保存。

## 自定义姓名映射

源码里的 `NAME_WECHAT_MAP` 只保留了示例：

```python
NAME_WECHAT_MAP = {
    "昵称A": "张三",
    "昵称B": "李四",
    "昵称C": "王五",
}
```

如果你的聊天记录里经常出现微信昵称，可以改成自己的映射关系。开源前请再次确认不要提交真实人员名单。

## 辅助脚本

查看今日无任务人员：

```powershell
python nowork.py
```

读取 Excel 人员或指定日期安排：

```powershell
python read_schedule.py --read
python read_schedule.py --col 2
```

## 项目结构

```text
.
├── work_reporter.py          # 主程序
├── work26.xlsx               # 空 Excel 模板
├── work26.bat                # Windows 快速启动脚本
├── nowork.py                 # 今日无任务人员命令行工具
├── read_schedule.py          # Excel 读取/写入辅助脚本
├── work_reporter.ico         # 程序图标
├── api_config.example.json   # API 配置示例
├── requirements.txt          # Python 依赖
├── README.md                 # 项目说明
└── LICENSE                   # 开源协议
```

## 开源清理说明

以下内容不适合上传 GitHub，已清理或加入 `.gitignore`：

- `api_config.json`
- `api_configs.json`
- `window_state.json`
- `__pycache__/`
- `build/`
- `dist/`
- `*.spec`
- `*.exe`
- `*.vbs`
- API 测试脚本和测试输出
- 聊天记录、对话记录、真实姓名名单
- 本地工作模式说明中包含的真实示例
- 本地截图或打包产物

## 打包说明

如果需要自行打包为 exe，可以使用 PyInstaller：

```powershell
pip install pyinstaller
pyinstaller --onefile --noconsole --icon=work_reporter.ico work_reporter.py
```

打包结果建议通过 GitHub Release 发布，不要直接提交到源码仓库。

## 注意事项

- AI 解析结果可能不完全准确，写入 Excel 后请人工检查。
- 表格中的姓名必须与 AI 返回的 `name` 字段一致，才能正确写入。
- 真实 API Key 请只保存在本地配置文件或环境变量中。
- 不要把真实聊天记录、人员名单或工作安排提交到公开仓库。

## License

本项目使用 MIT License，详见 [LICENSE](LICENSE)。
