# 接入公司 DeepSeek Harness

本项目以锁定的 DSH `0.1.2-rc.1` 为验收基线。CDMO 使用宿主的 Agent loop、模型和登录态。企业 Web 与连接同一企业 Web 地址的桌面客户端共用上传入口和看板。

## 安装运行文件

1. 将发布包解压到宿主可读取的目录。以下示例使用 `C:/apps/cdmo`。在该目录运行 `npm ci`。使用部署时的 Python 环境安装 `python -m pip install -r requirements.txt`。必需依赖为 `python-docx`、`lxml` 和 `openpyxl`。可选安装 `python -m pip install "python-pptx>=1.0,<2" "Pillow>=10"`。缺少 `python-pptx` 时，SOP 会通过 OOXML 关系读取 PPT 页序、表格和备注。Pillow 用于 Review 的图片处理。
2. 为 DSH 服务进程配置作用域内的环境变量。令它对 `CDMO_WORKSPACE_ROOT` 下的 `workspace/input`、`workspace/templates/sop`、`workspace/uploads/sop` 和 `workspace/output` 有所需的读写权限。所有角色路径以同一个根目录解析。
3. 在宿主 Web profile 的顶层插件树加载上传插件。它通过同目录的 `package.json` 为 DSH 会话输入框加载客户端模块。保留宿主现有的 `webServer`、`connection` 和模型设置。

追加到现有 Web profile patch 的例子

```yaml
- insert:
    - id: adqc-upload
      name: 'file:///C:/apps/cdmo/extensions/adqc-upload/index.mjs'
- id: agent-presets
  config:
    default: cdmo-review
```

## 注册会话 Preset

1. 将 `config/presets/cdmo-review/preset.yml` 和 `agent.cordis.yml` 复制到宿主已启用的 Agent Preset 目录。标准本机 profile 使用 `DSH_HOME/.agent-presets/cdmo-review/`。公司集中管理时使用其配置树挂载的同名目录。
2. 在 `agent.cordis.yml` 中将 `__CDMO_EXTENSION__` 替换为 `file:///C:/apps/cdmo/extensions/cdmo-review/index.mjs`。将 persona 的占位值改为与文件同级的 `instructions.txt` 完整内容，使用 YAML `text: |-` 多行配置。原有 compaction 项按该文件保留。
3. `cdmo-review` 会注册 Review 工具与六个 `sop_*` 工具。这个 Preset 加载该入口一次即可。仅提供 SOP 的独立 Preset 可将同一插件项指向 `extensions/cdmo-sop/index.mjs`。
4. 由企业服务管理器用既有 profile 启动或重载宿主。打开会话并选择 `CDMO 自主审核`。上传 SOP 任务时点“上传审核文件” → “生成 SOP/R01”，选择报告、主 SOP 空模板、可选 R01 及 PPT，核对自动填入的角色后发送。AD 报告和模板保存在按角色隔离的 `workspace/uploads/sop/`。遇到中断，在原会话发送“恢复 SOP”及运行 ID。

Preset 中的插件项示例

```yaml
- id: cdmo-review-tools
  name: 'file:///C:/apps/cdmo/extensions/cdmo-review/index.mjs'
  config:
    workspaceRoot: 'D:/dsh-data/cdmo'
    python: 'D:/dsh-python/Scripts/python.exe'
    rulesPath: 'D:/dsh-data/config/sop-rules.json'
    autoOpen: false
```

## Web、桌面与反向代理

- 将 `/adqc/upload` 和 `/cdmo-sop/` 与 DSH Web UI 部署在同一公开来源。SOP 状态、SSE 与下载同时校验宿主连接和运行令牌。SSE 需允许长连接并关闭代理缓冲。
- 服务带前缀时，将看板的外部前缀配置到 `CDMO_SOP_PUBLIC_BASE_URL`，由代理向 DSH 转发去掉外部前缀后的 `/cdmo-sop/…`。例如配置 `https://harness.example.com/dsh`，看板链接为该地址加 `/cdmo-sop/`。上传插件使用宿主同源的 `/adqc/upload`，由代理同时映射该路由。
- 连接企业 Web 地址的桌面客户端使用同一站点和登录态，保留与 Web 相同的上传和看板路径。纯本地、没有 HTTP 宿主的桌面或 CLI 仍可挂载 Agent 插件并传入工作区内的明确文件路径。此时 SOP 看板按需绑定到本机随机端口，工具返回链接。上传按钮由启用了上传插件的 DSH Web 会话提供。
- 草稿生成后，看板提供主 SOP、可选 R01 和离线 HTML 下载。离线 HTML 可用本地浏览器直接打开。已有 `run_id` 从原会话恢复时会重新取得看板链接。

## 配置项

| 环境变量 | 对应插件选项 | 用途及默认值 |
| --- | --- | --- |
| `CDMO_WORKSPACE_ROOT` | `workspaceRoot` | 共用数据根，默认解包项目目录。使用选项时，在上传插件和 Preset 中填写同一值 |
| `CDMO_PYTHON` | `python` | Review 和 SOP worker 的 Python 解释器，默认 `python` |
| `CDMO_SOP_RULES_PATH` | `rulesPath` | 自定义项目号、文号和方法定义，默认随包的 `config/sop-rules.json` |
| `CDMO_SOP_AUTO_OPEN_BROWSER` | `autoOpen` | 默认关闭。设置为 `1` 后在首次取得绝对看板 URL 时打开浏览器 |
| `CDMO_SOP_PUBLIC_BASE_URL` | `publicBaseURL` | 宿主公开地址和部署前缀，默认返回同源路径 |
| `CDMO_SOP_CALLS` | `maxCalls` | 每轮 SOP 允许的工具调用上限，默认 300 |
| `CDMO_SOP_SECONDS` | `maxSeconds` | 每轮 SOP 工具调用和自动续推的时间上限，默认 1200 秒 |

## 健康检查

依赖安装后，在解包目录运行一条命令。它使用临时目录和合成 Word/PPT，直接调用六个工具并检查双文档、SSE、断点恢复及离线 HTML。该命令无需 API 密钥或模型额度。

```powershell
node scripts/e2e_sop_dry_run.mjs
```

部署后在企业 Web 打开上传弹窗确认选项存在。用企业登录态打开一次草稿看板，确认可收到事件并下载产物；桌面客户端以同一企业地址复核这两个操作。
