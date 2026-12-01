# ADQC报告数据溯源审核助手 0.2.5 候选版

本项目保留 DeepSeek Harness 0.1.2-rc.1 的 Web UI、原生 Agent loop 和模型适配。本工具不是自动放行系统。

## 启动

先从样例创建本地接口配置。

```powershell
Copy-Item config/company.example.json config/company.json
```

编辑 `config/company.json`，填写实际接口地址 `base_url` 和 `api_key`，并核对 `api`、`models` 和 `default_model` 与接口提供方的设置一致。这个本地配置文件已被 Git 忽略。

首次启动会自动执行：

```powershell
npm ci
python -m pip install -r requirements.txt
```

随后双击 **START.cmd**，或运行 `npm start`。安装成功后会按 `package-lock.json` 和 `requirements.txt` 的指纹跳过重复安装。若自动安装失败，启动窗口会显示上述两条手工命令；修复 Node.js、Python、公司网络或代理后重新运行即可。

Web UI 输入框左下方提供“上传审核文件”，可直接选择最多六个 `.docx`/`.xlsx` 文件。文件保存到当前项目的 `workspace/input`，规范路径自动写入输入框；多文件仍会先让用户确认各文件角色。也可以继续手动提供路径。支持以下固定任务：

- 单报告：全面审核报告自身，包括正文、表格、双语和数据—描述—结论关系。
- 方案＋报告：只核验方案要求与报告执行偏差。
- 参考报告＋报告：只核验复制和对应内容差异。
- Excel＋报告：只核验报告结果、关键计算和相关结论对原始数据的可追溯性。
- 方案或参考报告可与最多五个 `.xlsx` 组合；方案与参考报告不可同时使用。

多来源任务会先显示拟定角色，得到用户明确确认后才解析。不同任务互不叠加报告全面自审。

## 处理方式

Word 一次解析生成 `report.md`、`tables.xlsx` 和 `document_map.json`；Markdown 保留正文顺序、真实表格、表题、脚注和图片占位。报告可容纳时完整读取，超出上下文时按真实检测项目和单表连续分页。

Excel 使用 `openpyxl` 只读扫描，不运行宏、外部链接或公式重算。小工作表只内联同时具备对象字段和结果字段的连续结果区；大型仪器明细只生成工作表目录和表头候选，由模型按任意或全部关键词定向定位原始行，再按明确行号读取复核窗口。没有区域评分、Top-N 排名、逐格证据对象或正常行登记。

固定计算直接引用解析表格的行列，支持差值、相对变化、比值/RRT、均值、明确约定的 SD/RSD、最小值、最大值和范围。参数不全的 R² 或约定不明的统计量不会猜测。

每个项目保存一次检查结果；无问题可空保存。全部项目完成后生成 `review.md` 和 `review.html`。最终回复会先摘要最优先修改项，再提供计数、未完成范围和 HTML 链接。

## 输出与回退

运行输出位于 `workspace/output/harness/<run_id>/`。主要文件包括 `light/report.md`、`light/tables.xlsx`、`light/document_map.json`、`light_state.json`、`review.md` 和 `review.html`。

浏览器链接仅在本机 Harness 服务运行时有效，永久结果是上述目录中的 `review.html`。

0.2.4 删除了现行分支中的旧 `review_open`、工作包和证据账本 Python 实现，避免工具混用。0.2.5 增加项目内 Web 上传插件、路径规范化和有界 Excel 定向查询。

未覆盖：非 `.xlsx` 原始数据、宏和外部链接执行、Excel 公式重算、图片内部视觉核查、完整页眉页脚/修订审核，以及参数不全的 R²。代码测试不能代替真实报告灰度验收。
