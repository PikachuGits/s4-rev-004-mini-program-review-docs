# S4-REV-004 — 会员空间平台 · 提审审核说明文档

ClawHunt 工单 **#3002** 的隔离交付：按任务需求编写「会员空间」微信小程序 1.0.0 首次提审的审核说明，包含可直接粘贴到后台字段的精简版、作为补充材料的详细版，以及提审信息速查表。

> **当前状态：V1.1-R1 交付复核稿（已推送 GitHub，未向 ClawHunt 提交）。** 本单验收标准 **AC1–AC3 已满足**，可交付客户复核。客户真实提审前需回填/确认「客户前置」3 项（服务类目、审核专用账号、最终 `app.json` 路径）及附录D的 7 项客户确认事项；这些是客户侧真实提审条件，**不纳入本单验收，也不影响本单交付**。

## 交付边界

任务书明确：本单依赖为「无（可先用接口桩或 mock）」，数据只用虚构测试数据，交付物为 Word/PDF/Excel 文档，验收标准是文档内容而非客户后台实际配置。因此：

- 文档按任务设定完成，满足 AC1–AC3 和本单范围要求；
- 客户未提供的真实类目、账号、`app.json` 统一标为「客户前置」；未实测的客户侧行为标为「客户确认」；
- 本稿不声称这些事项已与客户上线版本核验一致，也不把客户侧数据缺失写成本单未完成。

## 验收映射

| 验收标准（原文） | 文档落点 | 可复现验证 |
| --- | --- | --- |
| 1. 精简版不超过审核说明的字数限制 | 附录A、精简版 DOCX/PDF/TXT；197 字 ≤ 内部预控 200 字 | `tests/test_content.py::test_concise_within_200_and_has_required_elements`；`verify.py` 的「精简版不超过 200 字」 |
| 2. 写明需要登录的页面与原因 | 第 4 章「需要登录的页面与原因」表4，逐页列出会员中心、资源详情、需求发布、活动报名、消息、资料与设置，并说明未登录表现 | `verify.py` 检查详细版含该章节；表4 见详细版 PDF 第 5–6 页 |
| 3. 写明用户发布内容的审核机制 | 第 6 章：UGC 范围（表7）、先审后发流程（表8）、违规处置（表9）、举报与留痕（6.4）、微信 UGC 声明（表10）；`audit_desc` 184 字 | `tests/test_content.py::test_ugc_declaration_within_256_and_has_mechanism` |
| 本单范围：服务对象与主要功能 | 2.1、2.2 | 详细版 PDF 第 1–2 页 |
| 本单范围：会员认证流程 | 第 5 章表5、表6 | 详细版 PDF 第 6–7 页 |
| 本单范围：测试账号的使用方法 | 7.1 表11、7.2 表12 | 详细版 PDF 第 10–11 页 |
| 本单范围：各功能的访问路径 | 3.1 表1（16 个规划页面）、3.2 表2（14 条路径） | `tests/test_content.py::test_access_paths_exist_in_page_inventory` |
| 交付形式：Word、PDF 或 Excel | DOCX＋PDF＋XLSX 三种格式齐备 | `verify.py` 文件存在性与结构校验 |

## 交付物

| 文件 | 用途 | 规模 |
| --- | --- | --- |
| `docs/审核说明-精简版.docx` | 后台「版本描述／审核说明」字段，可复制 | 197 字（内部预控 ≤200） |
| `docs/审核说明-精简版.pdf` | 精简版打印／上传副本 | 1 页 |
| `docs/审核说明-详细版.docx` | 提审补充材料，含页面、登录、认证、UGC 与客户确认清单 | 41 个标题、23 张表、3 个分节 |
| `docs/审核说明-详细版.pdf` | 详细版只读副本，带目录与页码 | 21 页（封面 1＋目录 2＋正文 18） |
| `docs/审核说明-精简版.txt` | 纯文本，直接粘贴到后台输入框 | 197 字 |
| `docs/提审信息速查表.xlsx` | 提审填写、测试账号、页面路径、UGC 声明、字数校验、提审前核验 | 6 个工作表 |
| `evidence/verification-report.txt` | 交付包自动结构/字数/凭据校验，以及本单 AC 与客户侧前置的分层状态 | 自动校验 51 项；AC1–AC3 PASS；客户前置另列 |

## 客户真实提审前置（不纳入本单）

客户侧 **3 项前置**：服务类目、审核专用账号、最终 `app.json` 路径审计。客户侧 **7 项确认**：登录与权限、会员认证时限与次数、UGC 机审接口、人工审核团队与时限、举报与申诉、隐私与注销、数据留存。表15客户提审前自查另列 11 项，其中 9 项为客户侧（含首页可达、无强制登录、退出入口、UGC 先审后发、隐私一致、无境外传输），2 项由本单完成（版本描述字数、文档凭据合规）。

最终 `app.json` 取得后执行：

```bash
.venv/bin/python scripts/check_app_json.py /path/to/final/app.json
```

该脚本只检查 16 条规划路径是否已在 `app.json` 注册，不证明页面存在、可打开或登录权限正确；客户仍需逐页真机体验。

## 字数口径

- **精简版：197 字**，按**内部预控上限 200 字**控制；197 ≤ 200，本单 AC1 通过。
- **UGC 声明 `audit_desc`：184 字**，官方上限 **256 字**。
- **复审备注 `feedback_info`：91 字**，官方上限 **200 字**，**仅在上个版本被驳回后使用**；首次提审不使用该字段，审核备注留空。
- 统计口径为非空白字符，标点计 1 字；三个字段均写入详细版附录B并由 `scripts/verify.py` 复核。

## 运行与复现

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
./scripts/build.sh
```

`build.sh` 依次执行：生成 6 个交付文件 → 运行内容测试 → 运行包内结构/字数/凭据校验，输出 `evidence/build-log.txt`、`evidence/test-output.txt`、`evidence/verify-output.txt` 与 `evidence/verification-report.txt`。报告把「本单 AC1–AC3」与「客户真实提审前置」分开，不把客户侧事项计为本单失败。

单独执行：

```bash
.venv/bin/python src/build_docs.py   # 重建 docs/ 下 6 个文件
.venv/bin/python -m pytest           # 内容层单元测试
.venv/bin/python scripts/verify.py   # 交付包结构、字数与凭据校验
.venv/bin/python scripts/check_app_json.py /path/to/final/app.json  # 客户最终路由清单比对
```

## 目录结构

```
src/content.py       单一内容源（精简版、详细版块、表格、字段口径、客户确认清单）
src/build_docs.py    DOCX / PDF / XLSX 排版与生成
tests/test_content.py 字数、要素、路径解析、凭据与客户前置口径测试
scripts/verify.py    交付物结构、凭据与摘要校验，输出 AC 与客户前置分层状态
scripts/check_app_json.py 只读核对客户最终 app.json 是否注册 16 条规划路径
scripts/build.sh     一键重建＋测试＋校验
docs/                6 个交付文件（DOCX×2、PDF×2、XLSX、TXT）
evidence/            构建与校验证据
```

## 口径与假设

- **页面路径**：16 条均为 1.0.0 规划路径。本单未获得客户最终 `app.json`，表1统一标为「规划路径」，不声称已注册。客户真实提审前用最终 `app.json` 运行 `scripts/check_app_json.py` 并逐页真机打开；三个需求页规划路径为 `pages/demand/publish`、`pages/demand/auditing`、`pages/demand/mine`（不带 `/index`）。
- **测试账号**：公开仓库不写入完整手机号、密码与固定验证码；由客户在微信后台「测试账号」栏配置并真机实测，审核结束后停用并轮换。
- **登录与行为**：登录页、权限跳转、认证时限、UGC 机审、人工审核时限、举报处置、隐私与注销、保存期限等为产品设计口径；本稿不声称已与客户上线版本核验一致，客户按附录D确认。
- **服务类目**：本文档只写审核说明，不代为选择类目；以客户后台已选类目为准，客户提审前回填。
- **功能边界**：1.0.0 不含在线支付、电子合同、即时聊天、图片/视频上传、直播与在线交易撮合；用户发布内容仅文本。
- **客户信息**：全文以「会员空间」代称，不含客户名称、真实域名、真实联系方式。

## 本次校验结果

- 内容测试：由 `evidence/test-output.txt` 记录本地复跑结果。
- 交付包结构/字数/凭据校验：由 `evidence/verification-report.txt` 记录；自动项通过代表包内一致，不代表客户后台已配置。
- **本单交付验收：AC1–AC3 PASS**；客户真实提审前置 3 项、附录D客户确认 7 项、表15客户自查 9 项另列，不纳入本单。
- 详细版 PDF：21 页；精简版 PDF：1 页。
- 公开交付物扫描不含完整手机号、密码与固定验证码。

## 数据与保密

仅使用虚构主体与虚构测试数据；不包含真实个人信息、真实企业信息、客户名称、密钥或凭据。测试账号的完整凭据不进入仓库，由客户在微信后台单独配置。文档仅用于本工单交付与平台审核。

## 参考依据

1. 微信开放文档《提交代码审核》：`feedback_info` 至多 200 字，且仅上个版本被驳回时可用；`ugc_declare.audit_desc` 不超过 256 字。  
   https://developers.weixin.qq.com/doc/oplatform/openApi/miniprogram-management/code-management/api_submitaudit.html
2. 微信开放社区《小程序 MP 管理后台-提交小程序版本审核操作指引》：版本描述、测试账号与提交审核流程。  
   https://developers.weixin.qq.com/community/operate/doc/0000ce04ce4618fb07b38f1e466809
3. 微信开放文档《微信小程序平台常见拒绝情形》：用户隐私、账户系统退出选项等。  
   https://developers.weixin.qq.com/miniprogram/product/reject
4. 微信开放文档《微信小程序平台运营规范》。  
   https://developers.weixin.qq.com/miniprogram/product/

以上文档访问日期均为 2026-12-09。

## 版本记录

| 版本 | 日期 | 说明 |
| --- | --- | --- |
| V1.0 | 2026-12-09 | 首次交付：精简版 198 字、详细版 18 页、速查表与校验证据 |
| V1.1 | 2026-12-09 | 按复审意见修订：首次提审备注留空、服务类目改客户回填、路径改规划标记、移除公开凭据、200 字改内部预控、补功能组映射与客户确认清单；未向平台提交 |
| V1.1-R1（已推送） | 2026-12-09 | 交付复核稿：AC1–AC3 PASS；16 条统一标规划路径；报告分层为本单 AC 与客户前置；已推送 GitHub |
