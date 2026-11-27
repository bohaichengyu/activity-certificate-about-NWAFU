# 引擎接口契约（冻结版 v1）

> 界面层（`cert_gen/gui/`）与测试层（`tests/`）**只允许**通过本文件描述的接口使用引擎。
> 引擎实现位于 `cert_gen/engine/`，由 Lead 维护，其他人不要改动该目录。

## 1. 数据结构（`cert_gen.engine.model`）

```python
from cert_gen.engine import CertData, Group, Person, GROUP_TITLES

GROUP_TITLES  # ["组织人员", "工作人员", "参与人员"]  模版里的固定顺序

p = Person(name="张三", college="信息学院", major_class="计算机类2601", sid="2026000012")

g = Group(title="工作人员", people=[p])

d = CertData(
    club="计算机技术服务协会",        # 社团全称
    activity="人工智能赋能下的人机互动实践",  # 活动全称
    start_date="2026-11-10",         # 开始日期 YYYY-MM-DD
    end_date="2026-11-24",           # 结束日期 YYYY-MM-DD
    purpose="通过部署和调试聊天机器人，锻炼同学们运用人工智能开展项目管理与部署的能力",  # 目的，不带句号
    work_items="节目编排、场地布置、物资筹备、现场值守、秩序维护、宣传推送、后勤保障",      # 可空=用模版默认
    leaders="张明远、李思远、王浩然",    # 正文点名代表，可空
    groups=[g],
    issue_date="2026-11-26",         # 落款日期 YYYY-MM-DD
    warnings=[],                     # 解析时的提示，只读展示
    source_path=r"C:\xxx\活动.docx",
)
```

要点：
- 日期一律 `YYYY-MM-DD` 字符串，空串表示未填。
- `CertData.total_people()` 返回总人数；`group(title)` / `ensure_group(title)` 是便捷方法。
- `groups` 里可以只有 1~3 个分组；顺序由界面自行维护，渲染时按 `GROUP_TITLES` 归位。

## 2. 函数（`cert_gen.engine`）

| 函数 | 说明 | 失败方式 |
|---|---|---|
| `parse_source(path: str) -> CertData` | 解析 .docx 源文件，尽力识别字段与名单；识别不到的留空并写 `warnings` | 文件不存在/打不开 → `CertError` |
| `validate(data: CertData) -> list[str]` | 生成前体检，返回中文问题列表；空列表表示可生成 | 不抛异常 |
| `render(data, out_path, template_path=None) -> str` | 复制模板并填充，返回实际输出文件路径 | 模板缺失/写盘失败 → `CertError` |
| `export_pdf(docx_path, pdf_path=None) -> str` | 调本机 Word 导出 PDF，返回 PDF 路径 | 无 Word/失败/超时(60s) → `CertError` |
| `default_template_path() -> str` | 内置模板绝对路径 | 找不到 → `FileNotFoundError` |
| `load_settings() -> dict` / `save_settings(dict)` | 读写配置（排序开关、学院顺序、上次目录、auto_pdf） | 静默失败 |

`CertError` 的消息**已经是可以直接展示给用户的中文**，界面不要包一层“未知错误”。

> 内部模块一律以 `_` 开头（`_extract` / `_render` / `_validate` / `_pdf` / `_settings` / `_paths` / `_textutil`），
> 用来避免子模块名和 `cert_gen.engine.render` 这类**公共函数名撞车**（同名子模块被导入后会把包属性覆盖成 module，
> 之后 `from cert_gen.engine import render` 拿到的是 module 而不是函数）。请只使用上面的公共 API。

> `render()` 会读取设置：当 `sort_people=True` 且 `college_order` 非空时，自动按
> 「学院清单顺序 → 先本科后硕博 → 年级低到高」排序后再填表（默认关闭，不影响原有顺序）。

## 3. 配置项（`load_settings()` 返回的键）

```python
{
  "auto_pdf": False,            # 生成后用本机 Word 导出 PDF（依赖 Word，默认关闭）
  "sort_people": False,         # 是否按学院顺序 + 年级排序
  "college_order": [ ... ],     # 学院顺序清单，字符串列表
  "last_input_dir": "",
  "last_output_dir": "",
}
```

> 本机没有 Microsoft Word（或 Word 无法自动化启动）时，`export_pdf()` 会在约 10~60 秒内抛
> 中文 `CertError`。界面必须在后台线程里调用它，失败只提示，不能影响已经生成的 .docx。

## 4. 界面必须实现的功能（验收口径）

1. **输入**：选择 `.docx` 源文件 → 自动识别 → 表单回填；也支持不选源文件直接手动填写。
2. **基本信息**：社团全称、活动名称、开始/结束日期、活动目的、代表姓名、工作内容、落款日期。
   - 日期用 `YYYY-MM-DD` 文本输入或选择器，界面显示可带“年月日”，传给引擎必须是 `YYYY-MM-DD`。
3. **名单编辑**：分组（组织人员/工作人员/参与人员，可只有其中几个）内增删改人员；
   表格列为 学院/专业班级/姓名/学号；支持上下移动；支持从源文件重新识别覆盖。
4. **校验提示**：点“生成”前调用 `validate()`，有问题要清楚列出，允许用户仍然生成（二次确认）。
5. **生成**：输出 `.docx`；勾选后同时导出 PDF（`export_pdf` 失败要提示可手动转，且不影响 docx 已生成）。
6. **生成后**：可“打开文件”“打开所在文件夹”，显示人数与输出路径。
7. **设置**：排序开关、学院顺序清单（每行一个）、自动导出 PDF，持久化到 `save_settings`。
8. **健壮性**：识别失败、源文件损坏、输出被 Word 占用等情况给出中文提示，不能崩溃/卡死。
9. **命令行**（无界面也要能跑）：
   `程序.exe --input 源.docx --output 输出.docx [--template 模板.docx] [--pdf] [--no-gui]`
   无参数启动 → 打开界面。

## 5. 界面自测方法（引擎未就绪时）

```python
from tests.demo_data import demo_cert
data = demo_cert()     # 一份 5 人的完整数据
```

界面里所有“读取引擎”的地方都应该能在没有源文件时用这份数据正常工作。
