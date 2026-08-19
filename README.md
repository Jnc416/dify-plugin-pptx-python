# Dify 插件：PPT Python 操作工具（pptx-python-tool）

在 Dify 工作流中用 **Python 代码（python-pptx）** 操作 `.pptx` 文件，支持改文字、增删幻灯片、移动缩放形状、插图、插表格、加页码等常用功能，输出修改后的 PPT 文件。

> 版本：v0.1.0 ｜ 兼容 Dify 1.16.x ｜ python-pptx 1.0.2

## 特性

- 🧩 **工作流自定义工具**：作为工具节点直接插入 Dify 工作流
- 📝 **代码即操作**：输入一段 Python 代码 + 一个 PPT 文件，代码操作 `prs`（Presentation 对象），输出修改后的文件
- 🗂️ **格式兼容**：`.pptx` 为 OOXML 国际标准格式，WPS / Microsoft PowerPoint 均可直接打开
- 🤖 **AI 友好**：配合 LLM 节点可自动生成操作代码（见 [`docs/生成PPT操作代码-提示词.md`](docs/生成PPT操作代码-提示词.md)）
- 🔒 **无需外部依赖**：纯 Python 实现，运行在插件容器内，不依赖 Windows / Office / WPS

## 安装

1. 下载 Release 中的 [`pptx_python_tool-v0.1.0.difypkg`](release/pptx_python_tool-v0.1.0.difypkg)
2. Dify → **插件 → 安装插件 → 通过本地文件安装** → 上传
3. 安装完成后，插件列表出现 **PPT Python 操作**（provider: `pptx_python`）

> 本环境 `FORCE_VERIFYING_SIGNATURE=false`，未签名包可直接安装；如你的环境开启了强制签名校验，需参考 [`dify-plugin-kimi-code`](https://github.com/Jnc416/dify-plugin-kimi-code) 的签名方案或关闭该校验开关。

## 工作流使用方式

工具节点 **PPT Python 操作** 有两个输入：

| 参数 | 类型 | 说明 |
|---|---|---|
| `python_code` | string | 使用 python-pptx 的 Python 代码，直接操作 `prs` 对象，无需手动保存 |
| `ppt_file` | file | 需要修改的 `.pptx` 文件 |

工具返回：修改后的 `.pptx` 文件（blob）+ 执行结果文本。

### 典型工作流编排

```
[开始] 用户输入需求 + 上传 PPT
   ↓
[LLM 节点] 根据需求生成 python-pptx 代码   ← 使用 docs/生成PPT操作代码-提示词.md
   ↓
[工具节点] PPT Python 操作（python_code + ppt_file）
   ↓
[结束] 输出修改后的 PPT 文件
```

> 关键一步：**LLM 节点负责"翻译需求 → 生成代码"**，工具节点负责"执行"。LLM 节点的提示词请直接使用 [`docs/生成PPT操作代码-提示词.md`](docs/生成PPT操作代码-提示词.md)（可作为知识库文档或 system prompt）。

## 代码示例

**示例 1：修改所有文字并统一字号颜色**

```python
from pptx.util import Pt
from pptx.dml.color import RGBColor

for slide in prs.slides:
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(32)
                    r.font.color.rgb = RGBColor(255, 0, 0)
```

**示例 2：新增一页并添加文本框**

```python
from pptx.util import Inches, Pt

slide = prs.slides.add_slide(prs.slide_layouts[5])  # 5 = blank 版式
tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1.5))
tb.text_frame.text = "结尾页"
tb.text_frame.paragraphs[0].font.size = Pt(28)
```

**示例 3：每页右下角加页码**

```python
from pptx.util import Inches, Pt

for i, slide in enumerate(prs.slides, start=1):
    tb = slide.shapes.add_textbox(Inches(9), Inches(6.8), Inches(1), Inches(0.4))
    tb.text_frame.text = str(i)
```

**示例 4：删除第 3 页**

```python
idx = 2  # 0-based
rId = prs.slides._sldIdLst[idx].rId
prs.part.drop_rel(rId)
del prs.slides._sldIdLst[idx]
```

**示例 5：插入本地图片（先下载到 /tmp）**

```python
from pptx.util import Inches
import urllib.request

urllib.request.urlretrieve("https://example.com/logo.png", "/tmp/logo.png")
slide = prs.slides[0]
slide.shapes.add_picture("/tmp/logo.png", Inches(0.5), Inches(0.5), width=Inches(2))
```

更多 API 速查与完整代码规范见 [`docs/生成PPT操作代码-提示词.md`](docs/生成PPT操作代码-提示词.md)。

## 常见问题

| 问题 | 说明 |
|---|---|
| 不支持 `.ppt` 旧格式 | 仅支持 `.pptx`，旧格式请先用 PowerPoint/WPS 另存为 `.pptx` |
| 不支持动画、母版改动 | python-pptx 的能力边界：文本/形状/图片/表格/图表数据等，不含动画时间线与母版深度编辑 |
| 修改字体不生效 | 若文本由多 run 组成，需遍历 `paragraphs[i].runs` 逐个设置；仅设 `text_frame.text` 会丢失原有样式 |
| 输出文件中文名 | 工具返回的文件名为 `modified.pptx`，下载后可自行重命名 |

## 开发与打包

```bash
# 目录结构
#   manifest.yaml          插件清单
#   main.py                插件入口
#   requirements.txt       依赖（含 python-pptx）
#   provider/              provider 声明与实现
#   tools/                 工具声明（yaml）与实现（run_pptx.py）
#   _assets/               图标

# 打包（与官方 .difypkg 结构一致：无顶层目录的 zip）
cd plugin && zip -r -D ../release/pptx_python_tool-v0.1.0.difypkg . -x "*.pyc" -x "*__pycache__*"
```

## 许可

Apache-2.0 风格开源协议，仅供学习交流，与 Dify 官方插件一致。
