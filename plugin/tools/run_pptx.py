import os
import tempfile
import traceback
from collections.abc import Generator

from dify_plugin import Tool
from dify_plugin.entities.tool import ToolInvokeMessage
from dify_plugin.file.file import File


class RunPptxTool(Tool):
    def _to_file(self, raw: object) -> File | None:
        """daemon may pass the file parameter as a dict or a File entity."""
        if isinstance(raw, File):
            return raw
        if isinstance(raw, dict):
            fields = {
                k: v for k, v in raw.items() if k in File.model_fields
            }
            try:
                return File(**fields)
            except Exception:
                return None
        return None

    def _invoke(
        self, tool_parameters: dict
    ) -> Generator[ToolInvokeMessage, None, None]:
        code: str = tool_parameters.get("python_code") or ""
        ppt_file = self._to_file(tool_parameters.get("ppt_file"))

        if ppt_file is None:
            yield self.create_text_message("错误: 缺少 PPT 文件参数")
            return

        if not code.strip():
            yield self.create_text_message("错误: 缺少 Python 代码")
            return

        input_name = ppt_file.filename or "input.pptx"
        if not input_name.lower().endswith(".pptx"):
            yield self.create_text_message(
                f"错误: 仅支持 .pptx 文件，收到文件: {input_name}"
            )
            return

        # 1. download the uploaded file
        try:
            input_bytes = ppt_file.blob
        except Exception as e:
            yield self.create_text_message(f"错误: 无法读取上传的文件: {type(e).__name__}: {e}")
            return

        tmpdir = tempfile.mkdtemp(prefix="pptx_tool_")
        input_path = os.path.join(tmpdir, "input.pptx")
        output_path = os.path.join(tmpdir, "output.pptx")

        try:
            with open(input_path, "wb") as f:
                f.write(input_bytes)

            # 2. run user code against the presentation
            from pptx import Presentation

            prs = Presentation(input_path)

            namespace = {
                "prs": prs,
                "pptx": __import__("pptx"),
                "slide_width": prs.slide_width,
                "slide_height": prs.slide_height,
            }
            # include a few convenience imports as well
            try:
                from pptx.util import Inches, Pt, Emu, Cm  # noqa: F401
                from pptx.dml.color import RGBColor  # noqa: F401

                namespace.update(
                    {
                        "Inches": Inches,
                        "Pt": Pt,
                        "Emu": Emu,
                        "Cm": Cm,
                        "RGBColor": RGBColor,
                    }
                )
            except Exception:
                pass

            exec(compile(code, "<user_pptx_code>", "exec"), namespace)

            prs.save(output_path)
        except Exception as e:
            tb = traceback.format_exc()
            detail = tb[-3000:]
            yield self.create_text_message(
                f"❌ 执行失败: {type(e).__name__}: {e}\n\n{detail}"
            )
            return

        # 3. return the modified file
        try:
            with open(output_path, "rb") as f:
                blob = f.read()
        except Exception as e:
            yield self.create_text_message(f"错误: 输出文件读取失败: {type(e).__name__}: {e}")
            return

        if not blob:
            yield self.create_text_message("错误: 输出文件为空")
            return

        yield self.create_text_message(
            f"✅ 修改成功，输出文件 {len(blob)} 字节（{input_name}）"
        )
        yield self.create_blob_message(
            blob, meta={"filename": "modified.pptx"}
        )
