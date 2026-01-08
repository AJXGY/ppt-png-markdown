import os
import platform
import queue
import shutil
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from tkinter import END, BOTH, DISABLED, NORMAL, StringVar, Tk, Text, ttk, filedialog, messagebox

from pptx import Presentation


@dataclass
class SlideNote:
    index: int
    title: str
    bullets: list


class ConverterApp:
    def __init__(self, root: Tk) -> None:
        self.root = root
        self.root.title("PPT -> Markdown 笔记")
        self.root.geometry("680x420")

        self.file_path = StringVar()
        self.log_queue = queue.Queue()
        self.progress_var = StringVar(value="0/0")

        self._build_ui()
        self._poll_log()

    def _build_ui(self) -> None:
        padding = {"padx": 12, "pady": 8}

        top = ttk.Frame(self.root)
        top.pack(fill="x", **padding)

        ttk.Label(top, text="PPT 文件:").pack(side="left")
        self.path_entry = ttk.Entry(top, textvariable=self.file_path, width=60)
        self.path_entry.pack(side="left", padx=6, fill="x", expand=True)

        ttk.Button(top, text="选择文件", command=self.pick_file).pack(side="left")

        self.progress = ttk.Progressbar(self.root, length=500, mode="determinate")
        self.progress.pack(fill="x", **padding)

        self.progress_label = ttk.Label(self.root, textvariable=self.progress_var)
        self.progress_label.pack(**padding)

        log_frame = ttk.Frame(self.root)
        log_frame.pack(fill=BOTH, expand=True, **padding)

        self.log_text = Text(log_frame, height=12, state=DISABLED)
        self.log_text.pack(fill=BOTH, expand=True)

        bottom = ttk.Frame(self.root)
        bottom.pack(fill="x", **padding)

        self.run_button = ttk.Button(bottom, text="开始转换", command=self.start)
        self.run_button.pack(side="right")

        if hasattr(self.root, "drop_target_register"):
            self.path_entry.drop_target_register("DND_Files")
            self.path_entry.dnd_bind("<<Drop>>", self._on_drop)

    def _on_drop(self, event) -> None:
        path = event.data.strip()
        if path.startswith("{") and path.endswith("}"):
            path = path[1:-1]
        if path.lower().endswith((".pptx", ".ppt")):
            self.file_path.set(path)
            self._log("已拖拽选择文件: %s" % path)
        else:
            messagebox.showwarning("提示", "仅支持 PPT/PPTX 文件")

    def pick_file(self) -> None:
        path = filedialog.askopenfilename(
            title="选择 PPT 文件",
            filetypes=[("PowerPoint", "*.pptx *.ppt")],
        )
        if path:
            self.file_path.set(path)

    def start(self) -> None:
        path = self.file_path.get().strip()
        if not path:
            messagebox.showwarning("提示", "请先选择 PPT/PPTX 文件")
            return
        if not os.path.isfile(path):
            messagebox.showerror("错误", "文件不存在")
            return

        self.run_button.config(state=DISABLED)
        self.progress["value"] = 0
        self.progress_var.set("0/0")
        self._log("开始处理...")

        worker = threading.Thread(target=self._run_convert, args=(path,), daemon=True)
        worker.start()

    def _run_convert(self, path: str) -> None:
        try:
            output_dir = Path(path).with_suffix("")
            output_dir.mkdir(exist_ok=True)

            source_path = Path(path)
            pptx_path = ensure_pptx(source_path, output_dir, self._log)
            notes = extract_text(pptx_path)
            total = len(notes)
            self._set_progress_total(total)

            self._log("导出图片...")
            export_images(pptx_path, output_dir, total, self._log, self._set_progress_index)

            self._log("生成 Markdown...")
            write_markdown(output_dir, notes)

            self._log("完成！输出目录: %s" % output_dir)
        except Exception as exc:
            self._log("失败: %s" % exc)
            messagebox.showerror("错误", str(exc))
        finally:
            self.run_button.config(state=NORMAL)

    def _log(self, message: str) -> None:
        self.log_queue.put(message)

    def _poll_log(self) -> None:
        while True:
            try:
                message = self.log_queue.get_nowait()
            except queue.Empty:
                break
            self.log_text.config(state=NORMAL)
            self.log_text.insert(END, message + "\n")
            self.log_text.see(END)
            self.log_text.config(state=DISABLED)
        self.root.after(200, self._poll_log)

    def _set_progress_total(self, total: int) -> None:
        self.progress["maximum"] = max(total, 1)
        self.progress_var.set("0/%d" % total)

    def _set_progress_index(self, index: int, total: int) -> None:
        self.progress["value"] = index
        self.progress_var.set("%d/%d" % (index, total))


def extract_text(pptx_path: Path) -> list:
    presentation = Presentation(str(pptx_path))
    notes = []
    for idx, slide in enumerate(presentation.slides, start=1):
        title = ""
        bullets = []
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            text = shape.text.strip()
            if not text:
                continue
            if shape == slide.shapes.title:
                title = text
                continue
            for paragraph in shape.text_frame.paragraphs:
                clean = paragraph.text.strip()
                if clean:
                    bullets.append(clean)
        notes.append(SlideNote(index=idx, title=title, bullets=bullets))
    return notes


def ensure_pptx(source_path: Path, output_dir: Path, log_cb) -> Path:
    suffix = source_path.suffix.lower()
    if suffix == ".pptx":
        return source_path
    if suffix != ".ppt":
        raise RuntimeError("仅支持 PPT/PPTX 文件")

    log_cb("检测到 .ppt，正在转换为 .pptx...")
    system = platform.system().lower()
    if system == "windows":
        try:
            return convert_ppt_to_pptx_windows(source_path, output_dir)
        except Exception:
            log_cb("PowerPoint 转换失败，尝试 LibreOffice...")
            return convert_ppt_to_pptx_libreoffice(source_path, output_dir)

    return convert_ppt_to_pptx_libreoffice(source_path, output_dir)


def convert_ppt_to_pptx_windows(ppt_path: Path, output_dir: Path) -> Path:
    try:
        import comtypes.client
    except ImportError as exc:
        raise RuntimeError("未安装 comtypes，请执行: pip install comtypes") from exc

    pptx_path = output_dir / (ppt_path.stem + ".pptx")
    powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
    powerpoint.Visible = 1
    try:
        presentation = powerpoint.Presentations.Open(str(ppt_path), WithWindow=False)
        try:
            presentation.SaveAs(str(pptx_path), 24)
        finally:
            presentation.Close()
    finally:
        powerpoint.Quit()

    if not pptx_path.exists():
        raise RuntimeError("PPT 转 PPTX 失败")
    return pptx_path


def convert_ppt_to_pptx_libreoffice(ppt_path: Path, output_dir: Path) -> Path:
    import subprocess

    pptx_path = output_dir / (ppt_path.stem + ".pptx")
    command = [
        find_soffice(),
        "--headless",
        "--convert-to",
        "pptx",
        "--outdir",
        str(output_dir),
        str(ppt_path),
    ]
    try:
        subprocess.run(command, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except FileNotFoundError as exc:
        raise RuntimeError("未找到 LibreOffice，请安装后确保 soffice 可用") from exc
    except subprocess.CalledProcessError as exc:
        raise RuntimeError("LibreOffice 转换失败") from exc

    if not pptx_path.exists():
        raise RuntimeError("PPT 转 PPTX 失败")
    return pptx_path


def find_soffice() -> str:
    candidates = [
        shutil.which("soffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
    ]
    for path in candidates:
        if path and Path(path).exists():
            return str(path)
    raise RuntimeError("未找到 LibreOffice，请安装后确保 soffice 可用")


def find_poppler() -> str:
    candidates = [
        shutil.which("pdftoppm"),
        "/opt/homebrew/bin/pdftoppm",
        "/usr/local/bin/pdftoppm",
    ]
    for path in candidates:
        if path and Path(path).exists():
            return str(Path(path).parent)
    raise RuntimeError("未找到 poppler，请安装后确保 pdftoppm 可用")


def export_images(pptx_path: Path, output_dir: Path, total: int, log_cb, progress_cb) -> None:
    system = platform.system().lower()
    if system == "windows":
        export_images_windows(pptx_path, output_dir, total, log_cb, progress_cb)
    else:
        export_images_libreoffice(pptx_path, output_dir, total, log_cb, progress_cb)


def export_images_windows(pptx_path: Path, output_dir: Path, total: int, log_cb, progress_cb) -> None:
    try:
        import comtypes.client
    except ImportError as exc:
        raise RuntimeError("未安装 comtypes，请执行: pip install comtypes") from exc

    powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
    powerpoint.Visible = 1
    try:
        presentation = powerpoint.Presentations.Open(str(pptx_path), WithWindow=False)
        try:
            presentation.Export(str(output_dir), "PNG")
        finally:
            presentation.Close()
    finally:
        powerpoint.Quit()

    for i in range(1, total + 1):
        src = output_dir / f"幻灯片{i}.PNG"
        if not src.exists():
            src = output_dir / f"Slide{i}.PNG"
        if src.exists():
            dest = output_dir / f"slide_{i:02d}.png"
            src.rename(dest)
        log_cb(f"已导出第 {i} 页图片")
        progress_cb(i, total)


def export_images_libreoffice(pptx_path: Path, output_dir: Path, total: int, log_cb, progress_cb) -> None:
    import subprocess

    pdf_path = output_dir / (pptx_path.stem + ".pdf")

    soffice = find_soffice()
    command = [
        soffice,
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        str(output_dir),
        str(pptx_path),
    ]
    try:
        subprocess.run(command, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except FileNotFoundError as exc:
        raise RuntimeError("未找到 LibreOffice，请安装后确保 soffice 可用") from exc
    except subprocess.CalledProcessError as exc:
        raise RuntimeError("LibreOffice 转换失败") from exc

    try:
        from pdf2image import convert_from_path
    except ImportError as exc:
        raise RuntimeError("未安装 pdf2image，请执行: pip install pdf2image") from exc

    try:
        poppler_path = find_poppler()
        images = convert_from_path(str(pdf_path), dpi=200, poppler_path=poppler_path)
    except Exception as exc:
        raise RuntimeError("PDF 转 PNG 失败，请确认已安装 poppler") from exc

    for i, image in enumerate(images, start=1):
        image_path = output_dir / f"slide_{i:02d}.png"
        image.save(image_path, "PNG")
        log_cb(f"已导出第 {i} 页图片")
        progress_cb(i, total)


def write_markdown(output_dir: Path, notes: list) -> None:
    md_path = output_dir / "README.md"
    lines = []
    lines.append("# PPT 笔记")
    lines.append("")
    for note in notes:
        lines.append(f"## {note.index}. {note.title or '未命名'}")
        lines.append("")
        if note.bullets:
            for bullet in note.bullets:
                lines.append(f"- {bullet}")
        else:
            lines.append("- （无正文）")
        lines.append("")
        lines.append(f"![](./slide_{note.index:02d}.png)")
        lines.append("")

    md_path.write_text("\n".join(lines), encoding="utf-8")


def build_root() -> Tk:
    try:
        from tkinterdnd2 import TkinterDnD

        return TkinterDnD.Tk()
    except Exception:
        return Tk()


def main() -> None:
    root = build_root()
    style = ttk.Style()
    if "vista" in style.theme_names():
        style.theme_use("vista")
    app = ConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
