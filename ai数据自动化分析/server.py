# -*- coding: utf-8 -*-
"""
一键数据可视化分析 —— 后端服务

仅使用 Python 标准库(http.server)实现, 无需 Flask 即可启动。
可选依赖:
    openpyxl   用于读取 Excel 文件(不装则无法分析 Excel)
    Pillow     用于读取图片信息(不装则无法分析图片)

启动方式:
    python server.py
然后浏览器打开 http://127.0.0.1:8000
"""

import base64
import csv
import io
import json
import os
from datetime import datetime
from http.server import BaseHTTPRequestHandler, HTTPServer

HOST = "127.0.0.1"
PORT = 8000
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# 支持的扩展名分类
CSV_EXTS = {".csv", ".tsv", ".txt"}
EXCEL_EXTS = {".xlsx", ".xls"}
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp"}

# 可选依赖
try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    from PIL import Image
except ImportError:
    Image = None


# ----------------------------- 数据解析 -----------------------------

def classify_columns(header, data_rows):
    """把每一列归类为数值列或分类列。"""
    numeric_cols = []
    categorical_cols = []
    for i, name in enumerate(header):
        values = [r[i].strip() for r in data_rows if i < len(r) and r[i].strip()]
        if not values:
            categorical_cols.append(name)
            continue
        sample = values[:300]
        n_num = 0
        for v in sample:
            try:
                float(v)
                n_num += 1
            except ValueError:
                pass
        if n_num / len(sample) >= 0.8:
            numeric_cols.append(name)
        else:
            categorical_cols.append(name)
    return numeric_cols, categorical_cols


def parse_csv_bytes(raw, name, delimiter):
    """解析 CSV/TSV/TXT 字节内容, 返回表格信息 dict。"""
    text = None
    encoding = None
    for enc in ("utf-8-sig", "utf-8", "gbk"):
        try:
            text = raw.decode(enc)
            encoding = enc
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        raise ValueError("无法识别文件编码")

    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    rows = [r for r in reader]
    rows = [r for r in rows if any(c.strip() for c in r)]  # 去掉空行
    if not rows:
        raise ValueError("文件内容为空")

    header = [c.strip() for c in rows[0]]
    data_rows = rows[1:]
    numeric_cols, categorical_cols = classify_columns(header, data_rows)

    sep = "\t" if delimiter == "\t" else ","
    read_line = f"pd.read_csv({name!r}, sep={sep!r}, encoding={encoding!r})"

    return {
        "filename": name,
        "read_line": read_line,
        "numeric_cols": numeric_cols,
        "categorical_cols": categorical_cols,
        "nrows": len(data_rows),
        "ncols": len(header),
    }


def parse_excel_bytes(raw, name):
    """解析 Excel 字节内容, 返回表格信息 dict。"""
    wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(values_only=True):
        rows.append(["" if c is None else str(c) for c in row])
    wb.close()

    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        raise ValueError("工作表内容为空")

    header = [c.strip() for c in rows[0]]
    data_rows = rows[1:]
    numeric_cols, categorical_cols = classify_columns(header, data_rows)

    return {
        "filename": name,
        "read_line": f"pd.read_excel({name!r})",
        "numeric_cols": numeric_cols,
        "categorical_cols": categorical_cols,
        "nrows": len(data_rows),
        "ncols": len(header),
    }


def parse_image_bytes(raw, name):
    """解析图片, 返回图片信息 dict。"""
    img = Image.open(io.BytesIO(raw))
    info = {
        "filename": name,
        "read_line": f"Image.open({name!r})",
        "size": img.size,
        "mode": img.mode,
        "format": img.format,
    }
    img.close()
    return info


def parse_text_as_table(text):
    """尝试把输入的文本解析成表格, 成功返回表格信息, 失败返回 None。"""
    lines = [ln for ln in text.splitlines() if ln.strip()]
    if len(lines) < 2:
        return None

    # 探测分隔符
    for delim in (",", "\t", ";", "|"):
        if delim in lines[0]:
            try:
                reader = csv.reader(io.StringIO(text), delimiter=delim)
                rows = [r for r in reader]
                rows = [r for r in rows if any(c.strip() for c in r)]
                if len(rows) < 2:
                    continue
                ncols = len(rows[0])
                if ncols < 2:
                    continue
                # 每行列数一致才认为是结构化数据
                if not all(len(r) == ncols for r in rows[1:]):
                    continue
                header = [c.strip() for c in rows[0]]
                data_rows = rows[1:]
                numeric_cols, categorical_cols = classify_columns(header, data_rows)
                sep = "\t" if delim == "\t" else delim
                read_line = f'pd.read_csv(io.StringIO({text!r}), sep={sep!r})'
                return {
                    "filename": "文本数据",
                    "read_line": read_line,
                    "numeric_cols": numeric_cols,
                    "categorical_cols": categorical_cols,
                    "nrows": len(data_rows),
                    "ncols": ncols,
                    "is_text": True,
                }
            except csv.Error:
                continue
    return None


# ----------------------------- 脚本生成 -----------------------------

def build_script(tables, images):
    """根据解析结果, 生成一份可独立运行的 Python 分析脚本。"""
    parts = []
    parts.append("# -*- coding: utf-8 -*-")
    parts.append('"""')
    parts.append("一键数据可视化分析 —— 自动生成的 Python 脚本")
    parts.append(f"生成时间: {datetime.now():%Y-%m-%d %H:%M:%S}")
    parts.append('"""')
    parts.append("")

    # import
    parts.append("import pandas as pd")
    parts.append("import matplotlib.pyplot as plt")
    if any(t.get("is_text") for t in tables):
        parts.append("import io")
    if images:
        parts.append("from PIL import Image")
    parts.append("")
    parts.append("# 中文字体设置(避免图表中文乱码)")
    parts.append('plt.rcParams["font.sans-serif"] = ["SimHei", "Microsoft YaHei", "DejaVu Sans"]')
    parts.append('plt.rcParams["axes.unicode_minus"] = False')
    parts.append("")

    # 表格分析段
    for t in tables:
        parts.append(f"# ================= 数据文件: {t['filename']} =================")
        parts.append(f"df = {t['read_line']}")
        parts.append('print(">>> 数据文件:", ' + repr(t['filename']) + ")")
        parts.append('print("数据形状(行, 列):", df.shape)')
        parts.append("print()")
        parts.append('print("缺失值统计:")')
        parts.append("print(df.isnull().sum())")
        parts.append("print()")
        parts.append('print("数值列统计描述:")')
        parts.append("print(df.describe())")
        parts.append("print()")
        parts.append("")

        numeric_repr = repr(t["numeric_cols"])
        categorical_repr = repr(t["categorical_cols"])

        parts.append("# 数值列分布直方图")
        parts.append(f"numeric_cols = {numeric_repr}")
        parts.append("for col in numeric_cols:")
        parts.append("    df[col].dropna().hist(bins=20)")
        parts.append("    plt.title(col)")
        parts.append("    plt.show()")
        parts.append("")
        parts.append("# 分类列频数柱状图(取前 15 类)")
        parts.append(f"categorical_cols = {categorical_repr}")
        parts.append("for col in categorical_cols:")
        parts.append("    df[col].astype(str).value_counts().head(15).plot(kind='bar')")
        parts.append("    plt.title(col)")
        parts.append("    plt.show()")
        parts.append("")
        parts.append("# 数值列之间的相关性")
        parts.append("if len(numeric_cols) >= 2:")
        parts.append('    print("相关性矩阵:")')
        parts.append("    print(df[numeric_cols].corr())")
        parts.append("")

    # 图片分析段
    for img in images:
        parts.append(f"# ================= 图片文件: {img['filename']} =================")
        parts.append(f"img = {img['read_line']}")
        parts.append('print(">>> 图片文件:", ' + repr(img['filename']) + ")")
        parts.append('print("尺寸(宽x高):", img.size)')
        parts.append('print("色彩模式:", img.mode)')
        parts.append('print("文件格式:", img.format)')
        parts.append("")
        parts.append("# 颜色分布直方图(先降采样以加速)")
        parts.append('rgb = img.convert("RGB")')
        parts.append("rgb.thumbnail((500, 500))")
        parts.append("r = [p[0] for p in rgb.getdata()]")
        parts.append("g = [p[1] for p in rgb.getdata()]")
        parts.append("b = [p[2] for p in rgb.getdata()]")
        parts.append("plt.figure()")
        parts.append('plt.hist(r, bins=256, color="red", alpha=0.5, label="R")')
        parts.append('plt.hist(g, bins=256, color="green", alpha=0.5, label="G")')
        parts.append('plt.hist(b, bins=256, color="blue", alpha=0.5, label="B")')
        parts.append("plt.legend()")
        parts.append('plt.title("颜色分布直方图")')
        parts.append("plt.show()")
        parts.append("")

    parts.append('print("分析完成。")')
    return "\n".join(parts) + "\n"


# ----------------------------- 主处理逻辑 -----------------------------

def process(payload):
    text = (payload.get("text") or "").strip()
    files = payload.get("files") or []

    tables = []
    images = []
    warnings = []

    for f in files:
        name = f.get("name") or "未命名文件"
        try:
            raw = base64.b64decode(f.get("content_base64") or "")
        except Exception:
            warnings.append(f"文件 {name} 内容解码失败, 已跳过")
            continue

        ext = os.path.splitext(name)[1].lower()

        if ext in CSV_EXTS:
            try:
                delim = "\t" if ext == ".tsv" else ","
                tables.append(parse_csv_bytes(raw, name, delim))
            except Exception as e:
                warnings.append(f"文件 {name} 解析失败: {e}")

        elif ext in EXCEL_EXTS:
            if openpyxl is None:
                warnings.append(f"未安装 openpyxl, 无法分析 Excel 文件 {name}")
            else:
                try:
                    tables.append(parse_excel_bytes(raw, name))
                except Exception as e:
                    warnings.append(f"文件 {name} 解析失败: {e}")

        elif ext in IMAGE_EXTS:
            if Image is None:
                warnings.append(f"未安装 Pillow, 无法分析图片 {name}")
            else:
                try:
                    images.append(parse_image_bytes(raw, name))
                except Exception as e:
                    warnings.append(f"图片 {name} 解析失败: {e}")

        else:
            warnings.append(f"不支持的文件类型: {name}")

    # 文本输入
    if text:
        table_info = parse_text_as_table(text)
        if table_info:
            tables.append(table_info)
        elif not tables and not images:
            return {
                "error": "输入内容与统计数据无关。请上传 CSV/Excel 数据文件或图片。"
            }

    if not tables and not images:
        if warnings:
            return {"error": "没有成功解析出可分析的数据。", "warnings": warnings}
        return {"error": "请上传 CSV/Excel 数据文件或图片, 或在输入框中粘贴表格数据。"}

    script = build_script(tables, images)
    return {"script": script, "warnings": warnings}


# ----------------------------- HTTP 服务 -----------------------------

class Handler(BaseHTTPRequestHandler):
    def _send(self, status, body, content_type):
        data = body if isinstance(body, bytes) else body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _send_json(self, obj, status=200):
        self._send(status, json.dumps(obj, ensure_ascii=False),
                   "application/json; charset=utf-8")

    def do_GET(self):
        if self.path.rstrip("/") in ("", "/", "/index.html"):
            path = os.path.join(BASE_DIR, "index.html")
            if os.path.exists(path):
                with open(path, "r", encoding="utf-8") as f:
                    self._send(200, f.read(), "text/html; charset=utf-8")
            else:
                self._send(404, "index.html 不存在", "text/plain; charset=utf-8")
        else:
            self._send_json({"error": "Not Found"}, 404)

    def do_POST(self):
        if self.path.rstrip("/") != "/analyze":
            self._send_json({"error": "Not Found"}, 404)
            return

        try:
            length = int(self.headers.get("Content-Length", 0))
            body = self.rfile.read(length)
            payload = json.loads(body.decode("utf-8"))
        except Exception as e:
            self._send_json({"error": f"请求解析失败: {e}"}, 400)
            return

        result = process(payload)
        self._send_json(result)

    def log_message(self, format, *args):
        # 简化访问日志
        print(f"[{datetime.now():%H:%M:%S}] {self.address_string()} {format % args}")


def main():
    server = HTTPServer((HOST, PORT), Handler)
    print(f"服务已启动: http://{HOST}:{PORT}")
    print("按 Ctrl+C 停止服务")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n服务已停止")
        server.server_close()


if __name__ == "__main__":
    main()
