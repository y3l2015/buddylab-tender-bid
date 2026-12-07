#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify.py 回归测试（v4.0.2）：合成坏样本自证，零依赖、不依赖 pytest。"""
import importlib.util
import json
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE / "t_verify"
CLI = [sys.executable, str(HERE / "verify.py")]
fails = []

WNS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def ok(cond, msg):
    if not cond:
        fails.append(msg)


def make_docx(path: Path, body: str):
    path.parent.mkdir(parents=True, exist_ok=True)
    doc = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document {WNS}><w:body>{body}</w:body></w:document>'
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>')
        z.writestr("word/document.xml", doc)


def run_verify(*args):
    r = subprocess.run(CLI + ["--root", str(ROOT), "--json"] + list(args),
                       capture_output=True, text=True)
    return r, json.loads(r.stdout)


def para(runs, jc=None):
    jcx = f'<w:jc w:val="{jc}"/>' if jc else ""
    return f"<w:p><w:pPr>{jcx}</w:pPr>{runs}</w:p>"


def run(text, size="24", font="宋体", style=None, bold=False):
    st = f'<w:pStyle w:val="{style}"/>' if style else ""
    b = "<w:b/>" if bold else ""
    f = f'<w:rFonts w:eastAsia="{font}"/>' if font else ""
    return (f'<w:r><w:rPr>{st}{b}{f}<w:sz w:val="{size}"/></w:rPr>'
            f'<w:t xml:space="preserve">{text}</w:t></w:r>')


def cell(text, size="18"):
    return f"<w:tc><w:p>{run(text, size=size)}</w:p></w:tc>"


def table(rows):
    """rows: 行列表，每行是 (文字, 字号val) 元组列表。"""
    trs = "".join(f"<w:tr>{''.join(cell(c, s) for c, s in row)}</w:tr>" for row in rows)
    return f"<w:tbl>{trs}</w:tbl>"


def main():
    if ROOT.exists():
        shutil.rmtree(ROOT)

    # 1. R1 表格字号混用（致命）
    make_docx(ROOT / "成品" / "bad-fonts.docx",
              table([[("甲", "18"), ("乙", "18")], [("丙", "18"), ("丁", "17")]]))
    # 2. R2 模板残留样式名（致命）
    make_docx(ROOT / "成品" / "bad-style.docx", para(run("残留样式段落", style="Style14")))
    # 3. R3 字体缺失（致命）
    make_docx(ROOT / "成品" / "bad-fontmissing.docx", para(run("缺字体", font=None)))
    # 4. R4 落款对齐混用（提醒）
    body = "".join([
        para(run("正文一段")),
        para(run("投标人（盖章）：示例"), jc="right"),
        para(run("日期：2026年12月25日"), jc="center"),
    ])
    make_docx(ROOT / "成品" / "bad-signoff.docx", body)
    # 5. F3 报价：单位重复 + 大小写不一致（致命）
    make_docx(ROOT / "成品" / "bad-price.docx",
              para(run("投标总报价（大写）：玖拾陆万捌仟元整元整（¥968,000.00元）。"))
              + para(run("另一行：壹佰万元整（¥2,000,000元）。")))
    # 6. 根目录说明类 docx：delivery_only 应跳过（不扫描）
    make_docx(ROOT / "需求清单.docx", para(run("说明文档", style="Style9")))
    # 6b. 存档目录快照：不应被复验
    make_docx(ROOT / "存档" / "bad-in-archive.docx", para(run("存档快照", style="Style9")))
    # 6c. 英文交付目录 upload：应被扫描（Windows 实测：旧正则不认英文目录，0 份假通过）
    make_docx(ROOT / "upload" / "bad-in-upload.docx", para(run("英文目录坏样本", style="Style9")))

    r, data = run_verify()
    ok(r.returncode == 2, f"有致命项应退出 2，实际 {r.returncode}")
    codes = {i["code"] for i in data["fatal"]}
    ok("table_fonts" in codes, f"R1 未命中：{data['fatal']}")
    ok("style_residue" in codes, f"R2 未命中：{data['fatal']}")
    ok("font_missing" in codes, f"R3 未命中：{data['fatal']}")
    ok("price" in codes, f"F3 未命中：{data['fatal']}")
    ok(data["scanned"] == 6, f"F2/upload：成品 5 + upload 1 应扫描 6 份，实际 {data['scanned']}")
    warn_codes = {i["code"] for i in data["warn"]}
    ok("signoff_mixed" in warn_codes, f"R4 未命中：{data['warn']}")
    scanned_files = {i["file"] for i in data["fatal"] + data["warn"]}
    ok(all("需求清单" not in f for f in scanned_files), "说明类文档不该被扫描")

    # 7. 只跑 price
    r, data = run_verify("--only", "price")
    ok(r.returncode == 2 and {i["code"] for i in data["fatal"]} == {"price"},
       "--only price 过滤失效")

    # 8. cn2num 单元
    spec = importlib.util.spec_from_file_location("verify", HERE / "verify.py")
    verify = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(verify)
    ok(verify.cn2num("玖拾陆万捌仟") == 968000, "cn2num 968000 失败")
    ok(verify.cn2num("壹佰贰拾叁万肆仟伍佰陆拾柒") == 1234567, "cn2num 1234567 失败")
    ok(verify.cn2num("壹万") == 10000, "cn2num 10000 失败")
    ok(verify.cn2num("壹拾万") == 100000, "cn2num 100000 失败")
    ok(verify.cn2num("贰亿叁仟万") == 230000000, "cn2num 亿分段失败")

    shutil.rmtree(ROOT, ignore_errors=True)
    print("\n" + "=" * 60)
    if fails:
        print(f"❌ {len(fails)} 项失败：")
        for f in fails:
            print("  -", f)
        sys.exit(1)
    print("✅ 全部 8 组断言通过")


if __name__ == "__main__":
    main()
