# -*- coding: utf-8 -*-
"""
在一次 Word 会话中批量处理多个 docx：更新域/目录 -> 另存 docx -> 导出 PDF。
避免反复启动、退出 Word 造成的 COM 不稳定。

用法：python scripts/batch_pdf.py 文件1.docx [文件2.docx ...]
      每个 docx 会就地更新（保存），并在同目录生成同名 .pdf
"""

import os
import sys
import time

import win32com.client as win32


def connect(retries=3):
    last = None
    for _ in range(retries):
        try:
            app = win32.gencache.EnsureDispatch("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            return app
        except Exception as exc:          # noqa: BLE001
            last = exc
            time.sleep(3)
    raise last


def main():
    files = [os.path.abspath(f) for f in sys.argv[1:]]
    word = connect()
    try:
        for src in files:
            doc = word.Documents.Open(src)
            doc.Fields.Update()
            for i in range(1, doc.TablesOfContents.Count + 1):
                doc.TablesOfContents(i).Update()
            doc.Repaginate()
            doc.Fields.Update()
            doc.Save()
            pdf = os.path.splitext(src)[0] + ".pdf"
            doc.SaveAs2(pdf, FileFormat=17)
            pages = doc.ComputeStatistics(2)
            doc.Close(SaveChanges=0)
            print("%s -> %d pages" % (os.path.basename(src), pages))
    finally:
        word.Quit()


if __name__ == "__main__":
    main()
