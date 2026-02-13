import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn


def update_coa_files():
    # 1. 初始化弹窗并请求选择文件夹
    root = tk.Tk()
    root.withdraw()

    input_dir = filedialog.askdirectory(title="请选择包含 Word 文档的文件夹")
    if not input_dir:
        return

    output_dir = os.path.join(input_dir, "Updated_COA_Files")
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)

    # 2. 配置更新内容
    SIGNATURE_TEXT = "Nancy G."
    FONT_NAME = 'Freestyle Script'
    FONT_SIZE = 18
    NEW_FOOTER = "V1.1-2025.05.09"

    # 正则表达式说明：匹配以 V 开头，后面跟着数字、横杠或点号的内容 (如 V-2023, V-2024, V1.0 等)
    footer_pattern = re.compile(r'V[-.]?\d+.*')

    success_count = 0

    try:
        for filename in os.listdir(input_dir):
            if filename.endswith(".docx") and not filename.startswith("~$"):
                doc_path = os.path.join(input_dir, filename)
                doc = Document(doc_path)

                # --- 模糊替换页脚 ---
                for section in doc.sections:
                    footer = section.footer
                    for paragraph in footer.paragraphs:
                        # 使用正则搜索并替换
                        if footer_pattern.search(paragraph.text):
                            paragraph.text = footer_pattern.sub(NEW_FOOTER, paragraph.text)

                # --- 修改正文内容 ---
                for paragraph in doc.paragraphs:
                    # 替换并格式化签名
                    if "Signature:" in paragraph.text:
                        paragraph.clear()
                        paragraph.add_run("Signature:    ")
                        run = paragraph.add_run(SIGNATURE_TEXT)
                        run.font.name = FONT_NAME
                        run.font.size = Pt(FONT_SIZE)
                        run._element.rPr.rFonts.set(qn('w:ascii'), FONT_NAME)
                        run._element.rPr.rFonts.set(qn('w:hAnsi'), FONT_NAME)

                    # 更新职位
                    elif "Title:" in paragraph.text:
                        paragraph.text = "Title:   Quality Manager"

                    # 更新日期
                    elif "Date:" in paragraph.text:
                        paragraph.text = "Date:  February 2, 2026"

                # 保存
                doc.save(os.path.join(output_dir, filename))
                success_count += 1

        messagebox.showinfo("处理完成", f"已成功处理 {success_count} 个文件！\n保存位置：{output_dir}")

    except Exception as e:
        messagebox.showerror("错误", f"处理过程中出现问题：\n{str(e)}")


if __name__ == "__main__":
    update_coa_files()