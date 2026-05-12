import sys
import os
import hashlib
import subprocess
from docx import Document
import base64
from io import BytesIO
from clean_md import clean_markdown_with_sections


def convert_docx_to_md(docx_path, output_md_path):
    cmd = f'markitdown "{docx_path}" -o "{output_md_path}"'
    result = subprocess.run(cmd, shell=True, capture_output=True, text=True)
    if result.returncode != 0:
        print(f"Error converting docx to markdown: {result.stderr}")
        return False
    return True

def convert_md_to_docx_with_template(md_path, template_path, output_docx_path):
    cmd = f'pandoc "{md_path}" --reference-doc "{template_path}" -o "{output_docx_path}"'
    result = subprocess.run(cmd, shell=True, capture_output=True, text=True)
    if result.returncode != 0:
        print(f"Error converting markdown to docx: {result.stderr}")
        return False
    return True

def get_file_md5(file_path):
    md5_hash = hashlib.md5()
    with open(file_path, "rb") as f:
        for byte_block in iter(lambda: f.read(4096), b""):
            md5_hash.update(byte_block)
    return md5_hash.hexdigest()

def main():
    if len(sys.argv) != 4:
        print("用法: python convert_with_template.py <原文档> <模板文档> <输出文档>")
        sys.exit(1)

    docx_path = sys.argv[1]
    template_path = sys.argv[2]
    output_path = sys.argv[3]

    output_dir = os.path.dirname(output_path)
    if not output_dir:
        output_dir = "output"
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        print(f"创建输出目录：{output_dir}")

    cache_dir = os.path.join(output_dir, ".docx_cache")
    if not os.path.exists(cache_dir):
        os.makedirs(cache_dir)

    file_md5 = get_file_md5(docx_path)
    cached_md_path = os.path.join(cache_dir, f"{file_md5}.md")

    print("=== 第一步：将原文档转换为Markdown ===")
    if os.path.exists(cached_md_path):
        print(f"使用缓存的Markdown文件：{cached_md_path}")
        with open(cached_md_path, 'r', encoding='utf-8') as f:
            md_content = f.read()
    else:
        temp_md_path = os.path.join(output_dir, "temp_markitdown.md")
        if convert_docx_to_md(docx_path, temp_md_path):
            with open(temp_md_path, 'r', encoding='utf-8') as f:
                md_content = f.read()
            with open(cached_md_path, 'w', encoding='utf-8') as f:
                f.write(md_content)
            print(f"已转换为Markdown：{temp_md_path}")
        else:
            print("转换失败，退出")
            sys.exit(1)

    print(f"Markdown内容长度：{len(md_content)} 字符")

    cleaned_md_content = clean_markdown_with_sections(md_content)
    temp_md_path = os.path.join(output_dir, "temp_conversion.md")
    with open(temp_md_path, 'w', encoding='utf-8') as f:
        f.write(cleaned_md_content)

    print("\n=== 第二步：将Markdown转换为Word（应用模板）===")
    if convert_md_to_docx_with_template(temp_md_path, template_path, output_path):
        print(f"已转换为Word（带模板）：{output_path}")
    else:
        print("转换失败，退出")
        sys.exit(1)

    print("\n=== 第三步：清理临时文件 ===")
    if os.path.exists(temp_md_path):
        os.remove(temp_md_path)
        print("临时文件已清理")


if __name__ == "__main__":
    main()
