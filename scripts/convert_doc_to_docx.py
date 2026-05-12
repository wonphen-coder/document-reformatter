import sys
import os
import shutil
import subprocess
import tempfile

# 仅在Windows上导入win32com
try:
    import win32com.client
    import pythoncom
    IS_WINDOWS = True
except ImportError:
    win32com = None
    pythoncom = None
    IS_WINDOWS = False


def convert_doc_to_docx(doc_path, temp_dir):
    """
    将.doc文件转换为.docx文件
    :param doc_path: .doc文件路径
    :param temp_dir: 临时目录
    :return: 转换后的.docx文件路径
    """
    if IS_WINDOWS and win32com:
        # Windows系统使用Word
        try:
            pythoncom.CoInitialize()
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            temp_doc_path = os.path.join(temp_dir, 'input.doc').replace('/', '\\')
            temp_docx_path = os.path.join(temp_dir, 'output.docx').replace('/', '\\')
            shutil.copy2(doc_path, temp_doc_path)
            doc = word.Documents.Open(temp_doc_path)
            doc.SaveAs(temp_docx_path, FileFormat=16)
            doc.Close(False)
            return temp_docx_path
        except Exception as e:
            print(f"Word转docx失败: {e}")
            # 失败后尝试使用LibreOffice
    
    # 非Windows或Word失败时使用LibreOffice
    try:
        # 构建LibreOffice命令
        cmd = [
            'libreoffice',
            '--headless',
            '--convert-to', 'docx',
            '--outdir', temp_dir,
            doc_path
        ]
        print(f"执行LibreOffice命令: {' '.join(cmd)}")
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        print(f"LibreOffice输出: {result.stdout}")
        print(f"LibreOffice错误: {result.stderr}")
        
        if result.returncode == 0:
            # 查找转换后的文件
            base_name = os.path.basename(doc_path)
            name_without_ext = os.path.splitext(base_name)[0]
            
            # 检查可能的输出文件名
            possible_names = [
                f"{name_without_ext}.docx",
                f"{name_without_ext.replace(' ', '')}.docx",
                f"{name_without_ext.replace(' ', '_')}.docx",
            ]
            
            # 也检查所有docx文件
            for file in os.listdir(temp_dir):
                if file.endswith('.docx'):
                    docx_path = os.path.join(temp_dir, file)
                    print(f"发现转换后的文件: {docx_path}")
                    return docx_path
            
            # 检查默认输出路径
            temp_docx_path = os.path.join(temp_dir, 'output.docx')
            if os.path.exists(temp_docx_path):
                return temp_docx_path
            
            print("未找到转换后的文件")
            return None
        else:
            print(f"LibreOffice转换失败，返回码: {result.returncode}")
            return None
    except Exception as e:
        print(f"LibreOffice转docx失败: {e}")
        import traceback
        traceback.print_exc()
        return None


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python convert_doc_to_docx.py <doc文件路径> [输出目录]")
        sys.exit(1)

    doc_file = sys.argv[1]
    output_dir = sys.argv[2] if len(sys.argv) > 2 else None

    result = convert_doc_to_docx(doc_file, tempfile.gettempdir())
    if result:
        print(f"输出文件: {result}")
    else:
        sys.exit(1)
