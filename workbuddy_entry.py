# -*- coding: utf-8 -*-
"""
document-reformatter - Workbuddy 入口脚本

提供简单的 API 接口供 Workbuddy 调用
支持进度回调和批量处理
"""

import os
import sys
import json
from pathlib import Path

# 获取技能根目录
SCRIPT_DIR = Path(__file__).parent
SCRIPTS_PATH = SCRIPT_DIR / "scripts"

# 添加 scripts 目录到 sys.path
sys.path.insert(0, str(SCRIPTS_PATH))

# 尝试导入核心转换模块
try:
    from core_converter import convert_document
except ImportError as e:
    print(f"警告: 无法导入 core_converter: {e}")
    print("将使用降级模式...")
    convert_document = None


def get_skill_dir():
    """获取技能根目录"""
    return Path(__file__).parent


def get_references_dir():
    """获取模板目录"""
    return get_skill_dir() / "references"


def get_output_dir():
    """获取输出目录 - 使用短路径避免 Windows 路径长度限制"""
    # 优先使用 D 盘的短路径，避免 Windows 260 字符限制
    short_output_dir = Path("D:/docx_out")
    if short_output_dir.exists() or short_output_dir.parent.exists():
        os.makedirs(short_output_dir, exist_ok=True)
        return short_output_dir
    
    # 如果 D 盘不可用，回退到原路径
    return get_skill_dir() / "output"


def get_template_path(template_name):
    """获取模板路径"""
    references_dir = get_references_dir()
    template_map = {
        "技术方案排版模板": "技术方案排版模板.docx",
        "机关公文排版模板": "机关公文排版模板.docx",
        "专硕论文排版模板": "专硕论文排版模板.docx"
    }
    
    template_file = template_map.get(template_name, "技术方案排版模板.docx")
    template_path = references_dir / template_file
    
    if template_path.exists():
        return str(template_path)
    else:
        # 尝试在脚本目录查找
        skill_dir = get_skill_dir()
        alt_path = skill_dir / "references" / template_file
        if alt_path.exists():
            return str(alt_path)
        return None


def process_document(
    input_file,
    output_format="docx",
    template_name="技术方案排版模板",
    output_dir=None,
    custom_template_path=None,
    progress_callback=None
):
    """
    处理文档转换
    
    参数:
        input_file: 输入文件路径
        output_format: 输出格式 (docx, pdf, odt, html, markdown, epub, tex, pptx)
        template_name: 模板名称
        output_dir: 输出目录，默认为 output/
        custom_template_path: 自定义模板路径
        progress_callback: 进度回调函数
    
    返回:
        结果字典
    """
    input_path = Path(input_file)
    
    if not input_path.exists():
        return {
            "success": False,
            "error": f"输入文件不存在: {input_file}"
        }
    
    # 设置输出目录
    if output_dir is None:
        output_dir = str(get_output_dir())
    else:
        output_dir = str(Path(output_dir).absolute())
    
    os.makedirs(output_dir, exist_ok=True)
    
    # 检查核心模块是否可用
    if convert_document is None:
        return {
            "success": False,
            "error": "核心转换模块不可用，请检查依赖安装"
        }
    
    try:
        result_path = convert_document(
            input_path=str(input_path),
            output_format=output_format,
            template_name=template_name,
            output_dir=output_dir,
            custom_template_path=custom_template_path,
            progress_callback=progress_callback
        )
        
        return {
            "success": True,
            "input_file": str(input_path),
            "output_file": str(result_path),
            "format": output_format,
            "template": template_name
        }
        
    except Exception as e:
        return {
            "success": False,
            "error": str(e)
        }


def batch_process(
    input_files,
    output_format="docx",
    template_name="技术方案排版模板",
    output_dir=None,
    progress_callback=None
):
    """
    批量处理多个文档
    
    参数:
        input_files: 输入文件路径列表
        output_format: 输出格式
        template_name: 模板名称
        output_dir: 输出目录
        progress_callback: 进度回调函数
    
    返回:
        结果字典列表
    """
    results = []
    total = len(input_files)
    
    for i, input_file in enumerate(input_files):
        if progress_callback:
            progress_callback(f"处理文档 {i+1}/{total}: {Path(input_file).name}")
        
        result = process_document(
            input_file=input_file,
            output_format=output_format,
            template_name=template_name,
            output_dir=output_dir,
            progress_callback=None  # 子任务不使用回调
        )
        results.append(result)
    
    return results


def main():
    """
    命令行主函数
    
    用法:
        python workbuddy_entry.py <input_file> [output_format] [template_name]
        python workbuddy_entry.py file1.docx file2.pdf docx 技术方案排版模板
    """
    if len(sys.argv) < 2:
        print("用法: python workbuddy_entry.py <input_file> [output_format] [template_name]")
        print("示例: python workbuddy_entry.py test.pdf docx 技术方案排版模板")
        print("       python workbuddy_entry.py test.pdf pdf 机关公文排版模板")
        sys.exit(1)
    
    input_file = sys.argv[1]
    output_format = sys.argv[2] if len(sys.argv) > 2 else "docx"
    template_name = sys.argv[3] if len(sys.argv) > 3 else "技术方案排版模板"
    
    def progress(msg):
        print(f"[进度] {msg}")
    
    print(f"开始处理: {input_file}")
    print(f"输出格式: {output_format}")
    print(f"模板: {template_name}")
    print("-" * 50)
    
    result = process_document(
        input_file=input_file,
        output_format=output_format,
        template_name=template_name,
        progress_callback=progress
    )
    
    print("-" * 50)
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
