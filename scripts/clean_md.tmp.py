def convert_data_images_to_standard_format(md_content, image_dir, image_files=None):
    """
    将 Markdown 中的 data:image 引用或相对路径图片引用转换为标准的 images/image_X.jpg 引用
    如果提供了 image_files（按XML顺序），则按顺序替换引用
    """
    import os
    import re
    
    # 检查是否包含标准的 Markdown 图片引用（Marker 或 Docling 生成的）
    standard_image_pattern = r'!\[[^\]]*\]\([^)]+\)'
    standard_image_matches = list(re.finditer(standard_image_pattern, md_content))
    
    if standard_image_matches:
        print(f"检测到 Markdown 中已包含 {len(standard_image_matches)} 个图片引用")
        
        # 检查是否需要更新路径（Marker 生成的相对路径需要加上 image_dir）
        lines = md_content.split('\n')
        new_lines = []
        for line in lines:
            # 检查是否是图片引用
            image_match = re.search(r'!\[[^\]]*\]\(([^)]+)\)', line)
            if image_match:
                img_path = image_match.group(1)
                # 如果路径没有包含目录前缀（如 images/ 或 ./），就加上 image_dir
                if not ('/' in img_path or '\\' in img_path):
                    # 这是一个简单的文件名，需要添加 image_dir 前缀
                    new_img_ref = f'![](' + os.path.join(image_dir, img_path) + ')'
                    new_line = re.sub(r'!\[[^\]]*\]\([^)]+\)', new_img_ref, line)
                    print(f"  更新图片引用: {img_path} -> {os.path.join(image_dir, img_path)}")
                    new_lines.append(new_line)
                else:
                    # 路径已经完整，保持原样
                    new_lines.append(line)
            else:
                new_lines.append(line)
        return '\n'.join(new_lines)
    
    # 匹配 data:image/ 格式
    data_pattern = r'!\[[^\]]*\]\(data:image/[^)]+\)'
    
    # 查找所有 data:image 引用
    data_matches = list(re.finditer(data_pattern, md_content))
    
    if not data_matches:
        print("未找到 data:image 引用")
        # 如果提供了图片文件列表，在 Markdown 末尾添加所有图片引用
        if image_files:
            print(f"  在 Markdown 末尾添加 {len(image_files)} 个图片引用")
            for i, img_path in enumerate(image_files):
                actual_filename = os.path.basename(img_path)
                md_content += f"\n\n![]({image_dir}/{actual_filename})"
        return md_content
    
    print(f"在 Markdown 中找到 {len(data_matches)} 个 data:image 引用")
    if image_files:
        print(f"提供了 {len(image_files)} 个图片文件（XML顺序）")
        for i, img in enumerate(image_files[:10]):
            print(f"  XML顺序 {i}: {os.path.basename(img)}")
    
    # 关键改进（v3.4）：
    # 如果提供了图片文件列表，按照XML顺序强制重排图片引用
    if image_files and len(image_files) > 0:
        print(f"按XML顺序重排图片引用...")
        
        # 1. 先移除 Markdown 中所有的 data:image 引用
        # 记录它们的位置（行号），以便后续插入
        lines = md_content.split('\n')
        data_line_indices = []  # 存储包含 data:image 的行索引
        
        for i, line in enumerate(lines):
            if re.search(data_pattern, line):
                data_line_indices.append(i)
        
        print(f"  找到 {len(data_line_indices)} 行包含 data:image 引用")
        
        # 2. 按照XML顺序，生成正确的图片引用
        if len(image_files) > len(data_matches):
            missing_count = len(image_files) - len(data_matches)
            print(f"  缺失 {missing_count} 个图片引用，将按XML顺序插入")
            
            # 生成所有图片引用（按XML顺序）
            image_refs = []
            for i, img_path in enumerate(image_files):
                actual_filename = os.path.basename(img_path)
                image_refs.append(f"![]({image_dir}/{actual_filename})")
            
            # 替换已有的 data:image 引用
            new_lines = []
            data_idx = 0
            for i, line in enumerate(lines):
                if re.search(data_pattern, line) and data_idx < len(image_refs):
                    new_line = re.sub(data_pattern, image_refs[data_idx], line)
                    new_lines.append(new_line)
                    print(f"  行 {i}: 替换为 XML顺序 {data_idx} -> {image_refs[data_idx]}")
                    data_idx += 1
                else:
                    new_lines.append(line)
            
            # 在最后一个 data:image 引用的位置之后插入剩余图片
            if data_idx < len(image_refs) and data_line_indices:
                insert_pos = data_line_indices[-1] + 1
                for j in range(data_idx, len(image_refs)):
                    new_lines.insert(insert_pos, image_refs[j])
                    print(f"  在行 {insert_pos} 插入: {image_refs[j]}")
                    insert_pos += 1
            
            md_content = '\n'.join(new_lines)
        else:
            # 如果图片数量匹配，直接按顺序替换
            for i, match in enumerate(data_matches):
                if i < len(image_files):
                    actual_filename = os.path.basename(image_files[i])
                    replacement = f"![]({image_dir}/{actual_filename})"
                    md_content = md_content.replace(match.group(0), replacement, 1)
                    print(f"  替换 data:image 引用 {i+1}/{len(data_matches)}: -> {replacement}")
    
    return md_content
