import os
import hashlib
import shutil


def get_file_md5(file_path):
    """
    计算文件的MD5哈希值
    :param file_path: 文件路径
    :return: MD5哈希值
    """
    md5_hash = hashlib.md5()
    with open(file_path, "rb") as f:
        for byte_block in iter(lambda: f.read(4096), b""):
            md5_hash.update(byte_block)
    return md5_hash.hexdigest()


def get_template_md5(template_path):
    """
    计算模板文件的MD5哈希值
    :param template_path: 模板文件路径
    :return: MD5哈希值
    """
    if template_path and os.path.exists(template_path):
        return get_file_md5(template_path)
    return "default"


def get_cache_key(file_md5, template_md5, output_format):
    """
    生成缓存键
    :param file_md5: 文件MD5
    :param template_md5: 模板MD5
    :param output_format: 输出格式
    :return: 缓存键
    """
    return f"{file_md5}_{template_md5}_{output_format}"


def get_cached_result(cache_key, cache_dir):
    """
    获取缓存结果
    :param cache_key: 缓存键
    :param cache_dir: 缓存目录
    :return: 缓存文件路径
    """
    cache_path = os.path.join(cache_dir, cache_key)
    if os.path.exists(cache_path):
        return cache_path
    return None


def save_to_cache(cache_key, result_path, cache_dir):
    """
    保存到缓存
    :param cache_key: 缓存键
    :param result_path: 结果文件路径
    :param cache_dir: 缓存目录
    :return: 缓存文件路径
    """
    cache_path = os.path.join(cache_dir, cache_key)
    shutil.copy2(result_path, cache_path)
    return cache_path
