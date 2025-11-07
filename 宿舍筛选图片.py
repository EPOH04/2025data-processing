import os
import shutil
import pandas as pd
from pathlib import Path


def filter_images_by_name(excel_path, source_dir, dest_dir):
    """
    从源文件夹中筛选出与Excel中姓名匹配的图片，并复制到目标文件夹

    参数:
    excel_path: Excel文件路径，包含需要匹配的姓名
    source_dir: 源图片文件夹路径
    dest_dir: 目标文件夹路径，用于存放匹配的图片
    """
    try:
        # 读取Excel文件中的姓名信息
        # 假设姓名在Excel的第一列，没有表头
        df = pd.read_excel(excel_path, header=None)
        # 获取所有姓名并转换为集合以提高查询效率
        names_to_find = set(df[0].astype(str).str.strip())

        print(f"从Excel中读取到 {len(names_to_find)} 个姓名")

        # 创建目标文件夹（如果不存在）
        Path(dest_dir).mkdir(parents=True, exist_ok=True)

        # 统计变量
        total_files = 0
        matched_files = 0

        # 遍历源文件夹中的所有文件
        for filename in os.listdir(source_dir):
            # 只处理图片文件（可根据需要添加更多图片格式）
            if filename.lower().endswith(('.png', '.jpg', '.jpeg', '.bmp', '.gif')):
                total_files += 1

                # 提取文件名中的姓名部分（假设格式为"姓名-学号.扩展名"）
                name_part = filename.split('-')[0].strip()

                # 检查姓名是否在需要查找的列表中
                if name_part in names_to_find:
                    # 构建源文件和目标文件的完整路径
                    source_path = os.path.join(source_dir, filename)
                    dest_path = os.path.join(dest_dir, filename)

                    # 复制文件
                    shutil.copy2(source_path, dest_path)
                    matched_files += 1
                    print(f"已复制: {filename}")

        print(f"\n处理完成！")
        print(f"源文件夹中共有 {total_files} 个图片文件")
        print(f"成功匹配并复制了 {matched_files} 个文件到目标文件夹")
        print(f"目标文件夹路径: {os.path.abspath(dest_dir)}")

    except Exception as e:
        print(f"发生错误: {str(e)}")


if __name__ == "__main__":
    # 请根据实际情况修改以下路径
    EXCEL_FILE_PATH = r"C:\Users\user\Desktop\三都导入\9.9宿舍导入for美辰.xlsx"  # 包含姓名的Excel文件路径
    SOURCE_DIRECTORY = r"C:\Users\user\Desktop\三都导入\images"  # 源图片文件夹路径
    DESTINATION_DIRECTORY = "matched_images"  # 目标文件夹路径

    # 调用函数执行筛选和复制操作
    filter_images_by_name(EXCEL_FILE_PATH, SOURCE_DIRECTORY, DESTINATION_DIRECTORY)
