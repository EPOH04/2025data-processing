import os
import pandas as pd

# 照片文件夹路径
photo_folder = r'C:\Users\user\Desktop\三都导入\2025初一校园一卡通学生照'
# Excel 文件路径
excel_file_path = r'C:\Users\user\Desktop\三都导入\初一信息导入.xlsx'

# 检查照片文件夹路径是否存在
if not os.path.exists(photo_folder):
    print(f"照片文件夹路径 {photo_folder} 不存在。")
    exit(1)

# 检查 Excel 文件路径是否存在
if not os.path.exists(excel_file_path):
    print(f"Excel 文件路径 {excel_file_path} 不存在。")
    exit(1)

# 读取 Excel 文件
try:
    df = pd.read_excel(excel_file_path)
except Exception as e:
    print(f"读取 Excel 文件时出现错误: {e}")
    exit(1)

# 检查 DataFrame 中是否包含必要的列
required_columns = ['姓名', '学号', '班级']
missing_columns = [col for col in required_columns if col not in df.columns]
if missing_columns:
    print(f"Excel 表格中缺少以下列: {missing_columns}")
    exit(1)

# 遍历 DataFrame 中的每一行
for index, row in df.iterrows():
    name = row['姓名']
    student_id = row['学号']
    class_name = str(row['班级'])  # 将班级转换为字符串类型

    # 构造照片文件名，尝试多种常见的照片格式
    photo_extensions = ['.jpg', '.jpeg', '.png']
    found_photo = False
    for ext in photo_extensions:
        photo_name = f'{name}{ext}'
        old_photo_path = os.path.join(photo_folder, photo_name)

        # 检查照片是否存在
        if os.path.exists(old_photo_path):
            found_photo = True
            # 构造新的照片文件名
            new_photo_name = f'{name}-{student_id}{ext}'
            # 构造班级文件夹路径
            class_folder = os.path.join(photo_folder, class_name)
            if not os.path.exists(class_folder):
                os.makedirs(class_folder)
            new_photo_path = os.path.join(class_folder, new_photo_name)
            # 重命名并移动照片
            try:
                os.rename(old_photo_path, new_photo_path)
                print(f"成功处理照片: {old_photo_path} -> {new_photo_path}")
            except Exception as e:
                print(f"重命名照片 {old_photo_path} 时出现错误: {e}")
            break

    if not found_photo:
        print(f"未找到姓名为 {name} 的照片")