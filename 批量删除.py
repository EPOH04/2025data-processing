import os

# 照片文件夹路径，替换为实际路径
folder_path = r'C:\Users\user\Desktop\三都导入\2025初一校园一卡通学生照'

for filename in os.listdir(folder_path):
    file_path = os.path.join(folder_path, filename)
    # 仅处理无扩展名的文件（判断是否包含 . ）
    if os.path.isfile(file_path) and '.' not in filename:
        new_path = os.path.join(folder_path, f"{filename}.jpg")
        os.rename(file_path, new_path)
        print(f"已恢复扩展名：{filename} -> {new_path}")


