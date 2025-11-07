import os
import pandas as pd


def rename_photos(excel_path, photos_folder):
    """
    根据Excel中的姓名和手机号批量重命名照片，并生成缺失照片的记录表格

    参数:
        excel_path: Excel文件路径，包含"姓名"和"手机号"列
        photos_folder: 存放照片的文件夹路径
    """
    try:
        # 读取Excel文件
        df = pd.read_excel(excel_path)

        # 检查是否包含必要的列
        required_columns = ['姓名', '手机号']
        if not all(col in df.columns for col in required_columns):
            print("错误: Excel文件必须包含'姓名'和'手机号'列")
            return

        # 获取照片文件夹中的所有文件
        all_files = os.listdir(photos_folder)

        # 记录重命名结果和缺失照片的信息
        renamed_count = 0
        not_found_count = 0
        missing_photos = []  # 存储缺失照片的记录（姓名和手机号）

        # 遍历Excel中的每一行
        for index, row in df.iterrows():
            name = str(row['姓名']).strip()
            phone = str(row['手机号']).strip()

            # 查找以姓名命名的文件
            found = False
            for filename in all_files:
                # 分离文件名和扩展名
                file_base, file_ext = os.path.splitext(filename)

                # 检查文件名是否与姓名匹配（不考虑扩展名）
                if file_base.strip() == name:
                    # 构建新的文件名
                    new_filename = f"{name}-{phone}{file_ext}"
                    old_path = os.path.join(photos_folder, filename)
                    new_path = os.path.join(photos_folder, new_filename)

                    # 重命名文件
                    os.rename(old_path, new_path)
                    print(f"已重命名: {filename} -> {new_filename}")
                    renamed_count += 1
                    found = True
                    break

            if not found:
                not_found_count += 1
                # 保存完整信息到缺失列表
                missing_photos.append({
                    '姓名': name,
                    '手机号': phone
                })
                print(f"未找到: {name} 的照片文件")

        # 生成缺失照片的Excel表格
        if missing_photos:
            # 创建DataFrame
            missing_df = pd.DataFrame(missing_photos)

            # 生成保存路径（与原Excel同目录）
            excel_dir = os.path.dirname(excel_path)
            missing_report_path = os.path.join(excel_dir, "无对应照片的记录.xlsx")

            # 保存为Excel文件
            missing_df.to_excel(missing_report_path, index=False)
            print(f"\n已生成缺失照片记录表格: {missing_report_path}")

        # 输出统计结果
        print("\n重命名完成!")
        print(f"成功重命名: {renamed_count} 个文件")
        print(f"未找到对应照片: {not_found_count} 个")

    except Exception as e:
        print(f"发生错误: {str(e)}")


if __name__ == "__main__":
    # 请根据实际情况修改以下路径
    excel_file_path = r"C:\Users\user\Desktop\三都导入\2025年新进人员名单(1).xlsx"  # Excel文件路径
    photos_directory = r"C:\Users\user\Desktop\三都导入\2025新老师照片"  # 照片存放的文件夹路径

    # 执行重命名操作
    rename_photos(excel_file_path, photos_directory)

