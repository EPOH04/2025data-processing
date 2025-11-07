import pandas as pd
import json


def extract_dorm_info_from_txt(txt_path):
    """
    从包含JSON数据的TXT文件中提取学生姓名和宿舍信息
    :param txt_path: TXT文件路径
    :return: 字典，键为姓名，值为"楼栋/宿舍"格式的字符串
    """
    try:
        # 读取TXT文件内容
        with open(txt_path, 'r', encoding='utf-8') as f:
            txt_content = f.read()

        # 解析JSON数据
        data = json.loads(txt_content)

        # 提取学生信息（根据JSON结构调整键名）
        student_dorm_dict = {}
        # 假设JSON结构为data -> content列表，每个元素包含学生信息
        for student in data.get('data', {}).get('content', []):
            name = student.get('name')
            building = student.get('buildingName')
            dormitory = student.get('dormitoryName')

            if name and building and dormitory:
                student_dorm_dict[name] = f"{building}/{dormitory}"
            else:
                print(f"警告：不完整的学生信息 - 姓名: {name}, 楼栋: {building}, 宿舍: {dormitory}")

        return student_dorm_dict

    except FileNotFoundError:
        print(f"错误：未找到文件 {txt_path}")
        return {}
    except json.JSONDecodeError:
        print(f"错误：TXT文件中的JSON格式不正确")
        return {}
    except Exception as e:
        print(f"处理文件时出错: {str(e)}")
        return {}


def add_dorm_to_excel(excel_path, txt_path, output_path):
    """
    将提取的宿舍信息添加到Excel文件的新列中
    :param excel_path: 原始Excel文件路径
    :param txt_path: 包含JSON数据的TXT文件路径
    :param output_path: 结果保存路径
    """
    # 提取宿舍信息
    dorm_info = extract_dorm_info_from_txt(txt_path)
    if not dorm_info:
        print("无法提取有效的宿舍信息，程序终止")
        return

    print(f"成功提取 {len(dorm_info)} 条学生宿舍信息")

    # 读取Excel文件
    try:
        df = pd.read_excel(excel_path, engine='openpyxl')
    except FileNotFoundError:
        print(f"错误：未找到Excel文件 {excel_path}")
        return
    except Exception as e:
        print(f"读取Excel文件时出错: {str(e)}")
        return

    # 检查Excel中是否有"姓名"列
    if "姓名" not in df.columns:
        print("错误：Excel文件中未找到'姓名'列")
        return

    # 添加新列并匹配宿舍信息
    df["楼栋/宿舍"] = df["姓名"].map(dorm_info)

    # 检查未匹配的姓名
    missing_names = df[df["楼栋/宿舍"].isna()]["姓名"].tolist()
    if missing_names:
        print(f"\n以下 {len(missing_names)} 名学生未找到对应的宿舍信息：")
        for name in missing_names[:10]:  # 只显示前10个，避免输出过长
            print(f"- {name}")
        if len(missing_names) > 10:
            print(f"- ... 还有 {len(missing_names) - 10} 名学生未显示")

    # 保存结果到新的Excel文件
    try:
        df.to_excel(output_path, index=False, engine='openpyxl')
        print(f"\n处理完成！结果已保存至 {output_path}")
        print(f"共处理 {len(df)} 条记录，成功匹配 {len(df) - len(missing_names)} 条")
    except Exception as e:
        print(f"保存Excel文件时出错: {str(e)}")


# --------------------------
# 配置文件路径（请根据实际情况修改）
# --------------------------
EXCEL_FILE_PATH = "人脸数据信息表.xlsx"  # 原始Excel文件路径
TXT_FILE_PATH = "学生宿舍.txt"  # 包含JSON数据的TXT文件路径
OUTPUT_FILE_PATH = "人脸数据信息表_带宿舍信息2.xlsx"  # 结果保存路径

# 执行主函数
if __name__ == "__main__":
    add_dorm_to_excel(EXCEL_FILE_PATH, TXT_FILE_PATH, OUTPUT_FILE_PATH)
