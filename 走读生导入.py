import pandas as pd
import numpy as np


def filter_unique_people(file1, file2, file3,
                         sheet1=None, sheet2=None, sheet3=None,
                         name_col1='姓名', name_col2='姓名', name_col3='姓名'):
    """
    从第一个表格中筛选出不在第二个和第三个表格中的人员信息
    """

    # 通用读取函数，确保返回DataFrame
    def read_excel_safe(file_path, sheet_name=None):
        try:
            # 读取Excel文件
            data = pd.read_excel(file_path, sheet_name=sheet_name)

            # 如果返回的是字典（多个工作表），且未指定工作表，则取第一个
            if isinstance(data, dict):
                if sheet_name is None:
                    # 获取第一个工作表的名称
                    first_sheet = next(iter(data.keys()))
                    print(f"警告：文件'{file_path}'包含多个工作表，自动使用第一个工作表：{first_sheet}")
                    return data[first_sheet]
                else:
                    raise ValueError(f"文件'{file_path}'中不存在名为'{sheet_name}'的工作表")
            return data
        except Exception as e:
            raise ValueError(f"读取文件'{file_path}'失败：{str(e)}")

    # 读取第一个表格
    if file1.endswith(('.xlsx', '.xls')):
        df1 = read_excel_safe(file1, sheet1)
    elif file1.endswith('.csv'):
        df1 = pd.read_csv(file1)
    else:
        raise ValueError("不支持的文件格式")

    # 读取第二个表格
    if file2.endswith(('.xlsx', '.xls')):
        df2 = read_excel_safe(file2, sheet2)
    elif file2.endswith('.csv'):
        df2 = pd.read_csv(file2)
    else:
        raise ValueError("不支持的文件格式")

    # 读取第三个表格
    if file3.endswith(('.xlsx', '.xls')):
        df3 = read_excel_safe(file3, sheet3)
    elif file3.endswith('.csv'):
        df3 = pd.read_csv(file3)
    else:
        raise ValueError("不支持的文件格式")

    # 验证数据类型
    for df, name in [(df1, "第一个表格"), (df2, "第二个表格"), (df3, "第三个表格")]:
        if not isinstance(df, pd.DataFrame):
            raise TypeError(f"{name}的数据格式不正确，预期DataFrame，实际得到{type(df)}")

    # 检查姓名列是否存在
    for df, col, name in [(df1, name_col1, "第一个表格"),
                          (df2, name_col2, "第二个表格"),
                          (df3, name_col3, "第三个表格")]:
        if col not in df.columns:
            raise ValueError(f"{name}中不存在名为'{col}'的列，可用列名: {', '.join(df.columns)}")

    # 处理可能的空格问题和空值
    df1[name_col1] = df1[name_col1].fillna('').str.strip()
    df2[name_col2] = df2[name_col2].fillna('').str.strip()
    df3[name_col3] = df3[name_col3].fillna('').str.strip()

    # 获取第二个和第三个表格中的所有姓名
    names_to_exclude = set(df2[name_col2].unique()) | set(df3[name_col3].unique())
    # 移除空字符串
    names_to_exclude.discard('')

    # 筛选出仅存在于第一个表格中的人员
    unique_people = df1[~df1[name_col1].isin(names_to_exclude) & (df1[name_col1] != '')]

    return unique_people


if __name__ == "__main__":
    # 配置文件路径和参数
    file1_path = r"C:\Users\user\Desktop\三都导入\9.1人员信息.xlsx"
    file2_path = r"C:\Users\user\Desktop\三都导入\sql查询结果UTF8编码-cf10d3f2bd2e47c7ae7dbf331dcf9921.xlsx"
    file3_path = r"C:\Users\user\Desktop\三都导入\走读生导入.xlsx"

    # 根据实际情况设置工作表名和姓名列名
    sheet1_name = "广州市第八十六中学（高中部）学生信息表"
    sheet2_name = None  # 如果第二个表格只有一个工作表，可以设为None
    sheet3_name = "学生信息表模板（非行政班）"

    # 请根据实际表格中的列名修改以下参数
    name_col1 = "姓名"  # 第一个表格的姓名列
    name_col2 = "姓名"  # 第二个表格的姓名列
    name_col3 = "姓名"  # 第三个表格的姓名列

    try:
        # 获取仅存在于第一个表格的人员信息
        result = filter_unique_people(
            file1_path, file2_path, file3_path,
            sheet1=sheet1_name,
            sheet2=sheet2_name,
            sheet3=sheet3_name,
            name_col1=name_col1,
            name_col2=name_col2,
            name_col3=name_col3
        )

        # 打印结果信息
        print(f"第一个表格总人数: {len(pd.read_excel(file1_path, sheet_name=sheet1_name))}")
        print(f"筛选后仅存在于第一个表格的人数: {len(result)}")

        # 保存结果到Excel文件
        output_file = r"C:\Users\user\Desktop\三都导入\仅存在于第一个表格的人员信息.xlsx"
        result.to_excel(output_file, index=False)
        print(f"筛选结果已保存到: {output_file}")

        # 显示前10条结果
        print("\n前10条结果:")
        print(result.head(10))

    except Exception as e:
        print(f"处理过程中出错: {str(e)}")
