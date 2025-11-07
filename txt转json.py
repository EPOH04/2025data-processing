import json
import requests
import os
import pandas as pd
from urllib.parse import urlparse
from requests.exceptions import RequestException


def load_face_data(txt_path):
    """
    加载TXT文件中的人脸数据（JSON格式）
    :param txt_path: TXT文件路径
    :return: 解析后的人脸数据列表（每个元素为一个人的信息字典）
    """
    try:
        with open(txt_path, 'r', encoding='utf-8') as f:
            # 读取文件内容并去除可能的注释或多余字符（如<! [CDATA[ 和 ]]>）
            content = f.read().strip()
            # 处理CDATA格式（若存在）
            if content.startswith('<! [CDATA['):
                content = content[len('<! [CDATA['):-len(']]>')].strip()
            # 解析JSON数据
            data = json.loads(content)
            # 校验数据结构
            if data.get('statusCode') != 200 or data.get('message') != 'SUCCESS':
                raise ValueError(f"数据请求状态异常：statusCode={data.get('statusCode')}, message={data.get('message')}")
            face_list = data.get('data', [])
            if not isinstance(face_list, list) or len(face_list) == 0:
                raise ValueError("数据中未找到有效人脸信息列表")
            print(f"成功加载 {len(face_list)} 条人脸数据")
            return face_list
    except FileNotFoundError:
        raise FileNotFoundError(f"文件未找到：{txt_path}，请检查路径是否正确")
    except json.JSONDecodeError:
        raise ValueError(f"JSON解析失败：{txt_path}，文件内容可能不是标准JSON格式")
    except Exception as e:
        raise Exception(f"加载数据时出错：{str(e)}")


def download_image(image_url, save_path):
    """
    下载图片并保存到指定路径
    :param image_url: 图片URL
    :param save_path: 保存路径（包含文件名）
    :return: 下载成功返回True，失败返回False
    """
    try:
        # 设置请求头（模拟浏览器，避免部分服务器拒绝爬虫请求）
        headers = {
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
        }
        # 发送GET请求获取图片（超时时间10秒）
        response = requests.get(image_url, headers=headers, timeout=10, stream=True)
        response.raise_for_status()  # 若状态码不是200，抛出HTTPError

        # 保存图片（二进制写入）
        with open(save_path, 'wb') as f:
            for chunk in response.iter_content(chunk_size=1024):
                if chunk:
                    f.write(chunk)
        print(f"✅ 成功下载：{os.path.basename(save_path)}")
        return True
    except RequestException as e:
        print(f"❌ 下载失败 {os.path.basename(save_path)}：{str(e)}")
        return False
    except Exception as e:
        print(f"❌ 保存图片时出错 {os.path.basename(save_path)}：{str(e)}")
        return False


def organize_face_data(txt_path, save_dir="face_images"):
    """
    主函数：整理人脸数据（下载图片+生成表格）
    :param txt_path: TXT文件路径
    :param save_dir: 图片保存文件夹名（默认当前目录下的face_images）
    :return: 成功返回(图片保存目录, 表格路径)，失败返回None
    """
    # 1. 创建图片保存目录（若不存在）
    if not os.path.exists(save_dir):
        os.makedirs(save_dir)
        print(f"创建图片保存目录：{os.path.abspath(save_dir)}")
    else:
        print(f"图片保存目录已存在：{os.path.abspath(save_dir)}")

    # 2. 加载人脸数据
    face_list = load_face_data(txt_path)

    # 3. 初始化表格数据列表
    table_data = []

    # 4. 遍历数据下载图片并记录表格信息
    for idx, face_info in enumerate(face_list, start=1000):  # 数字从1000开始递增
        # 提取关键信息（处理可能的缺失字段）
        user_name = face_info.get('userName', f"未知姓名_{idx}")
        image_url = face_info.get('imageUrl', "")
        user_id = face_info.get('userId', "未知ID")

        # 生成图片文件名（姓名-数字.后缀）
        # 从URL中提取图片后缀（如jpg/png），若无法提取默认用jpg
        parsed_url = urlparse(image_url)
        path_parts = parsed_url.path.split('.')
        suffix = path_parts[-1] if len(path_parts) > 1 and len(path_parts[-1]) <= 5 else 'jpg'
        image_name = f"{user_name}-{idx}.{suffix}"
        save_path = os.path.join(save_dir, image_name)

        # 下载图片
        download_success = download_image(image_url, save_path) if image_url else False

        # 记录表格数据（按顺序）
        table_data.append({
            "序号": idx,
            "姓名": user_name,
            "用户ID": user_id,
            "图片URL": image_url,
            "图片保存路径": os.path.abspath(save_path) if download_success else "下载失败",
            "下载状态": "成功" if download_success else "失败"
        })

    # 5. 生成Excel表格
    df = pd.DataFrame(table_data)
    excel_path = os.path.join(save_dir, "人脸数据信息表.xlsx")
    # 使用ExcelWriter确保中文正常显示
    with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='人脸数据', index=False)
    print(f"\n✅ 表格已生成：{os.path.abspath(excel_path)}")

    # 6. 统计结果
    success_count = sum(1 for data in table_data if data["下载状态"] == "成功")
    total_count = len(table_data)
    print(f"\n=== 数据整理完成 ===")
    print(f"总数据条数：{total_count}")
    print(f"图片下载成功：{success_count}")
    print(f"图片下载失败：{total_count - success_count}")
    print(f"图片保存目录：{os.path.abspath(save_dir)}")
    print(f"表格文件路径：{os.path.abspath(excel_path)}")

    return os.path.abspath(save_dir), os.path.abspath(excel_path)


if __name__ == "__main__":
    # -------------------------- 请根据实际情况修改以下参数 --------------------------
    TXT_FILE_PATH = "滕州英才.txt"  # TXT文件路径（若文件不在当前目录，需写绝对路径，如"D:/data/86中人脸数据.txt"）
    IMAGE_SAVE_DIR = "人脸图片3"  # 图片保存文件夹名（默认在当前目录下创建）
    # -----------------------------------------------------------------------------

    try:
        organize_face_data(TXT_FILE_PATH, IMAGE_SAVE_DIR)
    except Exception as e:
        print(f"\n❌ 程序运行失败：{str(e)}")