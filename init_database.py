# -*- coding: utf-8 -*-
"""
百应直播流量数据处理与入库脚本
功能：拆分合并百应直播流量数据并入库到baiyin_data数据库
"""

import pandas as pd
import os
import re
from datetime import datetime
import glob
import pymysql
import traceback

# 数据库配置
DB_CONFIG = {
    'host': 'localhost',
    'user': 'root',
    'password': '123456',
    'charset': 'utf8mb4'
}

# 数据库名
DATABASE_NAME = 'baiyin_data'

# 账号名称映射
ACCOUNT_MAPPING = {
    '椰子': '弹动个人护理旗舰店',
    '鱼子酱': '弹动官方旗舰店'
}

# 数据目录
DATA_DIR = r"D:\python project\excel_to_mysql\百应直播流量数据"


def create_database_and_tables():
    """创建数据库"""
    print("=" * 50)
    print("步骤1: 创建数据库")
    print("=" * 50)

    # 连接MySQL服务器
    connection = pymysql.connect(**DB_CONFIG)
    try:
        with connection.cursor() as cursor:
            # 创建数据库
            cursor.execute(f"CREATE DATABASE IF NOT EXISTS {DATABASE_NAME} CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci")
            print(f"[OK] 数据库 {DATABASE_NAME} 创建成功")

        connection.commit()
        return True

    except Exception as e:
        print(f"创建数据库时出错: {e}")
        traceback.print_exc()
        return False
    finally:
        connection.close()


def truncate_all_tables():
    """清空所有数据表"""
    print("=" * 50)
    print("清空所有数据表")
    print("=" * 50)

    connection = pymysql.connect(**DB_CONFIG, database=DATABASE_NAME)
    try:
        with connection.cursor() as cursor:
            # 获取所有表名
            cursor.execute("SHOW TABLES")
            tables = [t[0] for t in cursor.fetchall()]

            if tables:
                # 禁用外键检查
                cursor.execute("SET FOREIGN_KEY_CHECKS = 0")
                # 清空所有表
                for table in tables:
                    cursor.execute(f"TRUNCATE TABLE `{table}`")
                    print(f"  [OK] 表 {table} 已清空")
                # 重新启用外键检查
                cursor.execute("SET FOREIGN_KEY_CHECKS = 1")
                print(f"  共清空 {len(tables)} 个表")
            else:
                print("  没有表需要清空")

        connection.commit()
        return True

    except Exception as e:
        print(f"清空表时出错: {e}")
        traceback.print_exc()
        return False
    finally:
        connection.close()


def create_table_for_df(cursor, table_name, df):
    """根据DataFrame的列动态创建表，只在表不存在时才创建"""
    # 清理列名：替换特殊字符为下划线
    clean_columns = []
    for col in df.columns:
        clean_col = col.replace('-', '_').replace('(', '').replace(')', '').replace(' ', '_')
        clean_columns.append(clean_col)

    df.columns = clean_columns

    # 确定联合主键列
    if table_name == 'traffic_trend':
        # traffic_trend表：时间 + 账号名称
        primary_key_cols = ['时间', '账号名称']
    else:
        # 其他表：直播结束时间 + 账号名称
        primary_key_cols = ['直播结束时间', '账号名称']

    # 检查表是否存在
    cursor.execute(f"SHOW TABLES LIKE '{table_name}'")
    table_exists = cursor.fetchone() is not None

    if not table_exists:
        # 构建CREATE TABLE语句
        columns_def = []
        for col in df.columns:
            if col in primary_key_cols:
                # 主键列使用 VARCHAR(255)
                columns_def.append(f"`{col}` VARCHAR(255)")
            else:
                columns_def.append(f"`{col}` TEXT")

        # 确保主键列存在
        existing_pk_cols = [c for c in primary_key_cols if c in df.columns]
        if existing_pk_cols:
            pk_def = f"PRIMARY KEY ({', '.join(['`'+c+'`' for c in existing_pk_cols])})"
            columns_def.insert(0, pk_def)

        create_sql = f"CREATE TABLE IF NOT EXISTS `{table_name}` ({', '.join(columns_def)}) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4"
        cursor.execute(create_sql)
        print(f"  [OK] 表 {table_name} 已创建 (联合主键: {', '.join(primary_key_cols)})")
    else:
        print(f"  表 {table_name} 已存在，跳过创建")


def parse_filename(filename):
    """
    解析文件名，提取直播间名称、直播结束时间和数据下载时间
    """
    pattern = r'直播间详情页_整场数据下载_(\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2})\((.+)_(\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2})\)\.xlsx'
    match = re.match(pattern, filename)

    if match:
        download_time = match.group(1).replace('_', ' ')
        live_name = match.group(2)
        end_time = match.group(3).replace('_', ' ')
        return {
            'download_time': download_time,
            'live_name': live_name,
            'end_time': end_time,
            'filename': filename
        }
    return None


def parse_trend_filename(filename):
    """
    解析流量趋势文件名
    """
    pattern = r'直播详情页_.*?_流量综合趋势分析下载_数据更新日期(\d{4}-\d{2}-\d{2})(?:\s*\((\d+)\))?\.xlsx'
    match = re.match(pattern, filename)

    if match:
        update_date = match.group(1)
        seq_num = match.group(2) if match.group(2) else ''
        return {
            'update_date': update_date,
            'seq_num': seq_num,
            'filename': filename
        }
    return None


def split_complete_dataframe(df):
    """
    将完整的直播数据DataFrame拆分为三个子表
    """
    live_room_df = pd.DataFrame()
    product_df = pd.DataFrame()
    sku_df = pd.DataFrame()

    live_room_columns = ['商品点击人数', '直播间商品曝光-点击率(人数)', '商品点击-成交转化率(人数)', '客单价']
    product_columns = ["商品名称", "商品图片", "商品编号", "成交金额", "成交件数", "成交人数",
                    "成交订单数", "预售订单数", "预售创建金额", "商品曝光人数", "商品点击人数",
                    "商品曝光-点击率(人数)", "商品点击-成交转化率(人数)", "退款人数", "退款金额", "退款订单数"]
    sku_columns = ["商品编号", "商品名称", "sku名称", "sku图片", "成交金额", "成交件数", "成交人数",
                "成交订单数", "预售订单数", "预售创建金额", "退款人数", "退款金额", "退款订单数", "商品支付GPM"]

    if len(df) > 0:
        first_row = df.iloc[0]
        live_data = {
            '商品点击人数': first_row.iloc[0] if len(first_row) > 0 else None,
            '直播间商品曝光-点击率(人数)': first_row.iloc[1] if len(first_row) > 1 else None,
            '商品点击-成交转化率(人数)': first_row.iloc[2] if len(first_row) > 2 else None,
            '客单价': first_row.iloc[3] if len(first_row) > 3 else None
        }
        live_room_df = pd.DataFrame([live_data])

    current_product_id = None
    current_product_name = None
    current_product_data = None
    in_sku_section = False

    for index, row in df.iloc[1:].iterrows():
        if row.isna().all():
            continue

        if (pd.notna(row.iloc[0]) and
            str(row.iloc[0]).strip() not in ['', '-', 'sku名称', '商品名称'] and
            pd.notna(row.iloc[2]) and
            str(row.iloc[2]).strip() not in ['', '商品编号']):

            if current_product_data is not None:
                product_df = pd.concat([product_df, pd.DataFrame([current_product_data])], ignore_index=True)

            current_product_data = {
                "商品名称": row.iloc[0],
                "商品图片": row.iloc[1] if len(row) > 1 else None,
                "商品编号": row.iloc[2] if len(row) > 2 else None,
                "成交金额": row.iloc[3] if len(row) > 3 else None,
                "成交件数": row.iloc[4] if len(row) > 4 else None,
                "成交人数": row.iloc[5] if len(row) > 5 else None,
                "成交订单数": row.iloc[6] if len(row) > 6 else None,
                "预售订单数": row.iloc[7] if len(row) > 7 else None,
                "预售创建金额": row.iloc[8] if len(row) > 8 else None,
                "商品曝光人数": row.iloc[9] if len(row) > 9 else None,
                "商品点击人数": row.iloc[10] if len(row) > 10 else None,
                "商品曝光-点击率(人数)": row.iloc[11] if len(row) > 11 else None,
                "商品点击-成交转化率(人数)": row.iloc[12] if len(row) > 12 else None,
                "退款人数": row.iloc[13] if len(row) > 13 else None,
                "退款金额": row.iloc[14] if len(row) > 14 else None,
                "退款订单数": row.iloc[15] if len(row) > 15 else None
            }

            current_product_id = row.iloc[2] if len(row) > 2 else None
            current_product_name = row.iloc[0]
            in_sku_section = False
            continue

        if (pd.notna(row.iloc[0]) and
            str(row.iloc[0]).strip() == '-' and
            pd.notna(row.iloc[1]) and
            str(row.iloc[1]).strip() == 'sku名称'):
            in_sku_section = True
            continue

        if in_sku_section:
            if (pd.isna(row.iloc[0]) or str(row.iloc[0]).strip() in ['', '-']) and \
            pd.notna(row.iloc[1]) and str(row.iloc[1]).strip() not in ['', 'sku名称']:

                sku_data = {
                    "商品编号": current_product_id,
                    "商品名称": current_product_name,
                    "sku名称": row.iloc[1],
                    "sku图片": row.iloc[2] if len(row) > 2 else None,
                    "成交金额": row.iloc[3] if len(row) > 3 else None,
                    "成交件数": row.iloc[4] if len(row) > 4 else None,
                    "成交人数": row.iloc[5] if len(row) > 5 else None,
                    "成交订单数": row.iloc[6] if len(row) > 6 else None,
                    "预售订单数": row.iloc[7] if len(row) > 7 else None,
                    "预售创建金额": row.iloc[8] if len(row) > 8 else None,
                    "退款人数": row.iloc[9] if len(row) > 9 else None,
                    "退款金额": row.iloc[10] if len(row) > 10 else None,
                    "退款订单数": row.iloc[11] if len(row) > 11 else None,
                    "商品支付GPM": row.iloc[12] if len(row) > 12 else None
                }

                sku_df = pd.concat([sku_df, pd.DataFrame([sku_data])], ignore_index=True)

    if current_product_data is not None:
        product_df = pd.concat([product_df, pd.DataFrame([current_product_data])], ignore_index=True)

    if not live_room_df.empty:
        live_room_df = live_room_df[live_room_columns]
    if not product_df.empty:
        product_df = product_df[product_columns]
    if not sku_df.empty:
        sku_df = sku_df[sku_columns]

    return live_room_df, product_df, sku_df


def process_excel_files(folder_path, account_name):
    """
    处理文件夹中的所有整场数据Excel文件，按文件修改日期排序
    """
    excel_files = glob.glob(os.path.join(folder_path, '直播间详情页_整场数据下载*.xlsx'))

    file_info_list = []
    valid_files = []

    for file_path in excel_files:
        filename = os.path.basename(file_path)
        file_info = parse_filename(filename)

        if file_info:
            file_info['file_path'] = file_path
            # 获取文件修改时间
            file_info['mtime'] = os.path.getmtime(file_path)
            file_info_list.append(file_info)
            valid_files.append(file_path)

    # 按文件修改日期排序
    file_info_list.sort(key=lambda x: x['mtime'])
    valid_files = [f['file_path'] for f in file_info_list]

    print(f"  找到 {len(valid_files)} 个符合格式的整场数据文件（已按修改日期排序）")

    if not valid_files:
        return {}

    first_file = pd.ExcelFile(valid_files[0])
    all_sheet_names = first_file.sheet_names
    print(f"  发现 {len(all_sheet_names)} 个sheet: {all_sheet_names}")

    merged_data = {sheet_name: [] for sheet_name in all_sheet_names}
    merged_data['直播间总体数据'] = []
    merged_data['商品数据'] = []
    merged_data['SKU数据'] = []

    for file_info in file_info_list:
        file_path = file_info['file_path']

        try:
            excel_data = pd.read_excel(file_path, sheet_name=None)

            live_start_date = None
            if '基本信息' in excel_data:
                basic_info_df = excel_data['基本信息']
                for col in basic_info_df.columns:
                    if '直播时间' in col or '直播时段' in col:
                        time_str = basic_info_df[col].iloc[0] if not basic_info_df.empty else None
                        if time_str and isinstance(time_str, str) and '~' in time_str:
                            start_time_str = time_str.split('~')[0].strip()
                            try:
                                date_part = start_time_str.split('_')[0]
                                live_start_date = pd.to_datetime(date_part).strftime('%Y-%m-%d')
                                break
                            except:
                                pass

            for sheet_name, df in excel_data.items():
                if sheet_name == '商品':
                    live_room_df, product_df, sku_df = split_complete_dataframe(df)

                    for split_df, split_sheet_name in [
                        (live_room_df, '直播间总体数据'),
                        (product_df, '商品数据'),
                        (sku_df, 'SKU数据')
                    ]:
                        if not split_df.empty:
                            split_df = split_df.copy()
                            split_df['来源文件名'] = file_info['filename']
                            split_df['直播间名称'] = file_info['live_name']
                            split_df['直播结束时间'] = file_info['end_time']
                            split_df['数据下载时间'] = file_info['download_time']
                            if live_start_date:
                                split_df['直播开始日期'] = live_start_date
                            merged_data[split_sheet_name].append(split_df)

                else:
                    if sheet_name in merged_data:
                        df = df.copy()
                        df['来源文件名'] = file_info['filename']
                        df['直播间名称'] = file_info['live_name']
                        df['直播结束时间'] = file_info['end_time']
                        df['数据下载时间'] = file_info['download_time']
                        if live_start_date:
                            df['直播开始日期'] = live_start_date
                        merged_data[sheet_name].append(df)

        except Exception as e:
            print(f"  处理文件 {file_info['filename']} 时出错: {e}")
            traceback.print_exc()

    final_merged_data = {}
    for sheet_name, df_list in merged_data.items():
        if df_list:
            try:
                final_merged_data[sheet_name] = pd.concat(df_list, ignore_index=True)
                print(f"  已合并sheet '{sheet_name}'，共 {len(final_merged_data[sheet_name])} 行数据")
            except Exception as e:
                print(f"  合并sheet '{sheet_name}' 时出错: {e}")
                final_merged_data[sheet_name] = pd.DataFrame()
        else:
            final_merged_data[sheet_name] = pd.DataFrame()
            print(f"  sheet '{sheet_name}' 没有数据")

    return final_merged_data


def process_traffic_trend_files(folder_path, account_name):
    """
    处理流量综合趋势分析文件
    """
    excel_files = glob.glob(os.path.join(folder_path, '直播详情页*_流量综合趋势分析下载*.xlsx'))

    all_data = []
    for file_path in excel_files:
        filename = os.path.basename(file_path)
        file_info = parse_trend_filename(filename)

        if not file_info:
            print(f"  无法解析文件名: {filename}")
            continue

        try:
            df = pd.read_excel(file_path)
            if not df.empty:
                df['来源文件名'] = filename
                df['账号名称'] = account_name
                df['数据更新日期'] = file_info['update_date']
                all_data.append(df)
                print(f"  已读取: {filename} ({len(df)} 行)")
        except Exception as e:
            print(f"  处理文件 {filename} 时出错: {e}")

    if all_data:
        merged_df = pd.concat(all_data, ignore_index=True)
        print(f"  流量趋势数据合并完成，共 {len(merged_df)} 行")
        return merged_df
    else:
        return pd.DataFrame()


def save_to_database(df, table_name):
    """保存DataFrame到数据库，同主键数据更新，不同主键数据新增"""
    if df.empty:
        print(f"  表 {table_name} 无数据，跳过")
        return 0

    try:
        # 清理列名：替换特殊字符
        clean_columns = []
        for col in df.columns:
            clean_col = col.replace('-', '_').replace('(', '').replace(')', '').replace(' ', '_')
            clean_columns.append(clean_col)
        df.columns = clean_columns

        # 添加账号名称字段（如果不存在）
        if '账号名称' not in df.columns:
            df['账号名称'] = None

        # 截断过长的字符串
        for col in df.columns:
            if df[col].dtype == 'object':
                df[col] = df[col].astype(str).str[:2000]

        # 使用pymysql直接插入
        connection = pymysql.connect(**DB_CONFIG, database=DATABASE_NAME)
        try:
            with connection.cursor() as cursor:
                # 先创建表
                create_table_for_df(cursor, table_name, df)

                # 构建INSERT ... ON DUPLICATE KEY UPDATE语句
                columns_list = ['`'+c+'`' for c in df.columns]
                placeholders = ', '.join(['%s'] * len(df.columns))
                insert_sql = f"INSERT INTO `{table_name}` ({', '.join(columns_list)}) VALUES ({placeholders})"

                # 构建更新语句：col1=VALUES(col1), col2=VALUES(col2), ...
                update_parts = [f"`{col}`=VALUES(`{col}`)" for col in df.columns]
                update_sql = f"ON DUPLICATE KEY UPDATE {', '.join(update_parts)}"

                full_sql = insert_sql + " " + update_sql

                # 转换为列表格式
                data_tuples = []
                for _, row in df.iterrows():
                    values = tuple(str(v) if pd.notna(v) else '' for v in row)
                    data_tuples.append(values)

                # 使用executemany批量插入/更新
                cursor.executemany(full_sql, data_tuples)
                connection.commit()

                print(f"  [OK] 表 {table_name} 已入库 {len(df)} 行")
                return len(df)
        finally:
            connection.close()

    except Exception as e:
        print(f"  保存表 {table_name} 到数据库时出错: {e}")
        traceback.print_exc()
        return 0


def main():
    """主函数"""
    print("\n" + "=" * 60)
    print("百应直播流量数据处理与入库程序")
    print("=" * 60)

    # 步骤1: 创建数据库和表
    if not create_database_and_tables():
        print("数据库创建失败，程序退出")
        return

    # 步骤1.5: 清空所有表
    truncate_all_tables()

    print("\n" + "=" * 50)
    print("步骤2: 处理数据文件")
    print("=" * 50)

    # 遍历各个直播间目录
    for room_folder, account_name in ACCOUNT_MAPPING.items():
        room_path = os.path.join(DATA_DIR, room_folder)
        if not os.path.exists(room_path):
            print(f"  目录不存在: {room_path}")
            continue

        print(f"\n处理直播间: {room_folder} (账号: {account_name})")

        # 处理整场数据文件
        print(f"\n  2.1 处理整场数据文件...")
        merged_data = process_excel_files(room_path, account_name)

        # 入库整场数据
        print(f"\n  2.2 入库整场数据...")
        table_mapping = {
            '基本信息': 'basic_info',
            '流量&转化-转化漏斗': 'traffic_conversion_funnel',
            '流量分析-渠道分析': 'traffic_analysis_channel',
            '流量&转化-短视频引流': 'traffic_short_video',
            '互动&人群&售后': 'interaction_after_sale',
            '直播间总体数据': 'live_room_summary',
            '商品数据': 'product_data',
            'SKU数据': 'sku_data'
        }

        for sheet_name, table_name in table_mapping.items():
            if sheet_name in merged_data and not merged_data[sheet_name].empty:
                df = merged_data[sheet_name].copy()
                df['账号名称'] = account_name
                save_to_database(df, table_name)

        # 处理流量趋势文件
        print(f"\n  2.3 处理流量趋势文件...")
        trend_df = process_traffic_trend_files(room_path, account_name)
        if not trend_df.empty:
            # 处理时间格式
            if '时间' in trend_df.columns:
                trend_df["datetime"] = pd.to_datetime(trend_df["时间"], format="%Y/%m/%d %H:%M", errors='coerce')
                trend_df["datetime"] = trend_df["datetime"].dt.floor('H')
                trend_df["时间"] = trend_df["datetime"].dt.strftime('%Y-%m-%d %H:00')
                trend_df["日期"] = trend_df["datetime"].dt.strftime('%Y-%m-%d')

            save_to_database(trend_df, 'traffic_trend')

    print("\n" + "=" * 60)
    print("数据处理完成!")
    print("=" * 60)


if __name__ == "__main__":
    main()
