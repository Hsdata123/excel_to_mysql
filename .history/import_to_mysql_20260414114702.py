# -*- coding: utf-8 -*-
"""
Excel数据导入MySQL脚本
用于将excel_to_mysql目录下的数据文件导入到qianchuan_sucai数据库
"""

import os
import pandas as pd
import pymysql
from datetime import datetime
import re


# 数据库配置
DB_CONFIG = {
    'host': 'localhost',
    'user': 'root',
    'password': '123456',
    'database': 'qianchuan_sucai',
    'charset': 'utf8mb4'
}

# 数据源目录配置
DATA_SOURCES = [
    {
        'name': '弹动个人护理旗舰店',
        'path': r'D:\python project\excel_to_mysql\弹动个人护理旗舰店'
    },
    {
        'name': '弹动官方旗舰店',
        'path': r'D:\python project\excel_to_mysql\弹动官方旗舰店'
    }
]


def get_db_connection():
    """获取数据库连接"""
    return pymysql.connect(**DB_CONFIG)


def get_table_columns(file_type):
    """根据文件类型返回表名和列定义"""
    table_configs = {
        '追投数据': {
            'table_name': 't_zhuotou_data',
            'columns': {
                '调控任务ID': 'VARCHAR(50)',
                '调控任务名称': 'VARCHAR(255)',
                '调控状态': 'VARCHAR(20)',
                '创建时间': 'DATETIME',
                '日期': 'DATE',
                '调控展示次数': 'BIGINT',
                '调控点击次数': 'BIGINT',
                '调控点击率': 'DECIMAL(10,4)',
                '调控转化率': 'DECIMAL(10,4)',
                '调控消耗': 'DECIMAL(15,2)',
                '调控成交订单数': 'INT',
                '调控成交金额': 'DECIMAL(15,2)',
                '调控支付ROI': 'DECIMAL(10,4)',
                '调控成交订单成本': 'DECIMAL(15,2)',
                '调控用户实际支付金额': 'DECIMAL(15,2)',
                '调控成交成本': 'DECIMAL(15,2)',
                '调控成交人数': 'INT'
            },
            'primary_key': ['调控任务ID', '日期']
        },
        '直播间画面数据': {
            'table_name': 't_live_room_data',
            'columns': {
                '抖音号展示id': 'VARCHAR(50)',
                '抖音号名称': 'VARCHAR(255)',
                '日期': 'DATE',
                '整体消耗': 'DECIMAL(15,2)',
                '整体支付ROI': 'DECIMAL(10,4)',
                '整体成交金额': 'DECIMAL(15,2)',
                '整体成交订单数': 'INT',
                '用户实际支付金额': 'DECIMAL(15,2)',
                '智能优惠券金额': 'DECIMAL(15,2)',
                '电商平台补贴金额': 'DECIMAL(15,2)',
                '整体展示次数': 'BIGINT',
                '整体点击率': 'DECIMAL(10,4)',
                '整体点击次数': 'BIGINT',
                '整体转化率': 'DECIMAL(10,4)',
                '整体成交金额占比': 'DECIMAL(10,4)',
                '整体消耗占比': 'DECIMAL(10,4)',
                '基础消耗': 'DECIMAL(15,2)',
                '整体点击单价': 'DECIMAL(15,2)',
                '整体成交订单成本': 'DECIMAL(15,2)',
                '整体千次展现费用': 'DECIMAL(15,2)',
                '整体预售订单数': 'INT',
                '整体未完结预售订单预估金额': 'DECIMAL(15,2)',
                '整体预售订单金额': 'DECIMAL(15,2)',
                '净成交ROI': 'DECIMAL(10,4)',
                '净成交金额': 'DECIMAL(15,2)',
                '净成交订单数': 'INT',
                '净成交订单成本': 'DECIMAL(15,2)',
                '用户实际支付净成交金额': 'DECIMAL(15,2)',
                '智能优惠券未退款金额': 'DECIMAL(15,2)',
                '电商平台补贴未退款金额': 'DECIMAL(15,2)',
                '净成交金额结算率': 'DECIMAL(10,4)',
                '净成交订单结算率': 'DECIMAL(10,4)',
                '1小时内退款订单数': 'INT',
                '1小时内退款金额': 'DECIMAL(15,2)',
                '1小时内退款率': 'DECIMAL(10,4)',
                '新增粉丝数': 'INT',
                '直播间评论次数': 'INT',
                '直播间点赞次数': 'INT',
                '追投调控消耗': 'DECIMAL(15,2)',
                '追投调控成交订单数': 'INT',
                '追投调控成交金额': 'DECIMAL(15,2)',
                '追投调控支付ROI': 'DECIMAL(10,4)',
                '追投调控展示次数': 'BIGINT',
                '追投调控点击率': 'DECIMAL(10,4)',
                '追投调控点击次数': 'BIGINT',
                '追投调控转化率': 'DECIMAL(10,4)',
                '追投调控用户实际支付金额': 'DECIMAL(15,2)',
                '追投调控成交智能优惠券金额': 'DECIMAL(15,2)',
                '追投调控电商平台补贴金额': 'DECIMAL(15,2)',
                '追投调控未完结预售订单预估金额': 'DECIMAL(15,2)',
                '追投调控成交成本': 'DECIMAL(15,2)',
                '追投调控成交人数': 'INT'
            },
            'primary_key': ['抖音号展示id', '日期']
        },
        '创意数据': {
            'table_name': 't_other_creative_data',
            'columns': {
                '其他创意ID': 'VARCHAR(50)',
                '日期': 'DATE',
                '整体消耗': 'DECIMAL(15,2)',
                '整体成交金额': 'DECIMAL(15,2)',
                '消耗占比': 'DECIMAL(10,4)',
                '用户实际支付金额': 'DECIMAL(15,2)',
                '平台优惠金额': 'DECIMAL(15,2)',
                '整体成交订单数': 'INT',
                '预付订单数': 'INT',
                '预付订单金额': 'DECIMAL(15,2)',
                '待支付订单预估金额': 'DECIMAL(15,2)'
            },
            'primary_key': ['日期']
        },
        '素材消耗数据': {
            'table_name': 't_material_data',
            'columns': {
                '素材ID': 'VARCHAR(50)',
                '素材创建时间': 'VARCHAR(50)',
                '全域素材视频类型': 'VARCHAR(50)',
                '全域素材视频名称': 'VARCHAR(255)',
                '日期': 'DATE',
                '整体消耗': 'DECIMAL(15,2)',
                '整体支付ROI': 'DECIMAL(10,4)',
                '整体成交金额': 'DECIMAL(15,2)',
                '整体成交订单数': 'INT',
                '整体成交订单成本': 'DECIMAL(15,2)',
                '用户实际支付金额': 'DECIMAL(15,2)',
                '智能优惠券金额': 'DECIMAL(15,2)',
                '电商平台补贴金额': 'DECIMAL(15,2)',
                '整体展现次数': 'BIGINT',
                '整体点击率': 'DECIMAL(10,4)',
                '整体点击次数': 'BIGINT',
                '整体转化率': 'DECIMAL(10,4)',
                '基础消耗': 'DECIMAL(15,2)',
                '整体成交金额占比': 'DECIMAL(10,4)',
                '整体消耗占比': 'DECIMAL(10,4)',
                '整体点击单价': 'DECIMAL(15,2)',
                '整体预售订单金额': 'DECIMAL(15,2)',
                '整体千次展现费用': 'DECIMAL(15,2)',
                '整体预售订单数': 'INT',
                '整体未完结预售订单预估金额': 'DECIMAL(15,2)',
                '净成交ROI': 'DECIMAL(10,4)',
                '净成交金额': 'DECIMAL(15,2)',
                '净成交订单数': 'INT',
                '净成交订单成本': 'DECIMAL(15,2)',
                '用户实际支付净成交金额': 'DECIMAL(15,2)',
                '智能优惠券未退款金额': 'DECIMAL(15,2)',
                '电商平台补贴未退款金额': 'DECIMAL(15,2)',
                '净成交金额结算率': 'DECIMAL(10,4)',
                '净成交订单结算率': 'DECIMAL(10,4)',
                '1小时内退款订单数': 'INT',
                '1小时内退款金额': 'DECIMAL(15,2)',
                '1小时内退款率': 'DECIMAL(10,4)',
                '视频点赞数': 'BIGINT',
                '新增粉丝数': 'INT',
                '平均观看时长': 'DECIMAL(15,2)',
                '视频播放数': 'BIGINT',
                '视频完播数': 'BIGINT',
                '视频完播率': 'DECIMAL(10,4)',
                '视频评论数': 'INT',
                '2秒播放率': 'DECIMAL(10,4)',
                '3秒播放率': 'DECIMAL(10,4)',
                '5秒播放率': 'DECIMAL(10,4)',
                '10秒播放率': 'DECIMAL(10,4)',
                '追投调控消耗': 'DECIMAL(15,2)',
                '追投调控成交订单数': 'INT',
                '追投调控成交金额': 'DECIMAL(15,2)',
                '追投调控支付ROI': 'DECIMAL(10,4)',
                '追投调控展示次数': 'BIGINT',
                '追投调控点击率': 'DECIMAL(10,4)',
                '追投调控点击次数': 'BIGINT',
                '追投调控转化率': 'DECIMAL(10,4)',
                '追投调控用户实际支付金额': 'DECIMAL(15,2)',
                '追投调控成交智能优惠券金额': 'DECIMAL(15,2)',
                '追投调控电商平台补贴金额': 'DECIMAL(15,2)',
                '追投调控未完结预售订单预估金额': 'DECIMAL(15,2)',
                '追投调控成交成本': 'DECIMAL(15,2)',
                '追投调控成交人数': 'INT'
            },
            'primary_key': ['素材ID', '日期']
        }
    }
    return table_configs[file_type]


def determine_file_type(filepath):
    """根据文件内容判断文件类型"""
    try:
        df = pd.read_excel(filepath, nrows=2)
        columns = df.columns.tolist()
        col_count = len(columns)

        # 根据列数和列名判断文件类型
        # 追投数据: 包含"调控任务ID"
        # 直播间画面数据: 52列左右，包含"抖音号展示id"
        # 创意数据: 11列左右，包含"其他创意"
        # 素材消耗数据: 62列左右，包含"素材ID"

        col_str = str(columns)

        if '调控任务ID' in col_str:
            return '追投数据'
        elif col_count >= 30 and '抖音号展示id' in col_str:
            return '直播间画面数据'
        elif col_count <= 15 and '其他创意' in col_str:
            return '创意数据'
        elif col_count >= 40 and '素材ID' in col_str:
            return '素材消耗数据'

        # 备用：根据文件名判断
        filename = os.path.basename(filepath)
        if '调控' in filename:
            return '追投数据'

    except Exception as e:
        print(f"  判断文件类型失败: {e}")

    return None


def clean_numeric_value(value):
    """清洗数值字段"""
    if pd.isna(value) or value == '-' or value == '':
        return None
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        value = value.replace(',', '').replace('%', '').strip()
        try:
            return float(value)
        except:
            return None
    return None


def clean_date_value(value):
    """清洗日期字段"""
    if pd.isna(value) or value == '全部' or value == '' or value == '-':
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, str):
        if value in ['全部', '-', '']:
            return None
        try:
            return pd.to_datetime(value).date()
        except:
            return None
    return None


def create_table(cursor, table_config):
    """创建表（如果存在则删除重建）"""
    table_name = table_config['table_name']
    columns = table_config['columns']
    primary_key = table_config['primary_key']

    # 先删除表（如果存在）
    cursor.execute(f"DROP TABLE IF EXISTS `{table_name}`")
    print(f"表 {table_name} 已删除")

    # 构建列定义
    col_defs = []
    for col_name, col_type in columns.items():
        col_defs.append(f"`{col_name}` {col_type}")

    # 添加主键
    pk_cols = ', '.join([f"`{col}`" for col in primary_key])
    col_defs.append(f"PRIMARY KEY ({pk_cols})")

    # 创建表SQL
    sql = f"CREATE TABLE IF NOT EXISTS `{table_name}` ({', '.join(col_defs)}) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4"

    cursor.execute(sql)
    print(f"表 {table_name} 已创建")


def get_column_mapping_by_index(file_type):
    """根据文件类型返回列名到索引的映射（索引从0开始）"""
    # 追投数据: 调控任务ID=0, 日期=4 (注意：第3列是调控状态不是日期)
    # 直播间画面数据: 抖音号展示ID=0, 日期=2
    # 创意数据: 其他创意ID=0, 日期=1
    # 素材消耗数据: 素材ID=0, 日期=4

    mappings = {
        '追投数据': {
            '调控任务ID': 0,
            '调控任务名称': 1,
            '调控状态': 2,
            '创建时间': 3,
            '日期': 4,
            '调控展示次数': 5,
            '调控点击次数': 6,
            '调控点击率': 7,
            '调控转化率': 8,
            '调控消耗': 9,
            '调控成交订单数': 10,
            '调控成交金额': 11,
            '调控支付ROI': 12,
            '调控成交订单成本': 13,
            '调控用户实际支付金额': 14,
            '调控成交成本': 15,
            '调控成交人数': 16
        },
        '直播间画面数据': {
            '抖音号展示id': 0,
            '抖音号名称': 1,
            '日期': 2,
            '整体消耗': 3,
            '整体支付ROI': 4,
            '整体成交金额': 5,
            '整体成交订单数': 6,
            '用户实际支付金额': 7,
            '智能优惠券金额': 8,
            '电商平台补贴金额': 9,
            '整体展示次数': 10,
            '整体点击率': 11,
            '整体点击次数': 12,
            '整体转化率': 13,
            '整体成交金额占比': 14,
            '整体消耗占比': 15,
            '基础消耗': 16,
            '整体点击单价': 17,
            '整体成交订单成本': 18,
            '整体千次展现费用': 19,
            '整体预售订单数': 20,
            '整体未完结预售订单预估金额': 21,
            '整体预售订单金额': 22,
            '净成交ROI': 23,
            '净成交金额': 24,
            '净成交订单数': 25,
            '净成交订单成本': 26,
            '用户实际支付净成交金额': 27,
            '智能优惠券未退款金额': 28,
            '电商平台补贴未退款金额': 29,
            '净成交金额结算率': 30,
            '净成交订单结算率': 31,
            '1小时内退款订单数': 32,
            '1小时内退款金额': 33,
            '1小时内退款率': 34,
            '新增粉丝数': 35,
            '直播间评论次数': 36,
            '直播间点赞次数': 37,
            '追投调控消耗': 38,
            '追投调控成交订单数': 39,
            '追投调控成交金额': 40,
            '追投调控支付ROI': 41,
            '追投调控展示次数': 42,
            '追投调控点击率': 43,
            '追投调控点击次数': 44,
            '追投调控转化率': 45,
            '追投调控用户实际支付金额': 46,
            '追投调控成交智能优惠券金额': 47,
            '追投调控电商平台补贴金额': 48,
            '追投调控未完结预售订单预估金额': 49,
            '追投调控成交成本': 50,
            '追投调控成交人数': 51
        },
        '创意数据': {
            '其他创意ID': 0,
            '日期': 1,
            '整体消耗': 2,
            '整体成交金额': 3,
            '消耗占比': 4,
            '用户实际支付金额': 5,
            '平台优惠金额': 6,
            '整体成交订单数': 7,
            '预付订单数': 8,
            '预付订单金额': 9,
            '待支付订单预估金额': 10
        },
        '素材消耗数据': {
            '素材ID': 0,
            '素材创建时间': 1,
            '全域素材视频类型': 2,
            '全域素材视频名称': 3,
            '日期': 4,
            '整体消耗': 5,
            '整体支付ROI': 6,
            '整体成交金额': 7,
            '整体成交订单数': 8,
            '整体成交订单成本': 9,
            '用户实际支付金额': 10,
            '智能优惠券金额': 11,
            '电商平台补贴金额': 12,
            '整体展现次数': 13,
            '整体点击率': 14,
            '整体点击次数': 15,
            '整体转化率': 16,
            '基础消耗': 17,
            '整体成交金额占比': 18,
            '整体消耗占比': 19,
            '整体点击单价': 20,
            '整体预售订单金额': 21,
            '整体千次展现费用': 22,
            '整体预售订单数': 23,
            '整体未完结预售订单预估金额': 24,
            '净成交ROI': 25,
            '净成交金额': 26,
            '净成交订单数': 27,
            '净成交订单成本': 28,
            '用户实际支付净成交金额': 29,
            '智能优惠券未退款金额': 30,
            '电商平台补贴未退款金额': 31,
            '净成交金额结算率': 32,
            '净成交订单结算率': 33,
            '1小时内退款订单数': 34,
            '1小时内退款金额': 35,
            '1小时内退款率': 36,
            '视频点赞数': 37,
            '新增粉丝数': 38,
            '平均观看时长': 39,
            '视频播放数': 40,
            '视频完播数': 41,
            '视频完播率': 42,
            '视频评论数': 43,
            '2秒播放率': 44,
            '3秒播放率': 45,
            '5秒播放率': 46,
            '10秒播放率': 47,
            '追投调控消耗': 48,
            '追投调控成交订单数': 49,
            '追投调控成交金额': 50,
            '追投调控支付ROI': 51,
            '追投调控展示次数': 52,
            '追投调控点击率': 53,
            '追投调控点击次数': 54,
            '追投调控转化率': 55,
            '追投调控用户实际支付金额': 56,
            '追投调控成交智能优惠券金额': 57,
            '追投调控电商平台补贴金额': 58,
            '追投调控未完结预售订单预估金额': 59,
            '追投调控成交成本': 60,
            '追投调控成交人数': 61
        }
    }
    return mappings.get(file_type, {})


def import_data_to_table(cursor, df, table_config, file_type, account_name):
    """导入数据到表中"""
    table_name = table_config['table_name']
    columns = table_config['columns']
    primary_key = table_config['primary_key']

    # 过滤掉日期='全部'的记录（可能是乱码，需要兼容处理）
    # 不同文件的日期列索引不同
    # 追投数据: 日期在索引5
    # 直播间画面数据: 日期在索引2
    # 创意数据: 日期在索引1
    # 素材消耗数据: 日期在索引4
    date_col_mapping = {
        '追投数据': 4,
        '直播间画面数据': 2,
        '创意数据': 1,
        '素材消耗数据': 4
    }
    date_col_idx = date_col_mapping.get(file_type, 2)
    df = df[df.iloc[:, date_col_idx].astype(str).str.contains('-')].copy()

    if df.empty:
        print(f"  {table_name}: 无有效数据可导入，过滤前行数: {len(df)}")
        return 0

    print(f"  过滤后行数: {len(df)}")

    # 根据文件类型获取列索引映射
    col_mapping = get_column_mapping_by_index(file_type)
    print(f"  列映射数量: {len(col_mapping)}")

    # 插入数据（使用REPLACE INTO来处理重复主键）
    insert_count = 0
    for idx, (_, row) in enumerate(df.iterrows()):
        # 构建INSERT语句
        valid_cols = []
        placeholders = []
        values = []

        # 首先添加账号名称字段
        valid_cols.append("`账号名称`")
        placeholders.append('%s')
        values.append(account_name)

        # 使用列索引映射来处理数据
        for col_name, col_idx in col_mapping.items():
            if col_idx < len(row):
                value = row.iloc[col_idx]

                # 跳过None值
                if value is None:
                    continue

                # 清洗数值或日期
                if col_name in columns:
                    col_type = columns[col_name]
                    if 'DATE' in col_type or '日期' in col_name:
                        value = clean_date_value(value)
                    elif 'DECIMAL' in col_type or 'INT' in col_type or 'BIGINT' in col_type:
                        value = clean_numeric_value(value)

                valid_cols.append(f"`{col_name}`")
                placeholders.append('%s')
                values.append(value)

        if idx == 0:
            print(f"  第一行: valid_cols数量={len(valid_cols)}, values数量={len(values)}")

        if valid_cols and len(valid_cols) == len(values):
            # 构建UPDATE部分
            update_parts = []
            for col_name in valid_cols:
                # 去掉反引号
                col = col_name.replace('`', '')
                update_parts.append(f"{col_name} = VALUES({col_name})")

            # 只有当有需要更新的列时才执行
            if update_parts:
                sql = f"INSERT INTO `{table_name}` ({', '.join(valid_cols)}) VALUES ({', '.join(placeholders)}) ON DUPLICATE KEY UPDATE " + ', '.join(update_parts)

                try:
                    cursor.execute(sql, values)
                    insert_count += 1
                except Exception as e:
                    print(f"  插入失败: {e}")
                    print(f"  SQL: {sql[:300]}...")
                    print(f"  values数量: {len(values)}, valid_cols数量: {len(valid_cols)}")
        else:
            if idx == 0:
                print(f"  跳过: valid_cols数量={len(valid_cols)}, values数量={len(values)}")

    print(f"  {table_name}: 成功导入 {insert_count} 条记录")
    return insert_count


def process_excel_file(filepath, account_name):
    """处理单个Excel文件"""
    filename = os.path.basename(filepath)
    print(f"\n处理文件: {filename}")
    print(f"  账号名称: {account_name}")

    # 判断文件类型
    file_type = determine_file_type(filepath)
    if not file_type:
        print(f"  无法识别文件类型，跳过")
        return 0

    print(f"  文件类型: {file_type}")

    # 读取Excel
    try:
        df = pd.read_excel(filepath)
        print(f"  数据行数: {len(df)}")
    except Exception as e:
        print(f"  读取失败: {e}")
        return 0

    # 获取表配置
    table_config = get_table_columns(file_type)

    # 连接数据库
    conn = get_db_connection()
    cursor = conn.cursor()

    try:
        # 创建表
        create_table(cursor, table_config)
        conn.commit()

        # 导入数据（传入账号名称）
        count = import_data_to_table(cursor, df, table_config, file_type, account_name)
        conn.commit()

        return count
    except Exception as e:
        print(f"  处理失败: {e}")
        conn.rollback()
        return 0
    finally:
        cursor.close()
        conn.close()


def main():
    """主函数"""
    print("=" * 50)
    print("Excel数据导入MySQL脚本 - 多店铺版本")
    print("=" * 50)

    total_count = 0

    # 遍历所有数据源
    for source in DATA_SOURCES:
        source_name = source['name']
        source_path = source['path']

        print(f"\n{'='*50}")
        print(f"处理数据源: {source_name}")
        print(f"路径: {source_path}")
        print(f"{'='*50}")

        # 获取该数据源目录下所有xlsx文件
        if not os.path.exists(source_path):
            print(f"路径不存在，跳过: {source_path}")
            continue

        excel_files = [f for f in os.listdir(source_path) if f.endswith('.xlsx')]

        if not excel_files:
            print(f"未找到Excel文件: {source_path}")
            continue

        print(f"\n找到 {len(excel_files)} 个Excel文件")

        for filename in excel_files:
            filepath = os.path.join(source_path, filename)
            count = process_excel_file(filepath, source_name)
            total_count += count

    print("\n" + "=" * 50)
    print(f"导入完成！共导入 {total_count} 条记录")
    print("=" * 50)


if __name__ == '__main__':
    main()
