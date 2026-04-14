# -*- coding: utf-8 -*-
"""
素材消耗数据汇总脚本
按汇总表.xlsx的结构生成5个sheet的汇总数据
使用列索引位置进行查询（解决数据库列名乱码问题）

Sheet说明：
1. 直播画面数据 - 按日期汇总直播间画面数据
2. 短视频数据 - 按日期汇总素材消耗数据
3. AIGC - 按日期汇总aigc素材消耗数据
4. 追投数据 - 按日期汇总追投数据
5. 素材每日TOP10 - 每日消耗Top10素材及趋势
"""

import pymysql
import os
from datetime import datetime, timedelta
import pandas as pd


# 数据库配置
DB_CONFIG = {
    'host': 'localhost',
    'user': 'root',
    'password': '123456',
    'database': 'qianchuan_sucai',
    'charset': 'utf8mb4'
}

# ==================== 配置区域 ====================
# 在此修改日期范围
START_DATE = "2026-04-01"  # 开始日期，格式: YYYY-MM-DD
END_DATE = datetime.now().strftime("%Y-%m-%d")    # 结束日期，格式: YYYY-MM-DD
# ==================== 配置区域 ====================

# 输出目录
OUTPUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'output')


def get_db_connection():
    """获取数据库连接"""
    return pymysql.connect(**DB_CONFIG)


def parse_date(date_str):
    """解析日期字符串"""
    try:
        return datetime.strptime(date_str, '%Y-%m-%d').date()
    except ValueError:
        try:
            return datetime.strptime(date_str, '%Y%m%d').date()
        except ValueError:
            raise ValueError(f"日期格式错误: {date_str}，请使用 YYYY-MM-DD 格式")


def get_material_type(material_name):
    """从素材名称中提取素材类型（包含机制、剧情、图文、种草则取对应类型，否则为无）"""
    if pd.isna(material_name) or not material_name:
        return '无'

    name = str(material_name)
    types = ['机制', '剧情', '图文', '种草']

    for t in types:
        if t in name:
            return t

    return '无'


def is_aigc(material_name):
    """判断是否为aigc素材"""
    if pd.isna(material_name) or not material_name:
        return False
    return 'aigc' in str(material_name).lower()


def get_other_creative_data(conn, start_date, end_date):
    """获取直播画面数据汇总"""
    print("  获取直播画面数据...")
    cursor = conn.cursor()

    # 直接查询数据，然后在Python中汇总
    sql = """
        SELECT
            `日期`,`账号名称`,
            SUM(COALESCE(`整体成交金额`, 0)) AS 整体成交金额,
            SUM(COALESCE(`整体成交订单数`, 0)) AS 整体成交订单数
        FROM t_other_creative_data
        WHERE `日期` BETWEEN %s AND %s
        GROUP BY `日期`,`账号名称`
        ORDER BY `日期`
    """

    cursor.execute(sql, (start_date, end_date))
    results = cursor.fetchall()
    cursor.close()

    # 构建DataFrame并重命名列
    columns = [
        '日期', '账号名称', '其他_整体成交金额', '其他_整体成交订单数'
    ]

    df = pd.DataFrame(results, columns=columns)
    return df


def get_live_room_summary(conn, start_date, end_date):
    """获取直播画面数据汇总"""
    print("  获取直播画面数据...")
    cursor = conn.cursor()

    # 直接查询数据，然后在Python中汇总
    sql = """
        SELECT
            `日期`,`账号名称`,
            SUM(COALESCE(`整体展示次数`, 0)) AS 整体展现次数,
            SUM(COALESCE(`整体点击次数`, 0)) AS 整体点击次数,
            SUM(COALESCE(`整体点击次数`, 0))/SUM(COALESCE(`整体展示次数`, 0)) AS 整体点击率,
            SUM(COALESCE(`整体成交订单数`, 0))/SUM(COALESCE(`整体点击次数`, 0)) AS 整体转化率,
            SUM(COALESCE(`整体成交订单数`, 0)) AS 整体成交订单数,
            SUM(COALESCE(`整体成交金额`, 0)) AS 整体成交金额,
            SUM(COALESCE(`整体消耗`, 0)) AS 整体消耗,
            SUM(COALESCE(`基础消耗`, 0)) AS 基础消耗,
            SUM(COALESCE(`整体成交金额`, 0))/SUM(COALESCE(`整体消耗`, 0)) AS 整体支付ROI,
            SUM(COALESCE(`净成交金额`, 0))/SUM(COALESCE(`整体消耗`, 0)) AS 净成交ROI,
            SUM(COALESCE(`净成交金额`, 0)) AS 净成交金额,
            SUM(COALESCE(`整体消耗`, 0))/SUM(COALESCE(`整体成交订单数`, 0)) AS 成交成本,
            SUM(COALESCE(`追投调控成交金额`, 0)) as 调控成交金额,
            SUM(COALESCE(`追投调控消耗`, 0)) as 调控消耗,
            SUM(COALESCE(`追投调控成交金额`, 0))/SUM(COALESCE(`追投调控消耗`, 0)) as 调控支付ROI,
            SUM(COALESCE(`追投调控成交订单数`, 0)) as 调控成交订单数,
            SUM(COALESCE(`追投调控展示次数`, 0)) as 调控展示次数,
            SUM(COALESCE(`追投调控点击次数`, 0))/SUM(COALESCE(`追投调控展示次数`, 0)) as 调控点击率,
            SUM(COALESCE(`追投调控点击次数`, 0)) as 调控点击次数
        FROM t_live_room_data
        WHERE `日期` BETWEEN %s AND %s
        GROUP BY `日期`,`账号名称`
        ORDER BY `日期`
    """

    cursor.execute(sql, (start_date, end_date))
    results = cursor.fetchall()
    cursor.close()

    # 构建DataFrame并重命名列
    columns = [
        '日期', '账号名称', '画面_整体展现次数', '画面_整体点击次数', '画面_整体点击率',
        '画面_整体转化率', '画面_整体成交订单数', '画面_整体成交金额', '画面_整体消耗','画面_基础消耗',
        '画面_整体支付ROI', '画面_净成交ROI', '画面_净成交金额', '画面_成交成本', '画面_调控成交金额', '画面_调控消耗', '画面_调控支付ROI',
        '画面_调控成交订单数', '画面_调控展示次数', '画面_调控点击率', '画面_调控点击次数'
    ]

    df = pd.DataFrame(results, columns=columns)
    return df


def get_material_summary(conn, start_date, end_date):
    """获取短视频数据汇总"""
    print("  获取短视频数据...")
    cursor = conn.cursor()

    sql = """
        SELECT
            `日期`,`账号名称`,
            SUM(COALESCE(`整体展现次数`, 0)) AS 整体展现次数,
            SUM(COALESCE(`整体点击次数`, 0)) AS 整体点击次数,
            SUM(COALESCE(`整体点击次数`, 0))/SUM(COALESCE(`整体展现次数`, 0)) AS 整体点击率,
            SUM(COALESCE(`整体成交订单数`, 0))/SUM(COALESCE(`整体点击次数`, 0)) AS 整体转化率,
            SUM(COALESCE(`整体成交订单数`, 0)) AS 整体成交订单数,
            SUM(COALESCE(`整体成交金额`, 0)) AS 整体成交金额,
            SUM(COALESCE(`整体消耗`, 0)) AS 整体消耗,
            SUM(COALESCE(`基础消耗`, 0)) AS 基础消耗,
            SUM(COALESCE(`整体成交金额`, 0))/SUM(COALESCE(`整体消耗`, 0)) AS 整体支付ROI,
            SUM(COALESCE(`净成交金额`, 0))/SUM(COALESCE(`整体消耗`, 0)) AS 净成交ROI,
            SUM(COALESCE(`净成交金额`, 0)) AS 净成交金额,
            SUM(COALESCE(`整体消耗`, 0))/SUM(COALESCE(`整体成交订单数`, 0)) AS 成交成本,
            SUM(COALESCE(`追投调控成交金额`, 0)) as 调控成交金额,
            SUM(COALESCE(`追投调控消耗`, 0)) as 调控消耗,
            SUM(COALESCE(`追投调控成交金额`, 0))/SUM(COALESCE(`追投调控消耗`, 0)) as 调控支付ROI,
            SUM(COALESCE(`追投调控成交订单数`, 0)) as 调控成交订单数,
            SUM(COALESCE(`追投调控展示次数`, 0)) as 调控展示次数,
            SUM(COALESCE(`追投调控点击次数`, 0))/SUM(COALESCE(`追投调控展示次数`, 0)) as 调控点击率,
            SUM(COALESCE(`追投调控点击次数`, 0)) as 调控点击次数
        FROM t_material_data
        WHERE `日期` BETWEEN %s AND %s
        GROUP BY `日期`,`账号名称`
        ORDER BY `日期`
    """

    cursor.execute(sql, (start_date, end_date))
    results = cursor.fetchall()
    cursor.close()

    columns = [
        '日期', '账号名称', '短视频_整体展现次数', '短视频_整体点击次数', '短视频_整体点击率',
        '短视频_整体转化率', '短视频_整体成交订单数', '短视频_整体成交金额', '短视频_整体消耗','短视频_基础消耗',
        '短视频_整体支付ROI', '短视频_净成交ROI', '短视频_净成交金额', '短视频_成交成本', 
        '短视频_调控成交金额', '短视频_调控消耗', '短视频_调控支付ROI',
        '短视频_调控成交订单数', '短视频_调控展示次数', '短视频_调控点击率', '短视频_调控点击次数'
    ]

    df = pd.DataFrame(results, columns=columns)
    return df


def get_aigc_summary(conn, start_date, end_date):
    """获取AIGC数据汇总"""
    print("  获取AIGC数据...")
    cursor = conn.cursor()

    sql = """
        SELECT
            `日期`,`账号名称`,
            SUM(COALESCE(`整体展现次数`, 0)) AS 整体展现次数,
            SUM(COALESCE(`整体点击次数`, 0)) AS 整体点击次数,
            SUM(COALESCE(`整体点击次数`, 0))/SUM(COALESCE(`整体展现次数`, 0)) AS 整体点击率,
            SUM(COALESCE(`整体成交订单数`, 0))/SUM(COALESCE(`整体点击次数`, 0)) AS 整体转化率,
            SUM(COALESCE(`整体成交订单数`, 0)) AS 整体成交订单数,
            SUM(COALESCE(`整体成交金额`, 0)) AS 整体成交金额,
            SUM(COALESCE(`整体消耗`, 0)) AS 整体消耗,
            SUM(COALESCE(`基础消耗`, 0)) AS 基础消耗,
            SUM(COALESCE(`整体成交金额`, 0))/SUM(COALESCE(`整体消耗`, 0)) AS 整体支付ROI,
            SUM(COALESCE(`净成交金额`, 0))/SUM(COALESCE(`整体消耗`, 0)) AS 净成交ROI,
            SUM(COALESCE(`净成交金额`, 0)) AS 净成交金额,
            SUM(COALESCE(`整体消耗`, 0))/SUM(COALESCE(`整体成交订单数`, 0)) AS 成交成本
        FROM t_material_data
        WHERE `日期` BETWEEN %s AND %s
          AND LOWER(`全域素材视频名称`) LIKE '%%aigc%%'
        GROUP BY `日期`,`账号名称`
        ORDER BY `日期`
    """

    cursor.execute(sql, (start_date, end_date))
    results = cursor.fetchall()
    cursor.close()

    columns = [
        '日期', '账号名称', 'AIGC_整体展现次数', 'AIGC_整体点击次数', 'AIGC_整体点击率',
        'AIGC_整体转化率', 'AIGC_整体成交订单数', 'AIGC_整体成交金额', 'AIGC_整体消耗','AIGC_基础消耗',
        'AIGC_整体支付ROI', 'AIGC_净成交ROI', 'AIGC_净成交金额', 'AIGC_成交成本'
    ]

    df = pd.DataFrame(results, columns=columns)
    return df


def get_zhuotou_summary(conn, start_date, end_date):
    """获取追投数据汇总"""
    print("  获取追投数据...")
    cursor = conn.cursor()

    sql = """
        SELECT
            `日期`,`账号名称`,
            SUM(COALESCE(`调控消耗`, 0)) AS 追投调控消耗,
            SUM(COALESCE(`调控成交订单数`, 0)) AS 追投调控成交订单数,
            SUM(COALESCE(`调控成交金额`, 0)) AS 追投调控成交金额,
            SUM(COALESCE(`调控成交金额`, 0))/SUM(COALESCE(`调控消耗`, 0)) AS 追投调控支付ROI,
            SUM(COALESCE(`调控展示次数`, 0)) AS 调控展示次数,
            SUM(COALESCE(`调控点击次数`, 0))/SUM(COALESCE(`调控展示次数`, 0)) AS 调控点击率,
            SUM(COALESCE(`调控点击次数`, 0)) AS 调控点击次数,
            SUM(COALESCE(`调控成交订单数`, 0))/SUM(COALESCE(`调控点击次数`, 0)) AS 调控转化率
        FROM t_zhuotou_data
        WHERE `日期` BETWEEN %s AND %s
        GROUP BY `日期`,`账号名称`
        ORDER BY `日期`
    """

    cursor.execute(sql, (start_date, end_date))
    results = cursor.fetchall()
    cursor.close()

    columns = ['日期', '账号名称', '追投调控消耗', '追投调控成交订单数', '追投调控成交金额', '追投调控支付ROI','调控展示次数','调控点击率','调控点击次数','调控转化率']

    df = pd.DataFrame(results, columns=columns)
    return df


def get_material_trend(conn, target_date):
    """获取素材趋势（对比昨日）"""
    yesterday = target_date - timedelta(days=1)

    cursor = conn.cursor()

    sql_today = """
        SELECT
            `素材ID` AS material_id,
            `全域素材视频名称` AS material_name,
            COALESCE(`整体消耗`, 0) AS total_cost,
            COALESCE(`整体成交金额`, 0) AS total_amount,
            COALESCE(`整体成交订单数`, 0) AS total_orders,
            COALESCE(`基础消耗`, 0) AS base_cost,
            COALESCE(`追投调控消耗`, 0) AS zhuitou_cost
        FROM t_material_data
        WHERE `日期` = %s and `账号名称` = '弹动官方旗舰店'
    """
    cursor.execute(sql_today, (target_date,))
    today_data = cursor.fetchall()

    sql_yesterday = """
        SELECT
            `素材ID` AS material_id,
            COALESCE(`整体消耗`, 0) AS total_cost
        FROM t_material_data
        WHERE `日期` = %s and `账号名称` = '弹动官方旗舰店'
        ORDER BY total_cost DESC
        LIMIT 10
    """
    cursor.execute(sql_yesterday, (yesterday,))
    yesterday_data = cursor.fetchall()
    cursor.close()

    # 创建昨日消耗字典
    yesterday_consumption = {row[0]: row[1] for row in yesterday_data}

    # 处理当日数据
    result = []
    for row in today_data:
        material_id = row[0]
        material_name = row[1]
        current_consumption = row[2]

        # 获取素材类型
        material_type = get_material_type(material_name)

        # 计算趋势
        if material_id not in yesterday_consumption:
            trend = '属于新增素材'
        else:
            yesterday_val = yesterday_consumption[material_id]
            if yesterday_val == 0:
                if current_consumption > 0:
                    trend = '属于新增素材'
                else:
                    trend = ''
            else:
                change = current_consumption - yesterday_val
                if change > 0:
                    trend = '对比增长'
                elif change < 0:
                    trend = '对比下滑'
                else:
                    trend = ''

        # 计算整体ROI
        roi = row[3] / row[2] if row[2] > 0 else 0

        result.append({
            '日期': target_date,
            '消耗排名': 0,
            '素材ID': material_id,
            '素材名称': material_name,
            '素材成交金额': row[3],
            '素材消耗': row[2],
            '素材整体roi': roi,
            '基础消耗': row[5],
            '追投消耗': row[6],
            '素材类型': material_type,
            '趋势': trend
        })

    return pd.DataFrame(result)


def get_material_top10(conn, start_date, end_date):
    """获取素材每日TOP10（非AIGC）"""
    print("  获取素材每日TOP10...")

    all_top10 = []

    for target_date in pd.date_range(start=start_date, end=end_date).date:
        df = get_material_trend(conn, target_date)

        if df.empty:
            continue

        # 剔除AIGC素材（素材名称中包含aigc的）
        df = df[~df['素材名称'].apply(is_aigc)]

        if df.empty:
            continue

        df = df.sort_values('素材消耗', ascending=False).head(10).copy()
        df['消耗排名'] = range(1, len(df) + 1)

        all_top10.append(df)

    if all_top10:
        return pd.concat(all_top10, ignore_index=True)
    return pd.DataFrame()


# def export_to_excel(live_room_df, material_df, aigc_df, zhuotou_df, top10_df, start_date, end_date):
#     """导出汇总结果到Excel"""
#     if not os.path.exists(OUTPUT_DIR):
#         os.makedirs(OUTPUT_DIR)

#     output_path = os.path.join(OUTPUT_DIR, f'汇总表_{start_date}_{end_date}.xlsx')

#     with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
#         # 直播画面数据
#         if not live_room_df.empty:
#             live_room_df.to_excel(writer, sheet_name='直播画面数据', index=False)
#         else:
#             pd.DataFrame(columns=[
#                 '画面日期', '整体展现次数', '整体点击次数', '整体点击率',
#                 '整体转化率', '整体成交订单数', '整体成交金额', '整体消耗',
#                 '整体支付ROI', '净成交ROI', '净成交金额', '成交成本',
#                 '整体成交金额占比', '整体消耗占比'
#             ]).to_excel(writer, sheet_name='直播画面数据', index=False)

#         # 短视频数据
#         if not material_df.empty:
#             material_df.to_excel(writer, sheet_name='短视频数据', index=False)
#         else:
#             pd.DataFrame(columns=[
#                 '短视频日期', '整体展现次数', '整体点击次数', '整体点击率',
#                 '整体转化率', '整体成交订单数', '整体成交金额', '整体消耗',
#                 '整体支付ROI', '净成交ROI', '净成交金额', '成交成本',
#                 '整体成交金额占比', '整体消耗占比'
#             ]).to_excel(writer, sheet_name='短视频数据', index=False)

#         # AIGC数据
#         if not aigc_df.empty:
#             aigc_df.to_excel(writer, sheet_name='AIGC', index=False)
#         else:
#             pd.DataFrame(columns=[
#                 '日期', '整体展现次数', '整体点击次数', '整体点击率',
#                 '整体转化率', '整体成交订单数', '整体成交金额', '整体成交金额占比',
#                 '整体消耗', '整体消耗占比', '整体支付ROI', '整体成交订单成本'
#             ]).to_excel(writer, sheet_name='AIGC', index=False)

#         # 追投数据
#         if not zhuotou_df.empty:
#             zhuotou_df.to_excel(writer, sheet_name='追投数据', index=False)
#         else:
#             pd.DataFrame(columns=[
#                 '日期', '追投调控消耗', '追投调控成交订单数', '追投调控成交金额', '追投调控支付ROI'
#             ]).to_excel(writer, sheet_name='追投数据', index=False)

#         # 素材每日TOP10
#         if not top10_df.empty:
#             top10_df.to_excel(writer, sheet_name='素材每日TOP10', index=False)
#         else:
#             pd.DataFrame(columns=[
#                 '日期', '消耗排名', '素材ID', '素材名称', '素材成交金额',
#                 '素材消耗', '素材整体roi', '基础消耗', '追投消耗', '素材类型', '趋势'
#             ]).to_excel(writer, sheet_name='素材每日TOP10', index=False)

#     print(f"\n汇总结果已导出到: {output_path}")
#     return output_path

def export_to_excel(live_room_df, material_df, aigc_df, zhuotou_df, top10_df, other_creative_df, start_date, end_date, cost_name):
    if not os.path.exists(OUTPUT_DIR):
        os.makedirs(OUTPUT_DIR)
    data_frame = live_room_df.merge(material_df,on=['日期','账号名称'],how='left').merge(aigc_df,on=['日期','账号名称'],how='left').merge(zhuotou_df,on=['日期','账号名称'],how='left').merge(other_creative_df,on=['日期','账号名称'],how='left')
    data_frame = data_frame[data_frame["账号名称"]==cost_name]


    ####计算字段
    #####广告数据
    data_frame["整体成交金额"] = data_frame["画面_整体成交金额"] + data_frame["短视频_整体成交金额"] + data_frame["其他_整体成交金额"]
    data_frame["整体消耗"] = data_frame["画面_整体消耗"] + data_frame["短视频_整体消耗"]
    data_frame["整体支付ROI"] = data_frame["整体成交金额"] / data_frame["整体消耗"]
    data_frame["整体成交订单数"] = data_frame["画面_整体成交订单数"] + data_frame["短视频_整体成交订单数"] + data_frame["其他_整体成交订单数"]
    data_frame["整体成交订单成本"] = data_frame["整体消耗"] / data_frame["整体成交订单数"]
    data_frame["净成交金额"] = data_frame["短视频_净成交金额"] + data_frame["画面_净成交金额"]
    data_frame["净成交ROI"] = data_frame["净成交金额"] / data_frame["整体消耗"]

    #####画面数据
    data_frame["画面_整体成交金额占比"] = data_frame["画面_整体成交金额"] / data_frame["整体成交金额"]
    data_frame["画面_整体消耗占比"] = data_frame["画面_整体消耗"] / data_frame["整体消耗"]
    #####短视频数据
    data_frame["短视频_整体成交金额占比"] = data_frame["短视频_整体成交金额"] / data_frame["整体成交金额"]
    data_frame["短视频_整体消耗占比"] = data_frame["短视频_整体消耗"] / data_frame["整体消耗"]
    #####AIGC数据
    data_frame["AIGC_整体成交金额占比"] = data_frame["AIGC_整体成交金额"] / data_frame["短视频_整体成交金额"]
    data_frame["AIGC_整体消耗占比"] = data_frame["AIGC_整体消耗"] / data_frame["短视频_整体消耗"]
    #####追投数据汇总
    data_frame["调控_整体成交金额占比"] = data_frame["追投调控成交金额"] / data_frame["整体成交金额"]
    data_frame["调控_整体消耗占比"] = data_frame["追投调控消耗"] / data_frame["整体消耗"]


    #####画面追投数据
    data_frame["画面调控_整体成交金额占比"] = data_frame["画面_调控成交金额"] / data_frame["画面_整体成交金额"]
    data_frame["画面调控_整体消耗占比"] = data_frame["画面_调控消耗"] / data_frame["画面_整体消耗"]

    #####短视频追投数据
    data_frame["短视频调控_整体成交金额占比"] = data_frame["短视频_调控成交金额"] / data_frame["短视频_整体成交金额"]
    data_frame["短视频调控_整体消耗占比"] = data_frame["短视频_调控消耗"] / data_frame["短视频_整体消耗"]

    #####拆分净成交ROI暂无，空列占位
    data_frame[''] = ''
    output_path = os.path.join(OUTPUT_DIR, f'汇总表_{start_date}_{end_date}.xlsx')
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        # 直播画面数据
        sort_cloumns = [
                '日期', '整体成交金额', '整体消耗','整体支付ROI','整体成交订单数', '整体成交订单成本', '净成交ROI',
                '画面_整体成交金额','画面_整体消耗','画面_基础消耗','画面_净成交金额','画面_净成交ROI','画面_整体成交金额占比','画面_整体消耗占比','画面_整体成交订单数','画面_整体展现次数','画面_整体点击次数','画面_整体点击率','画面_整体转化率',
                '短视频_整体成交金额','短视频_整体消耗','短视频_基础消耗','短视频_净成交金额','短视频_净成交ROI','短视频_整体成交金额占比','短视频_整体消耗占比','短视频_整体成交订单数','短视频_整体展现次数','短视频_整体点击次数','短视频_整体点击率','短视频_整体转化率',
                'AIGC_整体成交金额','AIGC_整体消耗','AIGC_基础消耗','AIGC_净成交金额','AIGC_净成交ROI','AIGC_整体成交金额占比','AIGC_整体消耗占比','AIGC_整体成交订单数','AIGC_整体展现次数','AIGC_整体点击次数','AIGC_整体点击率','AIGC_整体转化率',
                '追投调控成交金额', '追投调控支付ROI','追投调控消耗', '', '追投调控成交订单数', '调控展示次数','调控点击率','调控点击次数','调控_整体成交金额占比','调控_整体消耗占比',
                '画面_调控成交金额','画面_调控消耗', '画面_调控支付ROI', '', '画面_调控成交订单数', '画面_调控展示次数','画面_调控点击率','画面_调控点击次数','画面调控_整体成交金额占比','画面调控_整体消耗占比',
                '短视频_调控成交金额','短视频_调控消耗', '短视频_调控支付ROI', '', '短视频_调控成交订单数', '短视频_调控展示次数','短视频_调控点击率','短视频_调控点击次数','短视频调控_整体成交金额占比','短视频调控_整体消耗占比','账号名称'
            ]
        if not data_frame.empty:
            data_frame[sort_cloumns].to_excel(writer, sheet_name='投放数据拆分表', index=False)
        else:
            pd.DataFrame(columns=[sort_cloumns]).to_excel(writer, sheet_name='投放数据拆分表', index=False)




        # 素材每日TOP10
        if not top10_df.empty:
            top10_df.to_excel(writer, sheet_name='素材每日TOP10', index=False)
        else:
            pd.DataFrame(columns=[
                '日期', '消耗排名', '素材ID', '素材名称', '素材成交金额',
                '素材消耗', '素材整体roi', '基础消耗', '追投消耗', '素材类型', '趋势'
            ]).to_excel(writer, sheet_name='素材每日TOP10', index=False)

    print(f"\n汇总结果已导出到: {output_path}")
    return output_path

def main():
    cost_name = "弹动官方旗舰店"
    """主函数"""
    print("=" * 60)
    print("素材消耗数据汇总脚本")
    print("=" * 60)

    # 解析日期
    start_date = parse_date(START_DATE)
    end_date = parse_date(END_DATE)

    print(f"\n日期范围: {start_date} 至 {end_date}")

    conn = get_db_connection()

    try:
        print("\n开始汇总数据...")

        # 1. 直播画面数据
        live_room_df = get_live_room_summary(conn, start_date, end_date)
        print(f"  直播画面数据: {len(live_room_df)} 条")

        # 2. 短视频数据
        material_df = get_material_summary(conn, start_date, end_date)
        print(f"  短视频数据: {len(material_df)} 条")

        # 3. AIGC数据
        aigc_df = get_aigc_summary(conn, start_date, end_date)
        print(f"  AIGC数据: {len(aigc_df)} 条")

        # 4. 追投数据
        zhuotou_df = get_zhuotou_summary(conn, start_date, end_date)
        print(f"  追投数据: {len(zhuotou_df)} 条")

        other_creative_df = get_other_creative_data(conn, start_date, end_date)
        print(f"  其他创意数据: {len(other_creative_df)} 条")

        # 5. 素材每日TOP10
        top10_df = get_material_top10(conn, start_date, end_date)
        print(f"  素材每日TOP10: {len(top10_df)} 条")

        # 导出Excel
        export_to_excel(live_room_df, material_df, aigc_df, zhuotou_df, top10_df, other_creative_df,
                       str(start_date), str(end_date), cost_name)

    except Exception as e:
        print(f"执行失败: {e}")
        import traceback
        traceback.print_exc()
    finally:
        conn.close()


if __name__ == '__main__':
    main()
