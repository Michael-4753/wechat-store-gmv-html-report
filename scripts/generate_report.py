#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
微信小店 GMV 经营分析报告生成脚本
输入：微信小店订单导出 Excel（第 2 行为表头）
输出：单文件自包含 HTML 报告

依赖：pandas, openpyxl
安装：pip install pandas openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple
"""

import os
import pandas as pd


def load_and_preprocess(file_path):
    """读取并预处理微信小店订单表"""
    # 微信小店导出 Excel 第 2 行才是表头
    df = pd.read_excel(file_path, header=1)

    # 字段清洗
    df["下单月份"] = pd.to_datetime(df["订单下单时间"], errors="coerce").dt.to_period("M")
    df["支付月份"] = pd.to_datetime(df["支付时间"], errors="coerce").dt.to_period("M")

    # 有效支付标记
    df["有效支付标记"] = ~df["支付时间"].isin(["-", "", None]) & df["支付时间"].notna()

    # 渠道场景打标（互斥穷尽）
    def assign_scene(row):
        if row["带货方式"] == "带货机构推广":
            return "机构带货场景"
        elif row["带货方式"] == "达人带货":
            return "达人带货场景"
        elif row["带货方式"] == "关联账号" and row["带货账号类型"] == "视频号":
            return "视频号关联（直播）场景"
        else:
            return "自然流量场景"

    df["成交场景"] = df.apply(assign_scene, axis=1)
    return df


def data_precheck(df):
    """数据预检，返回预检结果"""
    check_result = {}
    check_result["总行数"] = len(df)
    check_result["主键唯一"] = df["订单号"].nunique() == len(df)
    check_result["有效支付订单数"] = int(df["有效支付标记"].sum())
    check_result["日期范围"] = f"{df['订单下单时间'].min()} 至 {df['订单下单时间'].max()}"

    # 时序检查：支付时间是否晚于下单时间
    valid_time = df[df["有效支付标记"]]
    if len(valid_time) > 0:
        time_order = (
            pd.to_datetime(valid_time["支付时间"]) >= pd.to_datetime(valid_time["订单下单时间"])
        ).all()
    else:
        time_order = True
    check_result["时序合法性"] = bool(time_order)

    # 缺失核心字段检查
    check_result["缺失SKU自定义编码"] = df["SKU编码(自定义)"].isna().all()
    return check_result


def calc_core_metrics(df, period_col="支付月份"):
    """计算核心指标（支付口径，主单去重）"""
    pay_df = df[df["有效支付标记"]].drop_duplicates(subset=["订单号"], keep="first")

    overall = pay_df.groupby(period_col).agg(
        支付GMV=("订单实际支付金额", "sum"),
        支付主单数=("订单号", "nunique"),
        动销SKU数=("商品编码(平台)", "nunique"),
    ).reset_index()
    overall["支付客单价"] = overall["支付GMV"] / overall["支付主单数"]
    return overall, pay_df


def calc_scene_contribution(pay_df, period_col="支付月份"):
    """分场景 GMV 贡献拆解"""
    scene_agg = pay_df.groupby([period_col, "成交场景"]).agg(
        支付GMV=("订单实际支付金额", "sum"),
        支付主单数=("订单号", "nunique"),
    ).reset_index()

    scene_wide = scene_agg.pivot(
        index="成交场景", columns=period_col, values=["支付GMV", "支付主单数"]
    )
    scene_wide.columns = [f"{col[0]}_{col[1]}" for col in scene_wide.columns]
    scene_wide = scene_wide.reset_index().fillna(0)

    # 默认取最后两期对比
    periods = sorted(pay_df[period_col].dropna().unique())
    if len(periods) < 2:
        base_period, report_period = periods[0], periods[0]
    else:
        base_period, report_period = periods[-2], periods[-1]

    scene_wide["GMV差额"] = (
        scene_wide[f"支付GMV_{report_period}"] - scene_wide[f"支付GMV_{base_period}"]
    )
    total_diff = scene_wide["GMV差额"].sum()
    scene_wide["净变化贡献"] = scene_wide["GMV差额"] / total_diff if total_diff != 0 else 0

    total_row = pd.DataFrame({
        "成交场景": ["总计"],
        f"支付GMV_{base_period}": [scene_wide[f"支付GMV_{base_period}"].sum()],
        f"支付GMV_{report_period}": [scene_wide[f"支付GMV_{report_period}"].sum()],
        "GMV差额": [scene_wide["GMV差额"].sum()],
        "净变化贡献": [1.0],
    })
    scene_wide = pd.concat([scene_wide, total_row], ignore_index=True)
    return scene_wide, base_period, report_period


def calc_sku_detail(pay_df, period_col="支付月份"):
    """SKU 级销售明细"""
    sku_agg = pay_df.groupby(
        [period_col, "商品编码(平台)", "商品属性"]
    ).agg(
        支付GMV=("订单实际支付金额", "sum"),
        支付销量=("商品数量", "sum"),
    ).reset_index()

    sku_wide = sku_agg.pivot(
        index=["商品编码(平台)", "商品属性"],
        columns=period_col,
        values=["支付GMV", "支付销量"],
    )
    sku_wide.columns = [f"{col[0]}_{col[1]}" for col in sku_wide.columns]
    sku_wide = sku_wide.reset_index().fillna(0)
    return sku_wide


def generate_html(check_result, overall, scene_wide, sku_wide,
                  base_period, report_period, output_path):
    """生成自包含 HTML 报告"""
    base_str, report_str = str(base_period), str(report_period)

    base_gmv = overall.loc[overall["支付月份"] == base_period, "支付GMV"].values[0]
    report_gmv = overall.loc[overall["支付月份"] == report_period, "支付GMV"].values[0]
    gmv_diff = report_gmv - base_gmv
    gmv_rate = gmv_diff / base_gmv if base_gmv != 0 else 0

    base_order = overall.loc[overall["支付月份"] == base_period, "支付主单数"].values[0]
    report_order = overall.loc[overall["支付月份"] == report_period, "支付主单数"].values[0]
    order_diff = report_order - base_order
    order_rate = order_diff / base_order if base_order != 0 else 0

    base_price = overall.loc[overall["支付月份"] == base_period, "支付客单价"].values[0]
    report_price = overall.loc[overall["支付月份"] == report_period, "支付客单价"].values[0]
    price_diff = report_price - base_price
    price_rate = price_diff / base_price if base_price != 0 else 0

    base_sku = overall.loc[overall["支付月份"] == base_period, "动销SKU数"].values[0]
    report_sku = overall.loc[overall["支付月份"] == report_period, "动销SKU数"].values[0]
    sku_diff = report_sku - base_sku
    sku_rate = sku_diff / base_sku if base_sku != 0 else 0

    # 场景表 HTML
    scene_rows = ""
    for _, row in scene_wide.iterrows():
        is_total = row["成交场景"] == "总计"
        row_class = 'class="total-row"' if is_total else ""
        scene_rows += f"""
        <tr {row_class}>
            <td class="text-left">{row['成交场景']}</td>
            <td>{row[f'支付GMV_{base_str}']:.2f}</td>
            <td>{row[f'支付GMV_{report_str}']:.2f}</td>
            <td>{row['GMV差额']:.2f}</td>
            <td>{row['净变化贡献']:.1%}</td>
        </tr>"""

    # SKU 表 HTML
    sku_rows = ""
    for _, row in sku_wide.iterrows():
        sku_rows += f"""
        <tr>
            <td class="text-left">{row['商品编码(平台)']}</td>
            <td class="text-left">{row['商品属性']}</td>
            <td>{row.get(f'支付销量_{base_str}', 0):.0f}</td>
            <td>{row.get(f'支付GMV_{base_str}', 0):.2f}</td>
            <td>{row.get(f'支付销量_{report_str}', 0):.0f}</td>
            <td>{row.get(f'支付GMV_{report_str}', 0):.2f}</td>
        </tr>"""

    html_content = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>微信小店GMV经营分析报告</title>
    <style>
        * {{ margin:0; padding:0; box-sizing:border-box; }}
        body {{ font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC","Microsoft YaHei",sans-serif; color:#333; background:#f5f7fa; line-height:1.6; }}
        .container {{ max-width:1200px; margin:0 auto; padding:24px; }}
        .report-header {{ background:linear-gradient(135deg,#1e6fff 0%,#00b4ff 100%); color:#fff; padding:32px; border-radius:12px; margin-bottom:24px; }}
        .report-header h1 {{ font-size:24px; font-weight:600; margin-bottom:8px; }}
        .report-header .subtitle {{ font-size:14px; opacity:0.9; }}
        .verify-box {{ background:#fff; border:1px solid #e4e7ed; border-radius:8px; padding:20px; margin-bottom:24px; }}
        .verify-box h3 {{ font-size:16px; color:#1e6fff; margin-bottom:12px; }}
        .verify-grid {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(200px,1fr)); gap:16px; font-size:14px; }}
        .verify-item dt {{ color:#909399; margin-bottom:4px; }}
        .verify-item dd {{ color:#303133; font-weight:500; }}
        .card-row {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(240px,1fr)); gap:16px; margin-bottom:24px; }}
        .metric-card {{ background:#fff; border-radius:8px; padding:20px; box-shadow:0 2px 12px rgba(0,0,0,0.04); }}
        .metric-card .label {{ color:#909399; font-size:14px; margin-bottom:8px; }}
        .metric-card .value {{ font-size:28px; font-weight:600; color:#303133; margin-bottom:12px; }}
        .metric-card .diff {{ font-size:13px; }}
        .diff.down {{ color:#f56c6c; }}
        .diff.up {{ color:#67c23a; }}
        .section {{ background:#fff; border-radius:8px; padding:24px; margin-bottom:24px; box-shadow:0 2px 12px rgba(0,0,0,0.04); }}
        .section h2 {{ font-size:18px; color:#303133; margin-bottom:16px; padding-bottom:12px; border-bottom:1px solid #ebeef5; }}
        table {{ width:100%; border-collapse:collapse; font-size:14px; margin-bottom:12px; }}
        th, td {{ padding:12px; text-align:right; border-bottom:1px solid #ebeef5; }}
        th:first-child, td:first-child {{ text-align:left; }}
        th {{ background:#f5f7fa; color:#606266; font-weight:500; }}
        tr.total-row {{ background:#fafafa; font-weight:600; }}
        .text-left {{ text-align:left; }}
        .boundary-box {{ background:#fef0f0; border:1px solid #fbc4c4; border-radius:6px; padding:12px 16px; margin-top:16px; font-size:13px; color:#f56c6c; }}
        @media (max-width:768px) {{ .container {{ padding:12px; }} th, td {{ padding:8px; font-size:13px; }} }}
    </style>
</head>
<body>
<div class="container">
    <div class="report-header">
        <h1>微信小店经营分析报告 · GMV专项</h1>
        <div class="subtitle">对比周期：{base_str}（基期） vs {report_str}（报告期） | 支付口径 | 主单去重</div>
    </div>

    <div class="verify-box">
        <h3>✅ 数据口径核验</h3>
        <div class="verify-grid">
            <dl class="verify-item"><dt>数据来源</dt><dd>微信小店快递订单导出表</dd></dl>
            <dl class="verify-item"><dt>统计粒度</dt><dd>支付主单（订单号去重）</dd></dl>
            <dl class="verify-item"><dt>主键校验</dt><dd>{"通过" if check_result["主键唯一"] else "不通过"}</dd></dl>
            <dl class="verify-item"><dt>金额单位</dt><dd>人民币元</dd></dl>
            <dl class="verify-item"><dt>时间口径</dt><dd>支付自然月</dd></dl>
            <dl class="verify-item"><dt>时序校验</dt><dd>{"通过" if check_result["时序合法性"] else "不通过"}</dd></dl>
        </div>
    </div>

    <div class="card-row">
        <div class="metric-card">
            <div class="label">支付GMV</div>
            <div class="value">¥{report_gmv:,.2f}</div>
            <div class="diff {'down' if gmv_diff<0 else 'up'}">较基期 {gmv_diff:+,.2f} / {gmv_rate:+.2%}</div>
        </div>
        <div class="metric-card">
            <div class="label">支付主单数</div>
            <div class="value">{report_order:.0f} 单</div>
            <div class="diff {'down' if order_diff<0 else 'up'}">较基期 {order_diff:+,.0f}单 / {order_rate:+.2%}</div>
        </div>
        <div class="metric-card">
            <div class="label">支付客单价</div>
            <div class="value">¥{report_price:,.2f}</div>
            <div class="diff {'down' if price_diff<0 else 'up'}">较基期 {price_diff:+,.2f} / {price_rate:+.2%}</div>
        </div>
        <div class="metric-card">
            <div class="label">动销SKU数</div>
            <div class="value">{report_sku:.0f} 个</div>
            <div class="diff {'down' if sku_diff<0 else 'up'}">较基期 {sku_diff:+,.0f}个 / {sku_rate:+.2%}</div>
        </div>
    </div>

    <div class="section">
        <h2>一、分成交场景GMV净变化贡献</h2>
        <table>
            <thead>
                <tr><th>成交场景</th><th>基期支付GMV(元)</th><th>报告期支付GMV(元)</th><th>差额(元)</th><th>净变化贡献</th></tr>
            </thead>
            <tbody>{scene_rows}</tbody>
        </table>
        <div class="boundary-box">⚠️ 以上为算术结构贡献，不代表因果关系；具体驱动原因待补充流量数据验证。</div>
    </div>

    <div class="section">
        <h2>二、SKU级销售明细</h2>
        <table>
            <thead>
                <tr><th>商品编码</th><th>SKU属性</th><th>基期销量(件)</th><th>基期GMV(元)</th><th>报告期销量(件)</th><th>报告期GMV(元)</th></tr>
            </thead>
            <tbody>{sku_rows}</tbody>
        </table>
        <div class="boundary-box">⚠️ 无SKU级流量分母数据，不计算SKU转化率；库存余额无台账数据不做推算。</div>
    </div>

    <div class="section">
        <h2>三、附录：计算规则</h2>
        <ol style="margin-left:20px; font-size:14px; color:#606266; line-height:2;">
            <li>主单去重：以订单号为唯一主键，每个订单仅统计一次</li>
            <li>支付GMV：订单实际支付金额求和，仅包含有效支付订单</li>
            <li>客单价：支付GMV ÷ 支付主单数</li>
            <li>净变化贡献：分项差额 ÷ 总差额</li>
            <li>渠道归属：每笔订单唯一归属一个场景，互斥穷尽</li>
        </ol>
    </div>
</div>
</body>
</html>"""

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(html_content)
    print(f"报告已生成：{output_path}")


def main():
    # ====== 配置区：修改此处文件路径 ======
    input_excel = "微信小店订单.xlsx"   # 订单文件路径
    output_html = "微信小店GMV分析报告.html"
    # ====================================

    if not os.path.exists(input_excel):
        print(f"错误：找不到文件 {input_excel}")
        return

    print("正在读取订单数据...")
    df = load_and_preprocess(input_excel)

    print("正在执行数据预检...")
    check_result = data_precheck(df)
    print("预检结果：")
    for k, v in check_result.items():
        print(f"  {k}: {v}")

    if not check_result["主键唯一"] or not check_result["时序合法性"]:
        print("⚠️  核心校验不通过，请检查数据后再继续")
        return

    print("正在计算核心指标...")
    overall, pay_df = calc_core_metrics(df, period_col="支付月份")
    scene_wide, base_p, report_p = calc_scene_contribution(pay_df, period_col="支付月份")
    sku_wide = calc_sku_detail(pay_df, period_col="支付月份")

    print("正在生成HTML报告...")
    generate_html(check_result, overall, scene_wide, sku_wide, base_p, report_p, output_html)
    print("✅ 全部完成！")


if __name__ == "__main__":
    main()
