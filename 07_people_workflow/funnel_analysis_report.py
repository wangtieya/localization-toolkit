import os
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots


def main():
    folder_path = (
        input("请输入包含 excel 文件的文件夹路径: ")
        .strip()
        .strip('"')
        .strip("'")
    )
    file_name = "new_resource.xlsx"
    file_path = os.path.join(folder_path, file_name)

    if not os.path.exists(file_path):
        print(f"\n[错误] 未在路径下找到文件: {file_path}")
        return

    print(f"\n正在读取文件: {file_path} ...")
    try:
        df = pd.read_excel(file_path, sheet_name=0, header=0)
    except Exception as e:
        print(f"[读取失败] {e}")
        return

    if df.shape[1] < 13:
        print(
            f"[错误] 数据表列数不足（当前只有 {df.shape[1]} 列），无法定位到 J、K、L、M 列。"
        )
        return

    # 定位 J, K, L, M 列
    col_j = df.iloc[:, 9]
    col_k = df.iloc[:, 10]
    col_l = df.iloc[:, 11]
    col_m = df.iloc[:, 12]

    total_count = len(df)
    stages = []

    # --- 阶段 1: J列筛选 (J == 'No') ---
    cond_j = col_j.fillna("").astype(str).str.strip() == "No"
    current_mask = cond_j
    pass_j = int(current_mask.sum())
    drop_j = total_count - pass_j

    stages.append(
        {
            "step": "步骤1: J列为No",
            "start_pool": total_count,
            "passed": pass_j,
            "dropped": drop_j,
            "pass_rate": (pass_j / total_count * 100) if total_count > 0 else 0,
            "drop_rate": (drop_j / total_count * 100) if total_count > 0 else 0,
        }
    )

    # --- 阶段 2: K列筛选 (在步骤1基础上，K为0或空白) ---
    cond_k = (
        col_k.isna()
        | (col_k.astype(str).str.strip() == "")
        | (col_k == 0)
        | (col_k.astype(str).str.strip() == "0")
    )
    prev_passed = pass_j
    current_mask = current_mask & cond_k
    pass_k = int(current_mask.sum())
    drop_k = prev_passed - pass_k

    stages.append(
        {
            "step": "步骤2: K列为0或空白",
            "start_pool": prev_passed,
            "passed": pass_k,
            "dropped": drop_k,
            "pass_rate": (pass_k / prev_passed * 100) if prev_passed > 0 else 0,
            "drop_rate": (drop_k / prev_passed * 100) if prev_passed > 0 else 0,
        }
    )

    # --- 阶段 3: L列筛选 (在步骤2基础上，L == 'Yes') ---
    cond_l = col_l.fillna("").astype(str).str.strip() == "Yes"
    prev_passed = pass_k
    current_mask = current_mask & cond_l
    pass_l = int(current_mask.sum())
    drop_l = prev_passed - pass_l

    stages.append(
        {
            "step": "步骤3: L列为Yes",
            "start_pool": prev_passed,
            "passed": pass_l,
            "dropped": drop_l,
            "pass_rate": (pass_l / prev_passed * 100) if prev_passed > 0 else 0,
            "drop_rate": (drop_l / prev_passed * 100) if prev_passed > 0 else 0,
        }
    )

    # --- 阶段 4: M列筛选 (在步骤3基础上，M == 'Pass') ---
    cond_m = col_m.fillna("").astype(str).str.strip() == "Pass"
    prev_passed = pass_l
    current_mask = current_mask & cond_m
    final_pass = int(current_mask.sum())
    drop_m = prev_passed - final_pass

    stages.append(
        {
            "step": "步骤4: M列为Pass",
            "start_pool": prev_passed,
            "passed": final_pass,
            "dropped": drop_m,
            "pass_rate": (
                (final_pass / prev_passed * 100) if prev_passed > 0 else 0
            ),
            "drop_rate": (drop_m / prev_passed * 100) if prev_passed > 0 else 0,
        }
    )

    # 提取图表所需数组
    step_names = [s["step"] for s in stages]
    start_pools = [s["start_pool"] for s in stages]
    passed_vals = [s["passed"] for s in stages]
    dropped_vals = [s["dropped"] for s in stages]
    pass_rates = [s["pass_rate"] for s in stages]
    drop_rates = [s["drop_rate"] for s in stages]

    # --- 构建 Plotly 交互式图表 (漏斗图 + 堆叠柱状图 + 汇总表格) ---
    fig = make_subplots(
        rows=2,
        cols=2,
        column_widths=[0.45, 0.55],
        row_heights=[0.65, 0.35],
        specs=[
            [{"type": "funnel"}, {"type": "xy"}],
            [{"type": "table", "colspan": 2}, None],
        ],
        subplot_titles=(
            "各步骤合格留存漏斗形态",
            "每步流转明细 (留存 vs 淘汰)",
            "步骤流转指标统计表",
        ),
        vertical_spacing=0.15,
        horizontal_spacing=0.12,
    )

    # 1. 漏斗图 (Funnel)
    funnel_steps = ["初始总池"] + step_names
    funnel_values = [total_count] + passed_vals
    fig.add_trace(
        go.Funnel(
            y=funnel_steps,
            x=funnel_values,
            textinfo="value+percent initial+percent previous",
            marker={
                "color": ["#3498db", "#2ecc71", "#1abc9c", "#16a085", "#27ae60"]
            },
            name="留存量",
        ),
        row=1,
        col=1,
    )

    # 2. 堆叠柱状图 (留存 vs 淘汰)
    fig.add_trace(
        go.Bar(
            x=step_names,
            y=passed_vals,
            name="留存量",
            marker_color="#2ecc71",
            customdata=pass_rates,
            hovertemplate="<b>%{x}</b><br>留存量: %{y}<br>本步留存率: %{customdata:.2f}%<extra></extra>",
        ),
        row=1,
        col=2,
    )

    fig.add_trace(
        go.Bar(
            x=step_names,
            y=dropped_vals,
            name="淘汰量",
            marker_color="#e74c3c",
            customdata=drop_rates,
            hovertemplate="<b>%{x}</b><br>淘汰量: %{y}<br>本步淘汰率: %{customdata:.2f}%<extra></extra>",
        ),
        row=1,
        col=2,
    )

    # 3. 交互式数据表 (Table)
    table_headers = [
        "阶段步骤",
        "本步输入池",
        "本步淘汰量",
        "本步淘汰率",
        "合格留存量",
        "本步合格率",
    ]
    table_cells = [
        step_names,
        start_pools,
        dropped_vals,
        [f"{r:.2f}%" for r in drop_rates],
        passed_vals,
        [f"{r:.2f}%" for r in pass_rates],
    ]

    fig.add_trace(
        go.Table(
            header=dict(
                values=table_headers,
                fill_color="#2c3e50",
                align="center",
                font=dict(color="white", size=12),
                height=30,
            ),
            cells=dict(
                values=table_cells,
                fill_color="#f8f9fa",
                align="center",
                font=dict(color="#333333", size=12),
                height=26,
            ),
        ),
        row=2,
        col=1,
    )

    # 布局外观调整
    final_rate = (final_pass / total_count * 100) if total_count > 0 else 0
    fig.update_layout(
        title_text=f"<b>数据漏斗流失与留存分析报告</b> (初始总计: {total_count} 条，最终合格: {final_pass} 条，合格率: {final_rate:.2f}%)",
        title_font_size=18,
        barmode="stack",
        template="plotly_white",
        height=850,
        showlegend=True,
        legend=dict(x=0.85, y=0.98),
    )
    fig.update_yaxes(title_text="数据量 (行数)", row=1, col=2)

    # 导出单文件 HTML
    output_html = os.path.join(folder_path, "funnel_analysis.html")
    fig.write_html(output_html, include_plotlyjs="cdn")
    print(f"\n[完成] 交互式 HTML 报告已生成并保存在:\n-> {output_html}")
    print("双击该 HTML 文件即可在浏览器中交互查看。")


if __name__ == "__main__":
    main()