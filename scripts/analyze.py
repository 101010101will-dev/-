# scripts/analyze_full.py
import pandas as pd
import matplotlib.pyplot as plt
import os
import re

# ==================== 配置部分（根据你的Excel修改！） ====================
# 利润表科目
INCOME_REVENUE = '一、营业总收入(元)'          # 营业收入
INCOME_COST = '其中：营业成本(元)'              # 营业成本
INCOME_PROFIT = '五、净利润(元)'                # 净利润

# 资产负债表科目
BALANCE_ASSETS = '资产合计(元)'                 # 总资产
BALANCE_EQUITY = '归属于母公司所有者权益合计(元)'  # 股东权益（优先）
BALANCE_EQUITY_ALT = '股东权益合计(元)'          # 备选

# 现金流量表科目
CASH_OPERATING = '*经营活动产生的现金流量净额(元)'  # 经营现金流（注意可能没有*号）
CASH_CAPEX = '购建固定资产、无形资产和其他长期资产支付的现金(元)'  # 资本支出
# ====================================================================

def extract_year(col_name):
    """从 '2024年报' 提取年份"""
    match = re.search(r'(\d{4})', str(col_name))
    return int(match.group(1)) if match else None

def read_company_data(company_code, abbr, base_dir):
    """读取一家公司的三张表，返回该公司的数据框"""
    # 利润表
    income_file = os.path.join(base_dir, 'data', f'{company_code}_{abbr}-利润表_年报.xlsx')
    df_income = pd.read_excel(income_file, header=0)
    df_income = df_income.set_index(df_income.columns[0])

    # 资产负债表
    balance_file = os.path.join(base_dir, 'data', f'{company_code}_{abbr}-资产负债表_年报.xlsx')
    df_balance = pd.read_excel(balance_file, header=0)
    df_balance = df_balance.set_index(df_balance.columns[0])

    # 现金流量表（可能是 .xls 格式，需要指定引擎）
    cash_file = os.path.join(base_dir, 'data', f'{company_code}_{abbr}-现金流量表_年报.xlsx')  # 后缀改成 .xlsx
    df_cash = pd.read_excel(cash_file, header=0)  # 去掉 engine='xlrd'，pandas 会自动用 openpyxl 读取
    df_cash = df_cash.set_index(df_cash.columns[0])

    # 获取年份列（假设三张表列名一致）
    year_cols = [col for col in df_income.columns if '年报' in str(col)]
    years = [extract_year(col) for col in year_cols]

    records = []
    for year, col in zip(years, year_cols):
        record = {'公司': company_code, '年份': year}

        # ---- 利润表 ----
        try:
            record['营业收入'] = df_income.loc[INCOME_REVENUE, col]
        except KeyError:
            print(f"警告：{company_code} {year} 找不到营业收入，请检查 INCOME_REVENUE")
            record['营业收入'] = None

        try:
            record['营业成本'] = df_income.loc[INCOME_COST, col]
        except KeyError:
            record['营业成本'] = None

        try:
            record['净利润'] = df_income.loc[INCOME_PROFIT, col]
        except KeyError:
            record['净利润'] = None

        # ---- 资产负债表 ----
        try:
            record['总资产'] = df_balance.loc[BALANCE_ASSETS, col]
        except KeyError:
            record['总资产'] = None

        try:
            record['股东权益'] = df_balance.loc[BALANCE_EQUITY, col]
        except KeyError:
            try:
                record['股东权益'] = df_balance.loc[BALANCE_EQUITY_ALT, col]
            except KeyError:
                record['股东权益'] = None

        # ---- 现金流量表 ----
        try:
            record['经营现金流'] = df_cash.loc[CASH_OPERATING, col]
        except KeyError:
            # 尝试去掉星号
            try:
                record['经营现金流'] = df_cash.loc[CASH_OPERATING.replace('*', ''), col]
            except KeyError:
                print(f"警告：{company_code} {year} 找不到经营现金流，请检查 CASH_OPERATING")
                record['经营现金流'] = None

        try:
            record['资本支出'] = df_cash.loc[CASH_CAPEX, col]
        except KeyError:
            # 如果找不到资本支出，设为0（不影响自由现金流计算）
            record['资本支出'] = 0

        records.append(record)

    return pd.DataFrame(records)

def calculate_ratios(df):
    """计算所有财务指标"""
    data = df.copy()

    # 确保数值类型
    for col in ['营业收入', '营业成本', '净利润', '总资产', '股东权益', '经营现金流', '资本支出']:
        data[col] = pd.to_numeric(data[col], errors='coerce')

    # 盈利能力
    data['毛利率(%)'] = (data['营业收入'] - data['营业成本']) / data['营业收入'] * 100
    data['净利率(%)'] = data['净利润'] / data['营业收入'] * 100
    data['ROE(%)'] = data['净利润'] / data['股东权益'] * 100
    data['ROA(%)'] = data['净利润'] / data['总资产'] * 100

    # 偿债能力
    data['资产负债率(%)'] = (data['总资产'] - data['股东权益']) / data['总资产'] * 100
    data['权益乘数'] = data['总资产'] / data['股东权益']

    # 营运能力
    data['总资产周转率'] = data['营业收入'] / data['总资产']

    # 现金流指标
    data['自由现金流'] = data['经营现金流'] - data['资本支出']
    data['净现比'] = data['经营现金流'] / data['净利润']

    # 成长性（同比）
    for company in data['公司'].unique():
        mask = data['公司'] == company
        data.loc[mask, '营收增长率(%)'] = data.loc[mask, '营业收入'].pct_change() * 100
        data.loc[mask, '净利润增长率(%)'] = data.loc[mask, '净利润'].pct_change() * 100
        data.loc[mask, '经营现金流增长率(%)'] = data.loc[mask, '经营现金流'].pct_change() * 100

    return data

def plot_comparison(df_ratios, metric, title, output_dir):
    """绘制两家公司的指标对比折线图"""
    plt.figure(figsize=(10, 6))
    for company in df_ratios['公司'].unique():
        company_data = df_ratios[df_ratios['公司'] == company].sort_values('年份')
        plt.plot(company_data['年份'], company_data[metric], marker='o', label=company)
    plt.title(title)
    plt.xlabel('年份')
    plt.ylabel(metric)
    plt.legend()
    plt.grid(True, alpha=0.3)
    plt.tight_layout()
    safe_name = metric.replace('%', '').replace('(', '').replace(')', '').replace('/', '_')
    plt.savefig(os.path.join(output_dir, f'{safe_name}.png'), dpi=300)
    plt.show()

if __name__ == '__main__':
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    output_dir = os.path.join(base_dir, 'outputs')
    os.makedirs(output_dir, exist_ok=True)

    companies = [
        ('002891', 'zcgf'),
        ('001206', 'yygf')
    ]

    all_data = []
    for code, abbr in companies:
        print(f"正在读取 {code} 数据...")
        df = read_company_data(code, abbr, base_dir)
        all_data.append(df)

    df_all = pd.concat(all_data, ignore_index=True)
    df_all = df_all.sort_values(['公司', '年份']).reset_index(drop=True)

    # 计算指标
    df_ratios = calculate_ratios(df_all)

    # 保存完整结果
    df_ratios.to_excel(os.path.join(output_dir, '财务指标_完整版.xlsx'), index=False)
    print("\n计算结果已保存到 outputs/财务指标_完整版.xlsx")

    # 打印关键年份（例如最近三年）的数据
    recent = df_ratios[df_ratios['年份'] >= df_ratios['年份'].max() - 2].round(2)
    print("\n=== 近三年主要指标 ===")
    print(recent[['公司', '年份', '毛利率(%)', '净利率(%)', 'ROE(%)', '资产负债率(%)', '净现比', '自由现金流']])

    # 绘制核心指标对比图
    plot_comparison(df_ratios, '毛利率(%)', '毛利率对比', output_dir)
    plot_comparison(df_ratios, '净利率(%)', '净利率对比', output_dir)
    plot_comparison(df_ratios, 'ROE(%)', '净资产收益率(ROE)对比', output_dir)
    plot_comparison(df_ratios, '资产负债率(%)', '资产负债率对比', output_dir)
    plot_comparison(df_ratios, '净现比', '净利润现金含量(净现比)对比', output_dir)
    plot_comparison(df_ratios, '自由现金流', '自由现金流对比', output_dir)

    print("\n分析完成！所有图表已保存至 outputs/ 文件夹。")