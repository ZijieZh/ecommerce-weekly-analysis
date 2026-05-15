# -*- coding: utf-8 -*-
"""
猫超周会报告最终数据校验脚本

用法:
    python data_validator.py 源数据.xlsx 输出报告.xlsx

校验内容:
    1. 市场概览：同比计算 = (当期-上期)/上期 是否正确
    2. 市场概览：环比值是否与源数据当期区块的"X环比"列一致
    3. TOP500商品：品牌格局同比计算是否正确
    4. TOP500商品：环比值是否与源数据一致
    5. 洞察文字：扫描百分比数值，与表格数据比对
    6. 品牌名一致性：检查洞察中是否使用错误品牌名

退出码:
    0 = 校验通过
    1 = 发现数据错误
"""

import sys
import re
import pandas as pd
import openpyxl


# ============ 品牌清洗规则（必须与生成脚本一致） ============

def clean_brand(name):
    name = str(name)
    if 'FIRMUS' in name or '飞鹤' in name:
        return '飞鹤'
    if 'aptamil' in name.lower() or '爱他美' in name:
        return '爱他美'
    if 'Friso' in name or '美素佳儿' in name or '皇家' in name:
        return '美素佳儿'
    if '君乐宝' in name:
        return '君乐宝'
    if '合生元' in name or 'BIOSTIME' in name:
        return '合生元'
    if '启赋' in name:
        return '启赋'
    if '蓝臻' in name or 'ENFINITAS' in name:
        return '美赞臣'
    if '能恩' in name:
        return '能恩'
    if '贝因美' in name or 'BEINGMATE' in name:
        return '贝因美'
    if '金领冠' in name:
        return '金领冠'
    if '美赞臣' in name or 'Mead' in name:
        return '美赞臣'
    return name


def get_brand_top(name):
    if pd.isna(name):
        return '其他'
    name = str(name)
    if '飞鹤' in name:
        return '飞鹤'
    if '爱他美' in name or 'aptamil' in name.lower():
        return '爱他美'
    if '美素佳儿' in name or '皇家' in name or 'Friso' in name:
        return '美素佳儿'
    if '君乐宝' in name:
        return '君乐宝'
    if '合生元' in name:
        return '合生元'
    if '启赋' in name:
        return '启赋'
    if '美赞臣' in name or '蓝臻' in name:
        return '美赞臣'
    if '能恩' in name:
        return '能恩'
    if '贝因美' in name:
        return '贝因美'
    if '金领冠' in name:
        return '金领冠'
    return '其他'


# ============ 核心校验函数 ============

def validate_market_overview(source_fp, report_fp):
    """校验市场概览sheet的同比和环比计算"""
    issues = []

    # 读取源数据
    df_mv = pd.read_excel(source_fp, sheet_name='市场概览', header=None)

    # 品牌数据区块
    df_brand_curr = df_mv.iloc[8:28].copy()
    df_brand_curr.columns = df_mv.iloc[7]
    df_brand_curr = df_brand_curr.dropna(subset=['品牌名'])

    df_brand_yoy = df_mv.iloc[31:54].copy()
    df_brand_yoy.columns = df_mv.iloc[30]
    df_brand_yoy = df_brand_yoy.dropna(subset=['品牌名'])

    for df_ in [df_brand_curr, df_brand_yoy]:
        df_['品牌'] = df_['品牌名'].apply(clean_brand)

    # 读取报告
    wb = openpyxl.load_workbook(report_fp)
    ws = wb['市场概览']

    # 查找板块二表头行
    header_row = None
    data_start_row = None
    for row in range(1, ws.max_row + 1):
        val = ws.cell(row=row, column=1).value
        if val == '品牌':
            header_row = row
            data_start_row = row + 1
            break

    if header_row is None:
        issues.append("市场概览：未找到'品牌'表头行")
        return issues

    # 提取报告中的数据
    report_brands = {}
    for row in range(data_start_row, ws.max_row + 1):
        brand = ws.cell(row=row, column=1).value
        if brand is None or brand in ('洞察：', '结论：'):
            break
        tx = ws.cell(row=row, column=2).value
        tx_yoy_str = ws.cell(row=row, column=3).value
        tx_mom_str = ws.cell(row=row, column=4).value
        hot_yoy_str = ws.cell(row=row, column=5).value
        hot_mom_str = ws.cell(row=row, column=6).value
        conv_yoy_str = ws.cell(row=row, column=7).value
        conv_mom_str = ws.cell(row=row, column=8).value
        report_brands[brand] = {
            'tx': float(tx) if tx is not None else 0,
            'tx_yoy_str': tx_yoy_str,
            'tx_mom_str': tx_mom_str,
            'hot_yoy_str': hot_yoy_str,
            'hot_mom_str': hot_mom_str,
            'conv_yoy_str': conv_yoy_str,
            'conv_mom_str': conv_mom_str,
        }

    # 校验每个品牌的同比和环比
    check_brands = ['飞鹤', '金领冠', '爱他美', '美素佳儿', '君乐宝']
    for brand in check_brands:
        if brand not in report_brands:
            continue

        c = df_brand_curr[df_brand_curr['品牌'] == brand]
        y = df_brand_yoy[df_brand_yoy['品牌'] == brand]
        if len(c) == 0:
            continue

        tx = float(c['交易指数'].values[0])
        hot = float(c['成交热度'].values[0])
        conv = float(c['转化指数'].values[0])

        # 计算正确的同比
        tx_yoy_calc = ((tx - float(y['交易指数'].values[0])) / float(y['交易指数'].values[0])) if len(y) > 0 and float(y['交易指数'].values[0]) > 0 else 0
        hot_yoy_calc = ((hot - float(y['成交热度'].values[0])) / float(y['成交热度'].values[0])) if len(y) > 0 and float(y['成交热度'].values[0]) > 0 else 0
        conv_yoy_calc = ((conv - float(y['转化指数'].values[0])) / float(y['转化指数'].values[0])) if len(y) > 0 and float(y['转化指数'].values[0]) > 0 else 0

        # 提取报告中的同比值
        r = report_brands[brand]

        def parse_pct(s):
            if s is None or s == 'N/A':
                return None
            m = re.search(r'([+-]?\d+\.?\d*)%', str(s))
            if m:
                return float(m.group(1)) / 100
            return None

        tx_yoy_report = parse_pct(r['tx_yoy_str'])
        hot_yoy_report = parse_pct(r['hot_yoy_str'])
        conv_yoy_report = parse_pct(r['conv_yoy_str'])

        # 校验同比（允许0.2%的浮点误差）
        if tx_yoy_report is not None:
            if abs(tx_yoy_calc - tx_yoy_report) > 0.002:
                issues.append(
                    f"市场概览-品牌格局 [{brand}] 交易指数同比错误: 报告={r['tx_yoy_str']}, 正确={tx_yoy_calc:+.1%}"
                )
        if hot_yoy_report is not None:
            if abs(hot_yoy_calc - hot_yoy_report) > 0.002:
                issues.append(
                    f"市场概览-品牌格局 [{brand}] 成交人气同比错误: 报告={r['hot_yoy_str']}, 正确={hot_yoy_calc:+.1%}"
                )
        if conv_yoy_report is not None:
            if abs(conv_yoy_calc - conv_yoy_report) > 0.002:
                issues.append(
                    f"市场概览-品牌格局 [{brand}] 转化指数同比错误: 报告={r['conv_yoy_str']}, 正确={conv_yoy_calc:+.1%}"
                )

        # 校验环比（从源数据当期区块的环比列提取）
        tx_mom_src = float(c['交易指数环比'].values[0]) if '交易指数环比' in c.columns else 0
        hot_mom_src = float(c['成交热度环比'].values[0]) if '成交热度环比' in c.columns else 0
        conv_mom_src = float(c['转化指数环比'].values[0]) if '转化指数环比' in c.columns else 0

        tx_mom_report = parse_pct(r['tx_mom_str'])
        hot_mom_report = parse_pct(r['hot_mom_str'])
        conv_mom_report = parse_pct(r['conv_mom_str'])

        if tx_mom_report is not None:
            if abs(tx_mom_src - tx_mom_report) > 0.002:
                issues.append(
                    f"市场概览-品牌格局 [{brand}] 交易指数环比错误: 报告={r['tx_mom_str']}, 源数据={tx_mom_src:+.1%}"
                )
        if hot_mom_report is not None:
            if abs(hot_mom_src - hot_mom_report) > 0.002:
                issues.append(
                    f"市场概览-品牌格局 [{brand}] 成交人气环比错误: 报告={r['hot_mom_str']}, 源数据={hot_mom_src:+.1%}"
                )
        if conv_mom_report is not None:
            if abs(conv_mom_src - conv_mom_report) > 0.002:
                issues.append(
                    f"市场概览-品牌格局 [{brand}] 转化指数环比错误: 报告={r['conv_mom_str']}, 源数据={conv_mom_src:+.1%}"
                )

    return issues


def validate_top500(source_fp, report_fp):
    """校验TOP500商品sheet的同比和环比计算"""
    issues = []

    # 读取源数据
    df_top = pd.read_excel(source_fp, sheet_name='top500商品', header=0)
    df_top_curr = df_top[df_top['时间'] == '20260501-20260512'].copy()
    df_top_yoy = df_top[df_top['时间'] == '20250501-20250512'].copy()
    df_top_mom = df_top[df_top['时间'] == '20260401-20250412'].copy()

    for df_ in [df_top_curr, df_top_yoy, df_top_mom]:
        df_['品牌'] = df_['商品名称'].apply(get_brand_top)

    # 读取报告
    wb = openpyxl.load_workbook(report_fp)
    ws = wb['TOP500商品']

    # 查找板块一表头行
    header_row = None
    data_start_row = None
    for row in range(1, ws.max_row + 1):
        val = ws.cell(row=row, column=1).value
        if val == '品牌':
            header_row = row
            data_start_row = row + 1
            break

    if header_row is None:
        issues.append("TOP500商品：未找到'品牌'表头行")
        return issues

    # 提取报告中的品牌数据
    report_brands = {}
    for row in range(data_start_row, ws.max_row + 1):
        brand = ws.cell(row=row, column=1).value
        if brand is None or brand in ('洞察：', '结论：'):
            break
        tx_c = ws.cell(row=row, column=2).value
        tx_yoy_str = ws.cell(row=row, column=3).value
        tx_mom_str = ws.cell(row=row, column=4).value
        hot_c = ws.cell(row=row, column=5).value
        hot_yoy_str = ws.cell(row=row, column=6).value
        hot_mom_str = ws.cell(row=row, column=7).value
        sku_c = ws.cell(row=row, column=8).value
        sku_mom_str = ws.cell(row=row, column=9).value
        report_brands[brand] = {
            'tx_c': float(tx_c) if tx_c is not None else 0,
            'tx_yoy_str': tx_yoy_str,
            'tx_mom_str': tx_mom_str,
            'hot_c': float(hot_c) if hot_c is not None else 0,
            'hot_yoy_str': hot_yoy_str,
            'hot_mom_str': hot_mom_str,
            'sku_c': int(sku_c) if sku_c is not None else 0,
            'sku_mom_str': sku_mom_str,
        }

    check_brands = ['飞鹤', '金领冠', '爱他美', '美素佳儿']
    for brand in check_brands:
        if brand not in report_brands:
            continue

        c = df_top_curr[df_top_curr['品牌'] == brand]
        y = df_top_yoy[df_top_yoy['品牌'] == brand]
        m = df_top_mom[df_top_mom['品牌'] == brand]

        tx_c = c['交易指数'].sum() if len(c) > 0 else 0
        tx_y = y['交易指数'].sum() if len(y) > 0 else 0
        tx_m = m['交易指数'].sum() if len(m) > 0 else 0
        tx_yoy_calc = (tx_c - tx_y) / tx_y if tx_y > 0 else 0
        tx_mom_calc = (tx_c - tx_m) / tx_m if tx_m > 0 else 0

        hot_c = c['成交热度'].sum() if len(c) > 0 else 0
        hot_y = y['成交热度'].sum() if len(y) > 0 else 0
        hot_m = m['成交热度'].sum() if len(m) > 0 else 0
        hot_yoy_calc = (hot_c - hot_y) / hot_y if hot_y > 0 else 0
        hot_mom_calc = (hot_c - hot_m) / hot_m if hot_m > 0 else 0

        sku_c = len(c)
        sku_m = len(m)
        sku_mom_calc = (sku_c - sku_m) / sku_m if sku_m > 0 else 0

        r = report_brands[brand]

        def parse_pct(s):
            if s is None or s == 'N/A':
                return None
            m = re.search(r'([+-]?\d+\.?\d*)%', str(s))
            if m:
                return float(m.group(1)) / 100
            return None

        tx_yoy_report = parse_pct(r['tx_yoy_str'])
        tx_mom_report = parse_pct(r['tx_mom_str'])
        hot_yoy_report = parse_pct(r['hot_yoy_str'])
        hot_mom_report = parse_pct(r['hot_mom_str'])
        sku_mom_report = parse_pct(r['sku_mom_str'])

        if tx_yoy_report is not None and abs(tx_yoy_calc - tx_yoy_report) > 0.002:
            issues.append(
                f"TOP500-品牌格局 [{brand}] 交易指数同比错误: 报告={r['tx_yoy_str']}, 正确={tx_yoy_calc:+.1%}"
            )
        if tx_mom_report is not None and abs(tx_mom_calc - tx_mom_report) > 0.002:
            issues.append(
                f"TOP500-品牌格局 [{brand}] 交易指数环比错误: 报告={r['tx_mom_str']}, 正确={tx_mom_calc:+.1%}"
            )
        if hot_yoy_report is not None and abs(hot_yoy_calc - hot_yoy_report) > 0.002:
            issues.append(
                f"TOP500-品牌格局 [{brand}] 成交人气同比错误: 报告={r['hot_yoy_str']}, 正确={hot_yoy_calc:+.1%}"
            )
        if hot_mom_report is not None and abs(hot_mom_calc - hot_mom_report) > 0.002:
            issues.append(
                f"TOP500-品牌格局 [{brand}] 成交人气环比错误: 报告={r['hot_mom_str']}, 正确={hot_mom_calc:+.1%}"
            )
        if sku_mom_report is not None and abs(sku_mom_calc - sku_mom_report) > 0.002:
            issues.append(
                f"TOP500-品牌格局 [{brand}] 商品数环比错误: 报告={r['sku_mom_str']}, 正确={sku_mom_calc:+.1%}"
            )

    return issues


def validate_insights(report_fp):
    """校验洞察文字中的数值与表格数据的一致性"""
    issues = []

    wb = openpyxl.load_workbook(report_fp)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]

        # 收集所有表格中的百分比数值（品牌→指标→值）
        table_values = {}

        # 简单启发式：找表头行，收集数据
        for row in range(1, ws.max_row + 1):
            first_cell = ws.cell(row=row, column=1).value
            if first_cell in ('洞察：', '结论：'):
                # 读取洞察/结论文本
                text = ws.cell(row=row + 1, column=1).value
                if text is None:
                    continue
                text = str(text)

                # 提取所有百分比
                pcts = re.findall(r'([+-]?\d+\.?\d*)%', text)
                for pct_str in pcts:
                    pct_val = float(pct_str) / 100

                    # 检查这个百分比是否能在附近表格中找到
                    # 简单策略：扫描前后5行的数据，看是否有匹配的值
                    found = False
                    for scan_row in range(max(1, row - 10), min(ws.max_row + 1, row + 5)):
                        for col in range(1, ws.max_column + 1):
                            cell_val = ws.cell(row=scan_row, column=col).value
                            if cell_val is None:
                                continue
                            cell_str = str(cell_val)
                            if pct_str in cell_str or f"{pct_val:+.1%}" in cell_str:
                                found = True
                                break
                        if found:
                            break

                    if not found:
                        # 尝试更宽松的匹配（允许0.1%误差）
                        found_loose = False
                        for scan_row in range(max(1, row - 15), min(ws.max_row + 1, row + 5)):
                            for col in range(1, ws.max_column + 1):
                                cell_val = ws.cell(row=scan_row, column=col).value
                                if cell_val is None:
                                    continue
                                m = re.search(r'([+-]?\d+\.?\d*)%', str(cell_val))
                                if m:
                                    cell_pct = float(m.group(1)) / 100
                                    if abs(cell_pct - pct_val) < 0.001:
                                        found_loose = True
                                        break
                            if found_loose:
                                break

                        if not found_loose:
                            issues.append(
                                f"[{sheet_name}] 洞察文字中的 '{pct_str}%' 在附近表格中找不到对应数据，"
                                f"请检查洞察文字是否与表格一致"
                            )

    return issues


def validate_brand_names(report_fp):
    """校验洞察文字中是否使用了错误的品牌名"""
    issues = []

    # 子品牌→母品牌映射（洞察中应使用母品牌名）
    sub_brand_map = {
        '蓝臻': '美赞臣',
        '铂萃': '金领冠',
        '珍护': '金领冠',
        '菁护': '金领冠',
        '塞纳牧': '金领冠',
        '育护': '金领冠',
        '源初': '金领冠',
        '皇家': '美素佳儿',
    }

    wb = openpyxl.load_workbook(report_fp)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]

        for row in range(1, ws.max_row + 1):
            first_cell = ws.cell(row=row, column=1).value
            if first_cell in ('洞察：', '结论：'):
                text = ws.cell(row=row + 1, column=1).value
                if text is None:
                    continue
                text = str(text)

                for sub, parent in sub_brand_map.items():
                    # 排除"金领冠铂萃"这种组合（铂萃作为修饰语是可以的）
                    # 但单独的"蓝臻"应改为"美赞臣"
                    pattern = r'(?<!金领冠)(?<!伊利)' + sub
                    if re.search(pattern, text):
                        # 进一步检查是否是作为独立品牌名使用
                        # 简单规则：如果前面没有金领冠/伊利，单独出现的子品牌名可能有问题
                        if sub == '蓝臻' and '蓝臻' in text and '美赞臣' not in text:
                            issues.append(
                                f"[{sheet_name}] 洞察文字中使用了子品牌名'蓝臻'，"
                                f"应使用母品牌名'美赞臣'（如'美赞臣蓝臻'）"
                            )

    return issues


def main():
    if len(sys.argv) < 3:
        print("用法: python data_validator.py 源数据.xlsx 输出报告.xlsx")
        sys.exit(1)

    source_fp = sys.argv[1]
    report_fp = sys.argv[2]

    print("=" * 60)
    print("猫超周会报告 - 最终数据校验")
    print("=" * 60)
    print(f"源数据: {source_fp}")
    print(f"报告  : {report_fp}")
    print()

    all_issues = []

    print("[1/4] 校验市场概览同比/环比计算...")
    all_issues.extend(validate_market_overview(source_fp, report_fp))

    print("[2/4] 校验TOP500商品同比/环比计算...")
    all_issues.extend(validate_top500(source_fp, report_fp))

    print("[3/4] 校验洞察文字数值一致性...")
    all_issues.extend(validate_insights(report_fp))

    print("[4/4] 校验品牌名一致性...")
    all_issues.extend(validate_brand_names(report_fp))

    print()
    if all_issues:
        print("❌ 数据校验发现以下问题：")
        print()
        for i, issue in enumerate(all_issues, 1):
            print(f"  {i}. {issue}")
        print()
        print(f"共发现 {len(all_issues)} 个问题，请修正后重新生成报告。")
        sys.exit(1)
    else:
        print("✅ 数据校验通过，所有计算和洞察文字均正确。")
        sys.exit(0)


if __name__ == '__main__':
    main()
