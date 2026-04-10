import pandas as pd
import re
import numpy as np
import os
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl import load_workbook

# ====================== 配置 ======================
# 文件路径
MCN_FILE = 'MCN_MCN月账单_202603_汇总.csv'
LEADER_FILE = '团长_一级团月账单_202603_汇总.csv'

# 列名配置
主体列名 = "商家主体信息"
订单id列_mcn = "订单id"
订单id列_leader = "订单id"
leader列名 = "leader"
mcn列名 = "mcn"

# 要删除的列
mcn_columns_to_drop = ['机构分成比例', '机构分成', '返还机构分成', '返还站外推广费', '备注']
leader_columns_to_drop = ['二级团长分成比例', '二级团长分成', '返还二级团长分成', '备注', '级别']

# ====================== ID列强制转文本 ======================
id_columns = [
    "订单id", "订单ID", "order_id",
    "达人id", "达人ID", "talent_id", "达人编号",
    "用户id", "用户ID", "user_id",
    "mcn_id", "MCN ID",
    "团长id", "团长ID", "leader_id",
]

# ====================== 读取数据 ======================
print("正在读取MCN月账单文件...")

# 读取时就强制ID列为字符串
dtype_dict = {col: str for col in id_columns}
df_mcn = pd.read_csv(MCN_FILE, dtype=dtype_dict)

print(f"MCN月账单读取完成！总行数：{len(df_mcn)}")
print(f"MCN月账单列名：{list(df_mcn.columns)}\n")

print("正在读取团长月账单文件...")
df_leader = pd.read_csv(LEADER_FILE, dtype=dtype_dict)

print(f"团长月账单读取完成！总行数：{len(df_leader)}")
print(f"团长月账单列名：{list(df_leader.columns)}\n")

# ====================== 数据预处理 ======================
print("正在创建订单ID到团长的映射...")
df_leader[订单id列_leader] = df_leader[订单id列_leader].astype(str).str.strip()
df_leader[leader列名] = df_leader[leader列名].astype(str).str.strip()

leader_map = df_leader.drop_duplicates(subset=[订单id列_leader], keep='first') \
                      .set_index(订单id列_leader)[leader列名].to_dict()

print(f"创建了 {len(leader_map)} 个订单ID到团长的映射\n")

# ====================== 辅助函数 ======================
def parse_commission_rate(rate):
    if pd.isna(rate):
        return np.nan
    rate_str = str(rate).strip().lower()
    if '%' in rate_str:
        try:
            return float(rate_str.replace('%', '')) / 100
        except:
            return np.nan
    try:
        return float(rate_str)
    except:
        return np.nan


def calculate_commission_summary(row):
    rate = row['佣金率_数值']
    commission = row['佣金']
    refund = row['返还佣金']
    talent = row.get('达人分成', 0)
    talent_refund = row.get('返还达人分成', 0)
   
    if pd.isna(rate) or pd.isna(commission) or pd.isna(refund):
        return np.nan
   
    if abs(rate - 0.0001) < 1e-8:  # 0.01%
        return commission + refund
    else:
        talent = 0 if pd.isna(talent) else talent
        talent_refund = 0 if pd.isna(talent_refund) else talent_refund
        return (commission + refund) - (talent + talent_refund)


def force_id_to_text(df):
    """强制所有ID列转为纯文本（防止科学计数法）"""
    for col in id_columns:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()
    return df


def beautify_excel(filename):
    """仅美化 '开票汇总' sheet"""
    try:
        print("  ⏳ 正在美化Excel表格...")
        wb = load_workbook(filename)
        ws = wb['开票汇总']
       
        # 样式定义
        header_font = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
        header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
        subtitle_font = Font(name='微软雅黑', size=12, bold=True)
        subtitle_fill = PatternFill(start_color='E6E6E6', end_color='E6E6E6', fill_type='solid')
        total_font = Font(name='微软雅黑', size=11, bold=True)
        total_fill = PatternFill(start_color='D9E1F2', end_color='D9E1F2', fill_type='solid')
        center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                             top=Side(style='thin'), bottom=Side(style='thin'))
       
        # 设置列宽和行高
        for col in range(1, 11):
            ws.column_dimensions[get_column_letter(col)].width = 18
        for row in range(1, 101):
            ws.row_dimensions[row].height = 18
       
        # 查找总计行
        mcn_total_row = None
        leader_total_row = None
        for r in range(3, 51):
            if ws.cell(r, 1).value == 'MCN总计':
                mcn_total_row = r
            if ws.cell(r, 6).value == '团长总计':
                leader_total_row = r
       
        # 应用样式
        for row in range(1, min(ws.max_row + 1, 101)):
            for col in range(1, 11):
                cell = ws.cell(row=row, column=col)
                cell.alignment = center_alignment
               
                if row == 1 and col == 1 and cell.value == 'MCN佣金汇总':
                    cell.font = subtitle_font
                    cell.fill = subtitle_fill
                    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
               
                elif row == 1 and col == 6 and cell.value == '团长服务费汇总':
                    cell.font = subtitle_font
                    cell.fill = subtitle_fill
                    ws.merge_cells(start_row=1, start_column=6, end_row=1, end_column=8)
               
                elif row == 2 and col <= 4 and cell.value in ['商家主体信息', 'mcn', '团长归属', '佣金汇总']:
                    cell.font = header_font
                    cell.fill = header_fill
                elif row == 2 and 6 <= col <= 8 and cell.value in ['商家主体信息', '团长', '服务费汇总']:
                    cell.font = header_font
                    cell.fill = header_fill
               
                elif mcn_total_row and row == mcn_total_row and col <= 4:
                    cell.font = total_font
                    cell.fill = total_fill
                    if col == 1:
                        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
                elif leader_total_row and row == leader_total_row and 6 <= col <= 8:
                    cell.font = total_font
                    cell.fill = total_fill
                    if col == 6:
                        ws.merge_cells(start_row=row, start_column=6, end_row=row, end_column=7)
               
                if (col <= 4 and row >= 2) or (6 <= col <= 8 and row >= 2):
                    cell.border = thin_border
       
        wb.save(filename)
        print("  ✨ 开票汇总表美化完成")
       
    except Exception as e:
        print(f"  ⚠️ 美化Excel时出错：{e}")


# ====================== 主循环 ======================
while True:
    print("\n" + "="*50)
    user_input = input("请输入要查询的商家主体信息（多个用逗号分隔，输入q退出）：").strip()
   
    if user_input.lower() == 'q':
        break
    if not user_input:
        print("输入不能为空！")
        continue
   
    search_terms = re.split(r'[,，\s]+', user_input)
    search_terms = [term.strip() for term in search_terms if term.strip()]
   
    print(f"\n🔍 搜索主体：{search_terms}")
   
    # 筛选数据
    mask_mcn = pd.Series([False] * len(df_mcn))
    mask_leader = pd.Series([False] * len(df_leader))
   
    for term in search_terms:
        mask_mcn |= df_mcn[主体列名].astype(str).str.contains(term, case=False, na=False)
        mask_leader |= df_leader[主体列名].astype(str).str.contains(term, case=False, na=False)
   
    result_mcn = df_mcn[mask_mcn].copy()
    result_leader = df_leader[mask_leader].copy()
   
    mcn_count = len(result_mcn)
    leader_count = len(result_leader)
   
    if mcn_count == 0 and leader_count == 0:
        print(f"\n❌ 未找到匹配 {search_terms} 的数据")
        continue
   
    print(f"\n✅ 找到数据：MCN表 {mcn_count}条，团长表 {leader_count}条")
   
    # ====================== 处理MCN表 ======================
    if mcn_count > 0:
        print("\n📊 正在处理MCN表数据...")
        result_mcn[订单id列_mcn] = result_mcn[订单id列_mcn].astype(str).str.strip()
        result_mcn['所属团长'] = result_mcn[订单id列_mcn].map(leader_map).fillna('')
       
        print(f"    成功匹配团长的记录：{result_mcn['所属团长'].str.strip().ne('').sum()}条")
        print(f"    未匹配团长的记录：{result_mcn['所属团长'].str.strip().eq('').sum()}条")
       
        # 计算佣金汇总
        if all(col in result_mcn.columns for col in ['佣金率', '佣金', '返还佣金']):
            print("  计算佣金汇总...")
            result_mcn['佣金率_数值'] = result_mcn['佣金率'].apply(parse_commission_rate)
           
            for col in ['佣金', '返还佣金', '达人分成', '返还达人分成']:
                if col in result_mcn.columns:
                    result_mcn[col] = pd.to_numeric(result_mcn[col], errors='coerce')
           
            result_mcn['佣金汇总'] = result_mcn.apply(calculate_commission_summary, axis=1)
            result_mcn.drop(columns=['佣金率_数值'], inplace=True, errors='ignore')
           
            print(f"  💰 MCN表佣金汇总统计：总和 {result_mcn['佣金汇总'].sum():,.2f} | 平均值 {result_mcn['佣金汇总'].mean():,.2f}")
   
    # ====================== 处理团长表 ======================
    if leader_count > 0:
        print("\n📊 正在处理团长表数据...")
        if '分成' in result_leader.columns and '返还分成' in result_leader.columns:
            result_leader['分成'] = pd.to_numeric(result_leader['分成'], errors='coerce').fillna(0)
            result_leader['返还分成'] = pd.to_numeric(result_leader['返还分成'], errors='coerce').fillna(0)
            result_leader['服务费汇总'] = result_leader['分成'] + result_leader['返还分成']
           
            print(f"  💰 团长表服务费汇总统计：总和 {result_leader['服务费汇总'].sum():,.2f} | 平均值 {result_leader['服务费汇总'].mean():,.2f}")
   
    # ====================== 保存结果 ======================
    save = input("\n是否保存结果？(y/n): ").strip().lower()
    if save != 'y':
        continue
   
    safe_terms = [re.sub(r'[\\\/*?:\"<>|]', "_", term) for term in search_terms]
    filename = f"筛选结果_{'_'.join(safe_terms)}.xlsx"
   
    try:
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            # 保存前再次强制ID列为文本
            if mcn_count > 0:
                result_mcn = force_id_to_text(result_mcn)
            if leader_count > 0:
                result_leader = force_id_to_text(result_leader)
            
            # 保存MCN表
            if mcn_count > 0:
                drop_cols = [col for col in mcn_columns_to_drop if col in result_mcn.columns]
                if drop_cols:
                    result_mcn = result_mcn.drop(columns=drop_cols, errors='ignore')
                
                if '所属团长' in result_mcn.columns:
                    cols = list(result_mcn.columns)
                    cols.remove('所属团长')
                    cols.append('所属团长')
                    result_mcn = result_mcn[cols]
                
                result_mcn.to_excel(writer, sheet_name='mcn', index=False)
                print(f"  ✅ MCN表已保存到sheet 'mcn'，共{len(result_mcn)}行")
           
            # 保存团长表
            if leader_count > 0:
                drop_cols = [col for col in leader_columns_to_drop if col in result_leader.columns]
                if drop_cols:
                    result_leader = result_leader.drop(columns=drop_cols, errors='ignore')
                
                result_leader.to_excel(writer, sheet_name='团长', index=False)
                print(f"  ✅ 团长表已保存到sheet '团长'，共{len(result_leader)}行")
           
            # ====================== 创建开票汇总 ======================
            print("\n📊 正在创建开票汇总...")
            wb = writer.book
            pivot_sheet = wb.create_sheet('开票汇总')
           
            row_offset = 1
           
            # MCN部分（左侧）
            if mcn_count > 0 and '佣金汇总' in result_mcn.columns:
                result_mcn['佣金汇总'] = result_mcn['佣金汇总'].fillna(0)
                mcn_pivot = result_mcn.groupby([主体列名, mcn列名, '所属团长'], dropna=False)['佣金汇总'].sum().reset_index()
                mcn_pivot = mcn_pivot[abs(mcn_pivot['佣金汇总']) > 1e-8]
                mcn_pivot = mcn_pivot.sort_values([主体列名, mcn列名])
               
                pivot_sheet.cell(row=1, column=1, value='MCN佣金汇总')
                headers = ['商家主体信息', 'mcn', '团长归属', '佣金汇总']
                for col, h in enumerate(headers, 1):
                    pivot_sheet.cell(2, col, h)
               
                for i, (_, r) in enumerate(mcn_pivot.iterrows(), 3):
                    pivot_sheet.cell(i, 1, r[主体列名])
                    pivot_sheet.cell(i, 2, r[mcn列名])
                    pivot_sheet.cell(i, 3, r['所属团长'])
                    pivot_sheet.cell(i, 4, round(r['佣金汇总'], 2))
               
                total_row = len(mcn_pivot) + 3
                pivot_sheet.cell(total_row, 1, 'MCN总计')
                pivot_sheet.cell(total_row, 4, round(mcn_pivot['佣金汇总'].sum(), 2))
               
                print(f"  ✅ MCN佣金汇总表（A-D列）创建完成，共{len(mcn_pivot)}行")
           
            # 团长部分（右侧，从F列开始）
            if leader_count > 0 and '服务费汇总' in result_leader.columns:
                leader_pivot = result_leader.groupby([主体列名, leader列名])['服务费汇总'].sum().reset_index()
                leader_pivot = leader_pivot.sort_values(主体列名)
               
                start_col = 6
                pivot_sheet.cell(1, start_col, '团长服务费汇总')
                headers = ['商家主体信息', '团长', '服务费汇总']
                for col, h in enumerate(headers, start_col):
                    pivot_sheet.cell(2, col, h)
               
                for i, (_, r) in enumerate(leader_pivot.iterrows(), 3):
                    pivot_sheet.cell(i, start_col, r[主体列名])
                    pivot_sheet.cell(i, start_col + 1, r[leader列名])
                    pivot_sheet.cell(i, start_col + 2, round(r['服务费汇总'], 2))
               
                total_row = len(leader_pivot) + 3
                pivot_sheet.cell(total_row, start_col, '团长总计')
                pivot_sheet.cell(total_row, start_col + 2, round(leader_pivot['服务费汇总'].sum(), 2))
               
                print(f"  ✅ 团长服务费汇总表（F-H列）创建完成，共{len(leader_pivot)}行")
           
            print(f"\n✅ 所有结果已保存到：{filename}")
            print(f"  文件大小：{os.path.getsize(filename)/1024:.2f} KB")
           
            # 美化
            beautify_excel(filename)
           
    except Exception as e:
        print(f"❌ 保存失败：{e}")
        import traceback
        traceback.print_exc()

print("\n程序结束")