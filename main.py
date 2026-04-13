import pandas as pd
from datetime import datetime
import os
import sys

# 解决 Windows 控制台中文显示问题
if sys.platform.startswith('win'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

print("=== Neuro-AI 随访管理系统 v3.5（修复3医生显示问题） ===\n")

PATIENTS_FILE = 'patients.csv'
FOLLOWUP_FILE = 'followup_records.xlsx'
SUMMARY_FILE = '随访系统汇总报告.xlsx'

if not os.path.exists(PATIENTS_FILE):
    print(f"错误：未找到 {PATIENTS_FILE}")
    sys.exit(1)
if not os.path.exists(FOLLOWUP_FILE):
    print(f"错误：未找到 {FOLLOWUP_FILE}")
    sys.exit(1)

# ====================== 1. 读取数据 ======================
df = pd.read_csv(PATIENTS_FILE)
follow_df = pd.read_excel(FOLLOWUP_FILE)

print(f"患者表中的医生: {sorted(df['doctor'].unique()) if 'doctor' in df.columns else '无doctor列'}")
print(f"随访记录表中的医生: {sorted(follow_df['doctor'].unique()) if 'doctor' in follow_df.columns else '无doctor列'}")

# ====================== 2. 字段适配 ======================
if 'last_visit_date' in df.columns:
    df['last_followup_date'] = pd.to_datetime(df['last_visit_date'], errors='coerce')
else:
    df['last_followup_date'] = pd.NaT

if 'followup_days' not in df.columns:
    df['followup_days'] = 30

# ====================== 3. 处理随访记录 + revenue ======================
if not follow_df.empty:
    follow_df['follow_date'] = pd.to_datetime(follow_df['follow_date'], errors='coerce')
    
    if 'revenue' not in follow_df.columns:
        follow_df['revenue'] = 0.0
        print("提示：未找到 'revenue' 列，已自动添加并默认为 0\n")
    
    latest_follow = (
        follow_df.sort_values('follow_date')
                 .groupby('patient_id')
                 .tail(1)
    )
    
    df = df.merge(
        latest_follow[['patient_id', 'contact_done', 'revisit', 'follow_date', 'revenue']],
        on='patient_id',
        how='left'
    )
    
    df['contact_done'] = df['contact_done'].fillna(0).astype(int)
    df['revisit'] = df['revisit'].fillna(0).astype(int)
    df['revenue'] = df['revenue'].fillna(0.0)
    df['follow_date'] = df['follow_date'].fillna(pd.NaT)
else:
    df['contact_done'] = 0
    df['revisit'] = 0
    df['revenue'] = 0.0
    df['follow_date'] = pd.NaT

# ====================== 4. 计算核心指标 ======================
today = datetime.now().date()

def calculate_days_since(dt):
    if pd.isna(dt):
        return 999
    try:
        return (today - dt.date()).days
    except:
        return 999

df['days_since'] = df['last_followup_date'].apply(calculate_days_since)

df['overdue'] = (
    (df['days_since'] > df['followup_days']) & 
    (df['contact_done'] != 1)
)

df['followed_up'] = df['contact_done'] == 1

# ====================== 5. 系统总览 ======================
total_patients = len(df)
followed_count = df['followed_up'].sum()
overall_completion_rate = followed_count / total_patients * 100 if total_patients > 0 else 0
overdue_count = df['overdue'].sum()
overdue_rate = overdue_count / total_patients * 100 if total_patients > 0 else 0

# ====================== 6. 医生统计（关键修复：确保3个医生都显示） ======================
doctor_stats = pd.DataFrame()
total_revenue = 0.0

if not follow_df.empty and 'doctor' in follow_df.columns:
    # 以随访记录表中的医生为主（保证所有做过随访的医生都出现）
    doctor_stats = follow_df.groupby('doctor').agg(
        成功联系=('contact_done', 'sum'),
        带来复诊=('revisit', 'sum'),
        总收入=('revenue', 'sum')
    ).reset_index()
    
    # 补充患者表中的负责患者数和随访完成率
    if 'doctor' in df.columns:
        patient_stats = df.groupby('doctor').agg(
            负责患者数=('patient_id', 'nunique'),
            已随访人数=('followed_up', 'sum'),
            超期人数=('overdue', 'sum')
        ).reset_index()
        
        doctor_stats = pd.merge(doctor_stats, patient_stats, on='doctor', how='left')
    
    # 填充缺失值（第三个医生可能在患者表中没有记录）
    doctor_stats['负责患者数'] = doctor_stats['负责患者数'].fillna(0).astype(int)
    doctor_stats['已随访人数'] = doctor_stats['已随访人数'].fillna(0).astype(int)
    doctor_stats['超期人数'] = doctor_stats['超期人数'].fillna(0).astype(int)
    
    # 计算随访完成率（核心指标）
    doctor_stats['医生随访完成率(%)'] = (
        doctor_stats['已随访人数'] / doctor_stats['负责患者数'].replace(0, 1) * 100
    ).round(2)
    
    doctor_stats['联系执行率(%)'] = (doctor_stats['成功联系'] / doctor_stats['负责患者数'].replace(0, 1) * 100).round(2)
    doctor_stats['复诊转化率(%)'] = (doctor_stats['带来复诊'] / doctor_stats['成功联系'].replace(0, 1) * 100).round(2)
    doctor_stats['平均复诊收入(元)'] = (doctor_stats['总收入'] / doctor_stats['带来复诊'].replace(0, 1)).round(2)
    
    # 排序
    doctor_stats = doctor_stats.sort_values(['总收入', '医生随访完成率(%)'], ascending=[False, False]).reset_index(drop=True)
    
    total_revenue = doctor_stats['总收入'].sum()

# ====================== 7. 生成汇总 Excel ======================
with pd.ExcelWriter(SUMMARY_FILE, engine='openpyxl') as writer:
    # Sheet 1: 系统总览
    summary_data = {
        '指标': ['总患者数', '已随访人数', '整体随访完成率(%)', '超期人数', '超期率(%)', '系统总复诊收入(元)'],
        '数值': [total_patients, followed_count, round(overall_completion_rate, 1),
                 overdue_count, round(overdue_rate, 1), round(total_revenue, 2)]
    }
    pd.DataFrame(summary_data).to_excel(writer, sheet_name='系统总览', index=False)
    
    # Sheet 2: 医生绩效排名
    if not doctor_stats.empty:
        cols_order = ['doctor', '负责患者数', '已随访人数', '医生随访完成率(%)', 
                     '联系执行率(%)', '复诊转化率(%)', '带来复诊', '总收入', '平均复诊收入(元)', '超期人数']
        available_cols = [c for c in cols_order if c in doctor_stats.columns]
        doctor_stats[available_cols].to_excel(writer, sheet_name='医生绩效排名', index=False)
    else:
        pd.DataFrame({'提示': ['暂无医生数据']}).to_excel(writer, sheet_name='医生绩效排名', index=False)

print(f"✅ 汇总报告已生成！文件：{os.path.abspath(SUMMARY_FILE)}")
print(f"本次运行检测到的医生数量：{len(doctor_stats) if not doctor_stats.empty else 0}")
print("请打开 Excel 检查“医生绩效排名”工作表，3个医生应该都出现了。")