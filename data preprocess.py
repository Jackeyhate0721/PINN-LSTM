import pandas as pd
import os
import re
from datetime import datetime


def process_battery_physics(folder_path):
    battery_name = os.path.basename(folder_path)
    print(f"\n🚀 处理电池: {battery_name}")

    # 获取所有Excel文件
    all_files = [f for f in os.listdir(folder_path)
                 if f.lower().endswith('.xlsx') and not f.startswith('~$')]
    print(f"   找到 {len(all_files)} 个Excel文件")

    if len(all_files) == 0:
        return None

    # 按日期排序
    def extract_date(filename):
        nums = re.findall(r'(\d+)', filename)
        if len(nums) >= 3:
            try:
                m, d, y = int(nums[-3]), int(nums[-2]), int(nums[-1])
                return datetime(2000 + y, m, d)
            except:
                return datetime(1970, 1, 1)
        return datetime(1970, 1, 1)

    sorted_files = sorted(all_files, key=extract_date)

    NOMINAL_CAP = 1.1  # 标称容量1.1Ah
    results = []
    current_cycle_offset = 0
    last_valid_capacity = None

    for i, file in enumerate(sorted_files, 1):
        file_path = os.path.join(folder_path, file)
        print(f"   [{i}/{len(sorted_files)}] 处理文件: {file}")

        try:
            xl = pd.ExcelFile(file_path)

            # 检查是否有Statistics工作表
            stat_sheet = None
            chan_sheet = None

            for sheet in xl.sheet_names:
                sheet_lower = sheet.lower()
                if 'statistics' in sheet_lower:
                    stat_sheet = sheet
                elif 'channel' in sheet_lower:
                    chan_sheet = sheet

            if not stat_sheet:
                print(f"     ⚠️ 没有Statistics工作表，跳过")
                continue

            print(f"     使用Statistics工作表: {stat_sheet}")

            # 读取Statistics数据
            df_stat = pd.read_excel(xl, sheet_name=stat_sheet)
            df_stat.columns = df_stat.columns.str.strip()

            print(f"     Statistics数据形状: {df_stat.shape}")

            # 检查关键列是否存在
            required_columns = ['Cycle_Index', 'Discharge_Capacity(Ah)', 'Internal_Resistance(Ohm)']
            missing_cols = [col for col in required_columns if col not in df_stat.columns]

            if missing_cols:
                print(f"     ⚠️ 缺少关键列: {missing_cols}，跳过")
                continue

            # 从Channel文件提取CCCT和CVCT（如果存在）
            ccct_data = {}
            cvct_data = {}
            charge_time_data = {}
            discharge_time_data = {}

            if chan_sheet:
                try:
                    print(f"     从Channel工作表提取数据: {chan_sheet}")
                    df_chan = pd.read_excel(xl, sheet_name=chan_sheet)
                    df_chan.columns = df_chan.columns.str.strip()

                    # 提取每个循环的CCCT、CVCT、充放电时间
                    if 'Cycle_Index' in df_chan.columns and 'Step_Index' in df_chan.columns:
                        for cycle_idx, group in df_chan.groupby('Cycle_Index'):
                            # Step_Index 2: 恒流充电 (CC)
                            cc_step = group[group['Step_Index'] == 2]
                            if not cc_step.empty and 'Step_Time(s)' in cc_step.columns:
                                ccct_val = cc_step['Step_Time(s)'].max()
                                if pd.notna(ccct_val) and ccct_val > 0:
                                    ccct_data[cycle_idx] = ccct_val

                            # Step_Index 4: 恒压充电 (CV)
                            cv_step = group[group['Step_Index'] == 4]
                            if not cv_step.empty and 'Step_Time(s)' in cv_step.columns:
                                cvct_val = cv_step['Step_Time(s)'].max()
                                if pd.notna(cvct_val) and cvct_val > 0:
                                    cvct_data[cycle_idx] = cvct_val

                            # 总充电时间（CC+CV）
                            if cycle_idx in ccct_data and cycle_idx in cvct_data:
                                charge_time_data[cycle_idx] = ccct_data[cycle_idx] + cvct_data[cycle_idx]

                            # 放电时间 - 使用Statistics中的值，避免累积问题
                            # 放电步骤通常不是Step_Index 2或4
                            discharge_steps = group[~group['Step_Index'].isin([2, 4])]
                            if not discharge_steps.empty and 'Step_Time(s)' in discharge_steps.columns:
                                discharge_time = discharge_steps['Step_Time(s)'].sum()
                                if pd.notna(discharge_time) and discharge_time > 0:
                                    discharge_time_data[cycle_idx] = discharge_time

                        print(f"     提取到 {len(ccct_data)} 个CCCT, {len(cvct_data)} 个CVCT")
                    else:
                        print(f"     ⚠️ Channel文件缺少必要列")

                except Exception as e:
                    print(f"     ⚠️ Channel数据处理异常: {e}")

            # 处理Statistics中的每一行数据
            for idx, row in df_stat.iterrows():
                try:
                    # 获取循环索引
                    cycle_idx = int(row['Cycle_Index'])
                    global_cycle = cycle_idx + current_cycle_offset

                    # 获取原始放电容量
                    raw_capacity = float(row['Discharge_Capacity(Ah)'])

                    # 处理容量数据 - 处理累积值
                    if idx == 0 or cycle_idx == 1:
                        # 文件中的第一个循环或循环1
                        actual_capacity = raw_capacity
                        # 如果值异常大，可能是累积值
                        if actual_capacity > 2.0:
                            actual_capacity = raw_capacity / cycle_idx
                    else:
                        # 计算与上一个循环的差值
                        prev_idx = idx - 1
                        while prev_idx >= 0 and df_stat.iloc[prev_idx]['Cycle_Index'] >= cycle_idx:
                            prev_idx -= 1

                        if prev_idx >= 0:
                            prev_raw = df_stat.iloc[prev_idx]['Discharge_Capacity(Ah)']
                            prev_cycle = df_stat.iloc[prev_idx]['Cycle_Index']

                            if cycle_idx > prev_cycle:
                                # 正常情况：当前循环 > 上一个循环
                                actual_capacity = raw_capacity - prev_raw
                            else:
                                # 异常情况：可能是新文件，循环重新开始
                                actual_capacity = raw_capacity
                        else:
                            actual_capacity = raw_capacity

                    # 进一步过滤和修正
                    if actual_capacity <= 0.1 or actual_capacity > 2.5:
                        # 使用最近的有效值或默认值
                        if last_valid_capacity is not None and 0.1 < last_valid_capacity < 1.5:
                            actual_capacity = last_valid_capacity
                        else:
                            actual_capacity = 1.0  # 默认值

                    # 更新最后有效容量
                    if 0.1 < actual_capacity < 1.5:
                        last_valid_capacity = actual_capacity

                    # 获取内阻
                    resistance = float(row['Internal_Resistance(Ohm)']) if pd.notna(
                        row['Internal_Resistance(Ohm)']) else 0

                    # 获取其他物理量
                    charge_time = float(row.get('Charge_Time(s)', 0)) if pd.notna(row.get('Charge_Time(s)', 0)) else 0
                    discharge_time = float(row.get('Discharge_Time(s)', 0)) if pd.notna(
                        row.get('Discharge_Time(s)', 0)) else 0
                    current_val = float(row.get('Current(A)', 0)) if pd.notna(row.get('Current(A)', 0)) else 0
                    voltage_val = float(row.get('Voltage(V)', 0)) if pd.notna(row.get('Voltage(V)', 0)) else 0
                    charge_capacity = float(row.get('Charge_Capacity(Ah)', 0)) if pd.notna(
                        row.get('Charge_Capacity(Ah)', 0)) else 0
                    charge_energy = float(row.get('Charge_Energy(Wh)', 0)) if pd.notna(
                        row.get('Charge_Energy(Wh)', 0)) else 0
                    discharge_energy = float(row.get('Discharge_Energy(Wh)', 0)) if pd.notna(
                        row.get('Discharge_Energy(Wh)', 0)) else 0
                    test_time = float(row.get('Test_Time(s)', 0)) if pd.notna(row.get('Test_Time(s)', 0)) else 0

                    # 获取该循环的CCCT和CVCT（来自Channel数据）
                    ccct_val = ccct_data.get(cycle_idx, 0)
                    cvct_val = cvct_data.get(cycle_idx, 0)

                    # 优先使用Channel数据中的充电时间
                    if cycle_idx in charge_time_data and charge_time_data[cycle_idx] > 0:
                        charge_time = charge_time_data[cycle_idx]

                    # 使用Statistics中的放电时间（通常更准确）
                    # 避免使用Channel中的累积放电时间

                    # 计算SoH（基于标称容量1.1Ah）
                    soh = actual_capacity / NOMINAL_CAP
                    # 限制SoH在合理范围内
                    soh = max(0, min(soh, 1.2))

                    # 构建结果
                    result_row = {
                        'Global_Cycle': global_cycle,
                        'File_Cycle': cycle_idx,
                        'Capacity(Ah)': round(actual_capacity, 6),
                        'SoH': round(soh, 6),
                        'Resistance(Ohm)': round(resistance, 6),
                        'CCCT(s)': round(ccct_val, 2),
                        'CVCT(s)': round(cvct_val, 2),
                        'Total_Charge_Time(s)': round(charge_time, 2),
                        'Discharge_Time(s)': round(discharge_time, 2),
                        'Current(A)': round(current_val, 4),
                        'Voltage(V)': round(voltage_val, 4),
                        'Charge_Capacity(Ah)': round(charge_capacity, 6),
                        'Charge_Energy(Wh)': round(charge_energy, 6),
                        'Discharge_Energy(Wh)': round(discharge_energy, 6),
                        'Test_Time(s)': round(test_time, 2),
                        'Date_Time': str(row.get('Date_Time', '')),
                        'Source_File': file,
                        'Raw_Capacity(Ah)': round(raw_capacity, 6)
                    }

                    results.append(result_row)

                except Exception as e:
                    print(f"     第{idx}行处理出错: {e}")
                    continue

            if len(df_stat) > 0:
                max_cycle = df_stat['Cycle_Index'].max()
                current_cycle_offset += max_cycle
                print(f"     成功提取 {len(df_stat)} 个循环数据")
            else:
                print(f"     ⚠️ 未从此文件提取到有效数据")

        except Exception as e:
            print(f"     ❌ 文件处理失败: {e}")
            continue

    if results:
        final_df = pd.DataFrame(results)

        # 清理和过滤
        final_df = final_df[final_df['Capacity(Ah)'] > 0.1]
        final_df = final_df[final_df['Capacity(Ah)'] <= 1.5]
        final_df = final_df[final_df['SoH'] <= 1.2]
        final_df = final_df.sort_values('Global_Cycle')

        # 重新索引Global_Cycle以确保连续性
        final_df = final_df.reset_index(drop=True)
        final_df['Global_Cycle'] = range(1, len(final_df) + 1)

        # 修正放电时间（如果过大，可能是累积值）
        # 正常放电时间应该在几百到几千秒范围内
        if 'Discharge_Time(s)' in final_df.columns:
            median_discharge = final_df['Discharge_Time(s)'].median()
            if median_discharge > 10000:  # 如果中位数大于10000秒，可能有问题
                print(f"     ⚠️ 放电时间异常，中位数为 {median_discharge:.0f} 秒")
                # 可以使用其他方法估算或使用默认值
                # 这里我们保留原值，但标记为可能需要检查

        # 计算容量衰减
        if len(final_df) >= 20:
            initial_capacity = final_df['Capacity(Ah)'].iloc[:10].mean()
            final_capacity = final_df['Capacity(Ah)'].iloc[-10:].mean()
            capacity_fade = ((initial_capacity - final_capacity) / initial_capacity) * 100
        else:
            initial_capacity = final_capacity = capacity_fade = 0

        # 保存最终数据集
        output_name = f"{battery_name}.csv"
        final_df.to_csv(output_name, index=False)

        # 打印统计信息
        print(f"\n   📊 数据集统计信息:")
        print(f"     总循环数: {len(final_df)}")
        print(f"     容量范围: {final_df['Capacity(Ah)'].min():.3f} - {final_df['Capacity(Ah)'].max():.3f} Ah")
        print(f"     平均容量: {final_df['Capacity(Ah)'].mean():.3f} Ah")
        print(f"     SoH范围: {final_df['SoH'].min():.2%} - {final_df['SoH'].max():.2%}")
        print(f"     平均SoH: {final_df['SoH'].mean():.2%}")
        print(f"     内阻范围: {final_df['Resistance(Ohm)'].min():.4f} - {final_df['Resistance(Ohm)'].max():.4f} Ohm")
        print(f"     平均内阻: {final_df['Resistance(Ohm)'].mean():.4f} Ohm")
        print(f"     有CCCT数据的循环: {len(final_df[final_df['CCCT(s)'] > 0])}")
        print(f"     有CVCT数据的循环: {len(final_df[final_df['CVCT(s)'] > 0])}")
        if capacity_fade > 0:
            print(f"     容量衰减: {capacity_fade:.1f}%")
        print(f"   ✅ 生成最终数据集: {output_name}")

        # 显示数据预览
        print(f"\n   数据预览（前10行）:")
        preview_cols = ['Global_Cycle', 'Capacity(Ah)', 'SoH', 'Resistance(Ohm)',
                        'CCCT(s)', 'CVCT(s)', 'Total_Charge_Time(s)', 'Discharge_Time(s)']
        available_cols = [col for col in preview_cols if col in final_df.columns]
        print(final_df[available_cols].head(10).to_string())

        # 生成简要报告
        report = f"""
        {'=' * 60}
        电池数据集生成报告: {battery_name}
        {'=' * 60}
        文件数量: {len(sorted_files)} 个Excel文件
        有效文件: {len([f for f in sorted_files if 'Statistics' in pd.ExcelFile(os.path.join(folder_path, f)).sheet_names])}
        总循环数: {len(final_df)}
        数据时间跨度: {final_df['Global_Cycle'].min()} - {final_df['Global_Cycle'].max()} 循环

        关键指标:
        - 初始容量: {initial_capacity:.3f} Ah
        - 最终容量: {final_capacity:.3f} Ah
        - 容量衰减: {capacity_fade:.1f}%
        - 平均SoH: {final_df['SoH'].mean():.2%}
        - 平均内阻: {final_df['Resistance(Ohm)'].mean():.4f} Ohm

        物理量完整性:
        - CCCT数据: {len(final_df[final_df['CCCT(s)'] > 0])}/{len(final_df)} ({len(final_df[final_df['CCCT(s)'] > 0]) / len(final_df) * 100:.1f}%)
        - CVCT数据: {len(final_df[final_df['CVCT(s)'] > 0])}/{len(final_df)} ({len(final_df[final_df['CVCT(s)'] > 0]) / len(final_df) * 100:.1f}%)

        生成文件: {output_name}
        {'=' * 60}
        """
        print(report)

        # 保存报告
        with open(f"{battery_name}_Dataset_Report.txt", "w", encoding='utf-8') as f:
            f.write(report)

        return output_name
    else:
        print(f"   ⚠️ 未提取到任何有效数据")
        return None


def main():
    root_dir = r"D:\study\battery\conference"

    print("=" * 70)
    print("🔋 电池物理量提取系统 - 最终版")
    print("=" * 70)

    processed_count = 0
    all_datasets = []

    # 遍历所有CS2开头的文件夹
    for item in os.listdir(root_dir):
        full_path = os.path.join(root_dir, item)
        if os.path.isdir(full_path) and item.startswith("CS2"):
            result = process_battery_physics(full_path)
            if result:
                processed_count += 1
                all_datasets.append(item)

    print(f"\n🏁 处理完成！")
    print(f"   共处理 {processed_count} 个电池数据集:")
    for dataset in all_datasets:
        print(f"   - {dataset}")

    print(f"""
    📋 生成的数据集包含以下物理量:
    1. Global_Cycle - 全局循环序号
    2. Capacity(Ah) - 实际放电容量
    3. SoH - 健康状态（基于1.1Ah标称容量）
    4. Resistance(Ohm) - 内阻
    5. CCCT(s) - 恒流充电时间
    6. CVCT(s) - 恒压充电时间
    7. Total_Charge_Time(s) - 总充电时间
    8. Discharge_Time(s) - 放电时间
    9. Current(A) - 电流
    10. Voltage(V) - 电压
    11. Charge_Capacity(Ah) - 充电容量
    12. Charge_Energy(Wh) - 充电能量
    13. Discharge_Energy(Wh) - 放电能量
    14. Test_Time(s) - 测试时间
    15. Date_Time - 测试时间戳
    16. Source_File - 源文件名
    17. Raw_Capacity(Ah) - 原始容量值

    📁 生成的文件:
    - [电池名].csv - 最终数据集
    - [电池名]_Dataset_Report.txt - 数据报告
    """)


if __name__ == "__main__":
    main()