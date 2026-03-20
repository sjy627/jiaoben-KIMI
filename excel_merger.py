# -*- coding: utf-8 -*-
"""
批量Excel/CSV文件自动合并工具
功能：自动扫描、读取、合并、去重、可视化、导出
作者：AI Assistant
日期：2026-03-20
"""

import os
import sys
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib
from datetime import datetime
from pathlib import Path
import warnings

# 设置matplotlib中文显示
matplotlib.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'Arial Unicode MS', 'DejaVu Sans']
matplotlib.rcParams['axes.unicode_minus'] = False

# 忽略警告
warnings.filterwarnings('ignore')


class ExcelMerger:
    """Excel/CSV文件批量合并器"""
    
    def __init__(self, folder_path, output_path=None):
        """
        初始化合并器
        
        参数:
            folder_path: 源文件夹路径
            output_path: 输出文件路径（可选，默认为merged_output.xlsx）
        """
        self.folder_path = Path(folder_path)
        self.output_path = output_path or self.folder_path / "merged_output.xlsx"
        self.chart_path = self.folder_path / "merge_statistics.png"
        self.log_path = self.folder_path / "merge_log.txt"
        
        # 存储数据
        self.files_info = []  # 文件信息列表
        self.all_columns = set()  # 所有列名集合
        self.merged_df = None  # 合并后的数据框
        self.stats = {
            'total_files': 0,
            'success_files': 0,
            'failed_files': 0,
            'skipped_files': 0,
            'total_rows_before': 0,
            'total_rows_after': 0,
            'duplicates_removed': 0
        }
        self.logs = []  # 日志记录
        
    def log(self, message, level="INFO"):
        """记录日志"""
        timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        log_entry = f"[{timestamp}] [{level}] {message}"
        self.logs.append(log_entry)
        print(log_entry)
        
    def scan_files(self):
        """
        模块1：文件扫描
        扫描指定文件夹下的所有Excel和CSV文件
        """
        self.log("=" * 60)
        self.log("开始扫描文件...")
        self.log("=" * 60)
        
        if not self.folder_path.exists():
            self.log(f"错误：文件夹不存在 {self.folder_path}", "ERROR")
            return False
            
        # 支持的文件扩展名
        extensions = ['.xlsx', '.xls', '.csv']
        
        # 扫描文件
        files = []
        for ext in extensions:
            files.extend(self.folder_path.glob(f"*{ext}"))
        
        # 排除输出文件本身
        files = [f for f in files if f.name != "merged_output.xlsx"]
        
        self.stats['total_files'] = len(files)
        self.log(f"发现 {len(files)} 个待处理文件")
        
        for file_path in files:
            self.files_info.append({
                'path': file_path,
                'name': file_path.name,
                'extension': file_path.suffix.lower(),
                'size': file_path.stat().st_size,
                'status': 'pending'
            })
            
        return len(files) > 0
        
    def read_file(self, file_info):
        """
        模块2：读取单个文件
        自动识别表头，处理不同格式
        
        参数:
            file_info: 文件信息字典
        返回:
            DataFrame或None
        """
        file_path = file_info['path']
        ext = file_info['extension']
        
        try:
            # 根据扩展名选择读取方式
            if ext == '.csv':
                # 尝试不同编码
                encodings = ['utf-8', 'gbk', 'gb2312', 'utf-8-sig']
                for encoding in encodings:
                    try:
                        df = pd.read_csv(file_path, encoding=encoding)
                        break
                    except UnicodeDecodeError:
                        continue
                else:
                    raise ValueError("无法识别文件编码")
            else:
                # Excel文件
                df = pd.read_excel(file_path)
            
            # 检查是否为空
            if df.empty:
                self.log(f"跳过空文件: {file_info['name']}", "WARNING")
                file_info['status'] = 'skipped_empty'
                self.stats['skipped_files'] += 1
                return None
            
            # 记录原始列名
            file_info['original_columns'] = list(df.columns)
            file_info['rows'] = len(df)
            
            # 更新全局列名集合
            self.all_columns.update(df.columns)
            
            file_info['status'] = 'success'
            self.stats['success_files'] += 1
            self.stats['total_rows_before'] += len(df)
            
            self.log(f"成功读取: {file_info['name']} ({len(df)} 行, {len(df.columns)} 列)")
            return df
            
        except Exception as e:
            self.log(f"读取失败: {file_info['name']} - {str(e)}", "ERROR")
            file_info['status'] = 'failed'
            file_info['error'] = str(e)
            self.stats['failed_files'] += 1
            return None
            
    def normalize_columns(self, df, file_info):
        """
        统一列名格式
        去除空格、统一大小写、处理特殊字符
        """
        # 创建列名映射
        column_mapping = {}
        for col in df.columns:
            # 标准化列名：去除首尾空格，统一为小写，替换特殊字符
            normalized = str(col).strip().lower()
            normalized = normalized.replace(' ', '_')
            normalized = normalized.replace('-', '_')
            normalized = ''.join(c for c in normalized if c.isalnum() or c == '_')
            column_mapping[col] = normalized if normalized else f"column_{list(df.columns).index(col)}"
        
        df = df.rename(columns=column_mapping)
        file_info['normalized_columns'] = list(df.columns)
        return df
        
    def align_columns(self, df):
        """
        对齐所有数据框的列
        确保所有数据框具有相同的列结构
        """
        # 确保所有列都存在
        for col in self.all_columns:
            if col not in df.columns:
                df[col] = None
        
        # 按统一顺序排列列
        df = df[list(self.all_columns)]
        return df
        
    def merge_files(self):
        """
        模块3：合并文件
        批量合并所有成功读取的文件，自动去重
        """
        self.log("\n" + "=" * 60)
        self.log("开始合并数据...")
        self.log("=" * 60)
        
        dataframes = []
        
        for file_info in self.files_info:
            if file_info['status'] != 'pending':
                continue
                
            df = self.read_file(file_info)
            if df is not None:
                # 标准化列名
                df = self.normalize_columns(df, file_info)
                dataframes.append((file_info['name'], df))
        
        if not dataframes:
            self.log("没有成功读取的文件可供合并", "ERROR")
            return False
        
        # 收集所有标准化后的列名
        self.all_columns = set()
        for _, df in dataframes:
            self.all_columns.update(df.columns)
        
        self.log(f"统一后的列名: {list(self.all_columns)}")
        
        # 对齐所有数据框的列
        aligned_dfs = []
        for name, df in dataframes:
            df_aligned = self.align_columns(df.copy())
            df_aligned['_source_file'] = name  # 添加来源标记
            aligned_dfs.append(df_aligned)
        
        # 合并所有数据
        self.log("正在合并数据...")
        self.merged_df = pd.concat(aligned_dfs, ignore_index=True)
        
        self.log(f"合并前总行数: {len(self.merged_df)}")
        
        # 自动去重（排除_source_file列）
        cols_for_dedup = [col for col in self.merged_df.columns if col != '_source_file']
        before_dedup = len(self.merged_df)
        self.merged_df = self.merged_df.drop_duplicates(subset=cols_for_dedup, keep='first')
        after_dedup = len(self.merged_df)
        
        self.stats['duplicates_removed'] = before_dedup - after_dedup
        self.stats['total_rows_after'] = after_dedup
        
        self.log(f"去重后总行数: {len(self.merged_df)}")
        self.log(f"去除重复行数: {self.stats['duplicates_removed']}")
        
        return True
        
    def create_visualizations(self):
        """
        模块4：可视化
        生成合并统计图表
        """
        self.log("\n" + "=" * 60)
        self.log("生成统计图表...")
        self.log("=" * 60)
        
        # 创建2x2的子图
        fig, axes = plt.subplots(2, 2, figsize=(14, 10))
        fig.suptitle('Excel文件合并统计报告', fontsize=16, fontweight='bold')
        
        # 图1：文件处理状态饼图
        ax1 = axes[0, 0]
        status_data = {
            '成功': self.stats['success_files'],
            '失败': self.stats['failed_files'],
            '跳过': self.stats['skipped_files']
        }
        colors = ['#2ecc71', '#e74c3c', '#f39c12']
        wedges, texts, autotexts = ax1.pie(
            status_data.values(), 
            labels=status_data.keys(), 
            autopct='%1.1f%%',
            colors=colors,
            startangle=90
        )
        ax1.set_title('文件处理状态分布', fontsize=12, fontweight='bold')
        
        # 图2：各文件数据量对比柱状图
        ax2 = axes[0, 1]
        success_files = [f for f in self.files_info if f['status'] == 'success']
        if success_files:
            file_names = [f['name'][:15] + '...' if len(f['name']) > 15 else f['name'] 
                         for f in success_files]
            file_rows = [f['rows'] for f in success_files]
            
            bars = ax2.barh(file_names, file_rows, color='#3498db')
            ax2.set_xlabel('数据行数', fontsize=10)
            ax2.set_title('各文件数据量对比', fontsize=12, fontweight='bold')
            ax2.grid(axis='x', alpha=0.3)
            
            # 在柱状图上添加数值
            for bar, value in zip(bars, file_rows):
                ax2.text(value + max(file_rows)*0.01, bar.get_y() + bar.get_height()/2, 
                        str(value), va='center', fontsize=8)
        
        # 图3：合并前后数据量对比
        ax3 = axes[1, 0]
        categories = ['合并前', '去重后']
        values = [self.stats['total_rows_before'], self.stats['total_rows_after']]
        bars = ax3.bar(categories, values, color=['#9b59b6', '#1abc9c'], width=0.5)
        ax3.set_ylabel('行数', fontsize=10)
        ax3.set_title('合并前后数据量对比', fontsize=12, fontweight='bold')
        ax3.grid(axis='y', alpha=0.3)
        
        # 在柱状图上添加数值
        for bar, value in zip(bars, values):
            height = bar.get_height()
            ax3.text(bar.get_x() + bar.get_width()/2., height,
                    f'{int(value)}',
                    ha='center', va='bottom', fontsize=10, fontweight='bold')
        
        # 图4：统计摘要文本
        ax4 = axes[1, 1]
        ax4.axis('off')
        
        summary_text = f"""
合并统计摘要

━━━━━━━━━━━━━━━━━━━━━━━━━━━
📁 总文件数:     {self.stats['total_files']} 个
✅ 成功读取:     {self.stats['success_files']} 个
❌ 读取失败:     {self.stats['failed_files']} 个
⏭️  跳过空文件: {self.stats['skipped_files']} 个

📊 数据处理
━━━━━━━━━━━━━━━━━━━━━━━━━━━
合并前行数:     {self.stats['total_rows_before']:,} 行
去重后行数:     {self.stats['total_rows_after']:,} 行
去除重复:       {self.stats['duplicates_removed']:,} 行

📈 效率
━━━━━━━━━━━━━━━━━━━━━━━━━━━
去重率:         {self.stats['total_rows_before'] and 
                  (self.stats['duplicates_removed']/self.stats['total_rows_before']*100):.1f}%
成功率:         {self.stats['total_files'] and 
                  (self.stats['success_files']/self.stats['total_files']*100):.1f}%
        """
        
        ax4.text(0.1, 0.5, summary_text, transform=ax4.transAxes,
                fontsize=10, verticalalignment='center',
                fontfamily='monospace',
                bbox=dict(boxstyle='round', facecolor='wheat', alpha=0.5))
        
        plt.tight_layout()
        
        # 保存图表
        plt.savefig(self.chart_path, dpi=150, bbox_inches='tight', 
                   facecolor='white', edgecolor='none')
        self.log(f"图表已保存: {self.chart_path}")
        
        plt.close()
        
    def export_results(self):
        """
        模块5：导出结果
        保存合并后的Excel文件和日志
        """
        self.log("\n" + "=" * 60)
        self.log("导出结果...")
        self.log("=" * 60)
        
        # 导出合并后的Excel
        if self.merged_df is not None and not self.merged_df.empty:
            # 移除辅助列
            export_df = self.merged_df.drop(columns=['_source_file'], errors='ignore')
            
            # 保存为Excel
            export_df.to_excel(self.output_path, index=False, engine='openpyxl')
            self.log(f"合并文件已保存: {self.output_path}")
            self.log(f"总数据量: {len(export_df)} 行 × {len(export_df.columns)} 列")
        else:
            self.log("警告：没有数据可导出", "WARNING")
        
        # 保存日志
        with open(self.log_path, 'w', encoding='utf-8') as f:
            f.write("Excel文件合并日志\n")
            f.write("=" * 60 + "\n")
            f.write(f"合并时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"源文件夹: {self.folder_path}\n")
            f.write(f"输出文件: {self.output_path}\n")
            f.write("=" * 60 + "\n\n")
            
            # 写入详细日志
            for log in self.logs:
                f.write(log + "\n")
            
            # 写入文件详情
            f.write("\n" + "=" * 60 + "\n")
            f.write("文件处理详情\n")
            f.write("=" * 60 + "\n")
            
            for file_info in self.files_info:
                f.write(f"\n文件: {file_info['name']}\n")
                f.write(f"  状态: {file_info['status']}\n")
                f.write(f"  大小: {file_info['size']:,} bytes\n")
                if 'rows' in file_info:
                    f.write(f"  行数: {file_info['rows']}\n")
                if 'original_columns' in file_info:
                    f.write(f"  列名: {file_info['original_columns']}\n")
                if 'error' in file_info:
                    f.write(f"  错误: {file_info['error']}\n")
        
        self.log(f"日志已保存: {self.log_path}")
        
    def run(self):
        """
        主运行流程
        """
        self.log("╔" + "=" * 58 + "╗")
        self.log("║" + " " * 15 + "Excel文件批量合并工具" + " " * 22 + "║")
        self.log("╚" + "=" * 58 + "╝")
        
        # 步骤1：扫描文件
        if not self.scan_files():
            self.log("扫描文件失败，程序退出", "ERROR")
            return False
        
        # 步骤2&3：读取并合并文件
        if not self.merge_files():
            self.log("合并文件失败，程序退出", "ERROR")
            return False
        
        # 步骤4：生成可视化
        try:
            self.create_visualizations()
        except Exception as e:
            self.log(f"生成图表时出错: {str(e)}", "WARNING")
        
        # 步骤5：导出结果
        self.export_results()
        
        # 输出最终摘要
        self.log("\n" + "=" * 60)
        self.log("合并完成！")
        self.log("=" * 60)
        self.log(f"✅ 成功处理: {self.stats['success_files']}/{self.stats['total_files']} 个文件")
        self.log(f"📊 最终数据: {self.stats['total_rows_after']:,} 行")
        self.log(f"🗑️  去重数量: {self.stats['duplicates_removed']:,} 行")
        self.log(f"📁 输出位置: {self.output_path}")
        self.log(f"📈 统计图表: {self.chart_path}")
        self.log(f"📝 详细日志: {self.log_path}")
        self.log("=" * 60)
        
        return True


def main():
    """
    主函数 - 命令行入口
    """
    print("=" * 60)
    print("Excel/CSV文件批量合并工具")
    print("=" * 60)
    print()
    
    # 获取文件夹路径
    if len(sys.argv) > 1:
        folder_path = sys.argv[1]
    else:
        # 交互式输入
        folder_path = input("请输入要合并的文件夹路径 (直接回车使用当前目录): ").strip()
        if not folder_path:
            folder_path = "."
    
    # 验证路径
    folder_path = os.path.abspath(folder_path)
    if not os.path.exists(folder_path):
        print(f"错误：路径不存在 - {folder_path}")
        input("按回车键退出...")
        return 1
    
    if not os.path.isdir(folder_path):
        print(f"错误：不是有效的文件夹 - {folder_path}")
        input("按回车键退出...")
        return 1
    
    print(f"目标文件夹: {folder_path}")
    print()
    
    # 运行合并
    merger = ExcelMerger(folder_path)
    success = merger.run()
    
    print()
    if success:
        print("✅ 合并任务完成！")
    else:
        print("❌ 合并任务失败！")
    
    input("\n按回车键退出...")
    return 0 if success else 1


if __name__ == "__main__":
    sys.exit(main())
