import os
import pandas as pd # type: ignore
import shutil
from pathlib import Path
from datetime import datetime
import sys

# ======== 配置参数 ========
# ⭐修改：使用动态路径获取方法
def get_script_dir():
    """获取脚本所在目录（兼容打包前后）"""
    if getattr(sys, 'frozen', False):
        # 打包后环境：返回可执行文件所在目录[6](@ref)
        return os.path.dirname(sys.executable)
    else:
        # 开发环境：返回脚本所在目录[6](@ref)
        return os.path.dirname(os.path.abspath(__file__))

# ⭐修改：使用动态获取的基础目录
BASE_DIR = get_script_dir()
EXCEL_PATH = os.path.join(BASE_DIR, "config.xlsx")        # Excel 配置表路径
SOURCE_DIR = os.path.join(BASE_DIR, "source_files")       # 待重命名文件所在目录
TARGET_DIR = os.path.join(BASE_DIR, "renamed_files")      # 重命名后文件的目标目录
BACKUP_DIR = os.path.join(BASE_DIR, "backup_original")    # 备份目录
LOG_FILE_PATH = BASE_DIR                                  # 日志文件目录
LOG_FILE = "rename_log.txt"                               # 日志文件名
dynamic_path = os.path.join(LOG_FILE_PATH, LOG_FILE)

# ======== 核心逻辑 ========
def batch_rename():
    """
    读取Excel配置并批量重命名文件
    支持一对多映射：一个原文件可对应多个新文件名
    """
    print("**********文件批量重命名程序 code by fu tianyi**********\n")
    # ⭐新增：在日志中添加路径信息（便于调试）
    with open(dynamic_path, 'w', encoding='utf-8') as f:
        f.write("**********文件批量重命名程序 code by fu tianyi**********\n")
        f.write(f"程序运行路径信息:\n")
        f.write(f"BASE_DIR: {BASE_DIR}\n")
        f.write(f"EXCEL_PATH: {EXCEL_PATH}\n")
        f.write(f"SOURCE_DIR: {SOURCE_DIR}\n")
        f.write(f"运行模式: {'打包后' if getattr(sys, 'frozen', False) else '开发环境'}\n")
        f.write("="*60 + "\n\n")
    
    # 获取程序开始时间
    start_time = datetime.now()
    start_time_str = start_time.strftime("%Y-%m-%d %H:%M:%S")
    
    # 在日志中添加时间戳
    with open(dynamic_path, 'a', encoding='utf-8') as f:
        f.write("**********操作日志**********\n")
        f.write(f"开始时间: {start_time_str}\n")
        f.write("="*60 + "\n")
        f.write(f"源目录: {SOURCE_DIR}\n")
        f.write(f"目标目录: {TARGET_DIR}\n")
        f.write(f"备份目录: {BACKUP_DIR}\n")
        f.write(f"Excel配置: {EXCEL_PATH}\n")
        f.write("="*60 + "\n\n")
    
    # 读取Excel配置表
    try:
        # 读取Excel，可能有多行相同的原文件名
        df = pd.read_excel(EXCEL_PATH)
        print(f"✅ 成功读取配置表: {EXCEL_PATH}")
        successlog = f"✅ 成功读取配置表: {EXCEL_PATH}\n"
        with open(dynamic_path, 'a', encoding='utf-8') as f:
            f.write(successlog)
    except Exception as e:
        print(f"❌ 读取Excel失败: {e}")
        failedlog = f"❌ 读取Excel失败: {e}\n"
        with open(dynamic_path, 'a', encoding='utf-8') as f:
            f.write(failedlog)
        return

    # 创建目标目录和备份目录
    Path(TARGET_DIR).mkdir(parents=True, exist_ok=True)
    Path(BACKUP_DIR).mkdir(parents=True, exist_ok=True)
    
    # 获取所有唯一的原文件，用于备份（每个原文件只备份一次）
    unique_source_files = df['原文件名'].str.strip().unique()
    
    # 先备份所有需要的原文件（只备份一次）
    backup_errors = []  # 记录备份错误
    for old_name in unique_source_files:
        old_path = os.path.join(SOURCE_DIR, old_name)
        if os.path.exists(old_path):
            backup_path = os.path.join(BACKUP_DIR, old_name)
            try:
                shutil.copy2(old_path, backup_path)
                print(f"📦 已备份: {old_name}")
                backuplog = f"📦 已备份: {old_name}\n"
                with open(dynamic_path, 'a', encoding='utf-8') as f:
                    f.write(backuplog)
            except Exception as e:
                error_msg = f"❌ 备份失败 {old_name}: {e}"
                print(error_msg)
                backup_errors.append(error_msg)
                with open(dynamic_path, 'a', encoding='utf-8') as f:
                    f.write(error_msg + "\n")
        else:
            error_msg = f"⚠️  原文件不存在: {old_path}"
            print(error_msg)
            backup_errors.append(error_msg)
            with open(dynamic_path, 'a', encoding='utf-8') as f:
                f.write(error_msg + "\n")
    
    success_count = 0
    total_operations = len(df)
    copy_errors = []  # 记录复制错误
    
    # 遍历Excel每一行配置
    for idx, row in df.iterrows():
        old_name = str(row['原文件名']).strip()
        new_name = str(row['新文件名']).strip()
        
        old_path = os.path.join(SOURCE_DIR, old_name)
        new_path = os.path.join(TARGET_DIR, new_name)

        # 检查源文件是否存在
        if not os.path.exists(old_path):
            error_msg = f"⚠️  文件不存在: {old_path} → 跳过"
            print(error_msg)
            copy_errors.append(error_msg)
            with open(dynamic_path, 'a', encoding='utf-8') as f:
                f.write(error_msg + "\n")
            continue

        # 执行复制和重命名（实现一对多）
        try:
            # 使用copy2复制文件到目标位置并重命名（保留元数据）
            shutil.copy2(old_path, new_path)
            # 获取每个文件操作的时间
            file_op_time = datetime.now().strftime("%H:%M:%S")
            success_msg = f"🔄 [{file_op_time}] 创建副本成功: {old_name} → {new_name}"
            print(success_msg)
            with open(dynamic_path, 'a', encoding='utf-8') as f:
                f.write(success_msg + "\n")
            success_count += 1
        except Exception as e:
            # 获取错误发生时间
            error_time = datetime.now().strftime("%H:%M:%S")
            error_msg = f"❌ [{error_time}] 创建副本失败 {old_name} → {new_name}: {e}"
            print(error_msg)
            copy_errors.append(error_msg)
            with open(dynamic_path, 'a', encoding='utf-8') as f:
                f.write(error_msg + "\n")

    # 计算程序运行时间
    end_time = datetime.now()
    end_time_str = end_time.strftime("%Y-%m-%d %H:%M:%S")
    duration = end_time - start_time
    duration_seconds = duration.total_seconds()
    
    # 输出结果
    print(f"\n🎉 操作完成！成功创建 {success_count}/{total_operations} 个文件副本")
    completelog = f"\n🎉 操作完成！成功创建 {success_count}/{total_operations} 个文件副本\n"
    with open(dynamic_path, 'a', encoding='utf-8') as f:
        f.write(completelog)
    
    print(f"📁 原文件备份至: {BACKUP_DIR}")
    print(f"📁 重命名后文件移至: {TARGET_DIR}")
    completelog2 = f"📁 原文件备份至: {BACKUP_DIR}\n📁 重命名后文件移至: {TARGET_DIR}\n"
    with open(dynamic_path, 'a', encoding='utf-8') as f:
        f.write(completelog2)
    
    # 添加时间统计信息
    time_summary = f"\n⏰ 时间统计:\n"
    time_summary += f"开始时间: {start_time_str}\n"
    time_summary += f"结束时间: {end_time_str}\n"
    time_summary += f"总耗时: {duration_seconds:.2f} 秒\n"
    print(time_summary)
    with open(dynamic_path, 'a', encoding='utf-8') as f:
        f.write(time_summary)
    
    # 输出错误摘要
    if backup_errors or copy_errors:
        print("\n❌ 错误摘要:")
        with open(dynamic_path, 'a', encoding='utf-8') as f:
            f.write("\n❌ 错误摘要:\n")
        
        if backup_errors:
            print(f"备份错误 ({len(backup_errors)}):")
            with open(dynamic_path, 'a', encoding='utf-8') as f:
                f.write(f"备份错误 ({len(backup_errors)}):\n")
            for error in backup_errors:
                print(f"  - {error}")
                with open(dynamic_path, 'a', encoding='utf-8') as f:
                    f.write(f"  - {error}\n")
        
        if copy_errors:
            print(f"复制错误 ({len(copy_errors)}):")
            with open(dynamic_path, 'a', encoding='utf-8') as f:
                f.write(f"复制错误 ({len(copy_errors)}):\n")
            for error in copy_errors:
                print(f"  - {error}")
                with open(dynamic_path, 'a', encoding='utf-8') as f:
                    f.write(f"  - {error}\n")
        
        print("\n💡 建议检查:")
        print("1. Excel中的文件名是否与实际文件名完全匹配（包括大小写和扩展名）")
        print("2. 源目录路径是否正确")
        print("3. 文件是否存在于源目录中")
        print("4. 是否有足够的权限访问这些文件")
        
        with open(dynamic_path, 'a', encoding='utf-8') as f:
            f.write("\n💡 建议检查:\n")
            f.write("1. Excel中的文件名是否与实际文件名完全匹配（包括大小写和扩展名）\n")
            f.write("2. 源目录路径是否正确\n")
            f.write("3. 文件是否存在于源目录中\n")
            f.write("4. 是否有足够的权限访问这些文件\n")

if __name__ == "__main__":
    batch_rename()
    os.system("pause") # 会显示中文“请按任意键继续. . .”