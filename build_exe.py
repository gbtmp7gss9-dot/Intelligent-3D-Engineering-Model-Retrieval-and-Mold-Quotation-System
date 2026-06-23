"""
PyInstaller 打包脚本 - 将模具报价检索系统打包为独立可执行文件
使用方法: python build_exe.py
"""
import PyInstaller.__main__
import os
import sys

# 项目根目录
ROOT = os.path.dirname(os.path.abspath(__file__))

# 数据文件映射: (源路径, 目标目录名)
datas = [
    (os.path.join(ROOT, 'templates'), 'templates'),
    (os.path.join(ROOT, 'static'), 'static'),
    (os.path.join(ROOT, '汇总表'), '汇总表'),
    (os.path.join(ROOT, 'users.xlsx'), '.'),
]

# 构建 --add-data 参数 (Windows 用 ; 分隔)
add_data_args = []
for src, dst in datas:
    if os.path.exists(src):
        add_data_args.append('--add-data')
        add_data_args.append(f'{src}{os.pathsep}{dst}')
    else:
        print(f"⚠ 警告: 资源目录不存在: {src}")

# 隐藏导入（防止 PyInstaller 漏掉依赖）
hidden_imports = [
    'pandas',
    'openpyxl',
    'sqlite3',
    'flask',
    'werkzeug',
    'jinja2',
    'markupsafe',
    'xml.etree.ElementTree',
    'zipfile',
]

for mod in hidden_imports:
    add_data_args.append('--hidden-import')
    add_data_args.append(mod)

# PyInstaller 主入口
args = [
    os.path.join(ROOT, 'quotation_app.py'),
    '--name=模具报价检索系统',
    '--onefile',                    # 打包为单个 exe
    '--console',                    # 显示控制台（方便查看日志）
    '--clean',                      # 清理临时文件
    '--noconfirm',                  # 不确认覆盖
] + add_data_args

print("=" * 55)
print("  开始打包 模具报价检索系统")
print("=" * 55)
print(f"  入口: quotation_app.py")
print(f"  输出: dist/模具报价检索系统.exe")
print()

PyInstaller.__main__.run(args)

print()
print("=" * 55)
print("  打包完成！")
print(f"  可执行文件: {os.path.join(ROOT, 'dist', '模具报价检索系统.exe')}")
print("=" * 55)
