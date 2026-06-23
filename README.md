# 模具报价检索系统演示包 4099

这是脱敏演示包。包内 Excel、账号和图片均为示例数据，不包含原始内部报价记录或原始图片。

## 启动

双击 `启动演示系统_4099.bat`，或在当前目录执行：

```bat
.venv\Scripts\activate.bat
python quotation_app.py
```

访问地址：`http://127.0.0.1:4099`

演示账号：

| 用户名 | 密码 |
| --- | --- |
| demo | demo123 |
| admin | admin123 |
| 123 | 123 |

## 演示数据

- `汇总表/2026年研发模具报价汇总表.xlsx`：180 条虚构报价记录。
- `DATA/demo_mold_images/`：按模具号命名的示例 PNG 图片，用于详情页和检索结果图片预览。
- `users.xlsx`：演示登录账号。

可用于演示的搜索词：`JY6001-B`、`样机电子`、`热流道`、`量产模`；详情直达可用 `YF-DEMO0001`。

## 功能覆盖

- 登录/退出
- 常规关键词检索
- 动态筛选
- 检索结果卡片和图片预览
- 详情页直达：`/detail?project_no=YF-DEMO0001`
- 数据总览：`/table`
- 筛选结果导出 Excel
- 上传替换 Excel 数据源
- 自动报价页面的模型/DFM上传入口和占位分析流程

## 开发说明

项目入口：`quotation_app.py`

关键路径：

- 默认读取：`汇总表/2026年研发模具报价汇总表.xlsx`
- 默认工作表：`2026报价信息表`
- 数据库运行时生成：`quotation.db`
- 图片匹配目录：`DATA`
- Flask 模板：`templates`
- 端口：`4099`

依赖安装：

```bat
python -m pip install -r requirements.txt
```

打包为 exe：

```bat
python build_exe.py
```

或双击 `打包EXE.bat`。打包产物会输出到 `dist/`。

## 替换演示数据

如需使用新的演示 Excel，保持工作表名 `2026报价信息表`，第一行作为表头。字段可增删，程序会自动读取列并入库。若需要图片预览，请将图片放到 `DATA` 子目录中，并让文件名或父目录包含对应 `模具号`，例如：

```text
DATA/demo_mold_images/JY6001-B/JY6001-B_part_view.png
```
