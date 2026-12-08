# 表格小助理 · Excel Studio 网页版

打开 Excel / CSV，在浏览器里完成清洗、筛选、排序、统计、透视、模板生成和报表导出。不需要安装任何软件，文件只在本机浏览器里解析，不会上传到服务器。

## 使用方式

直接打开在线地址即可：

```
https://wangdonghai786.github.io/manyi/tables-app/
```

代码仓库：<https://github.com/wangdonghai786/tables-assistant>

点「打开表格」选择 `.xlsx` / `.xls` / `.csv`，或把文件拖进首页的虚线框。

## 和桌面版的区别

- 浏览器不能直接改写你电脑上的原文件，所以「保存」会下载一份新的 Excel，用它覆盖原文件即可。
- 报表里的图表用单元格内的条形和占比呈现，不是 Excel 原生图表对象；PDF 通过浏览器打印生成。
- 其余常用能力按桌面版迁移，包括 9 套配色、14 张背景、45 套模板、数据清洗、计算统计、交叉透视、条件统计、计算列、列类型转换、批量编辑、查找替换、底部汇总、一键美化和报表导出。

## 本地运行

```bash
# 在项目目录
python -m http.server 8123
```

浏览器访问 `http://127.0.0.1:8123/`。

表格引擎是 `assets/vendor/xlsx.bundle.js`（xlsx-js-style 1.2.0），已经在仓库内，不依赖外网 CDN。

## 目录

```
index.html              入口
assets/css/app.css      界面样式
assets/js/data.js       9 套主题、45 套模板、使用指南、背景清单
assets/js/core.js       工作簿、导入、撤销、导出
assets/js/grid.js       表格视图、编辑、搜索、右键、行列操作
assets/js/tools.js      筛选、清洗、统计、透视、模板、报表
assets/js/main.js       首页、顶栏、侧栏、文件导入
assets/img/             图标与背景
assets/vendor/          表格引擎
```
