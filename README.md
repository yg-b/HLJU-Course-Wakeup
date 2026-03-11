### 前言
基于[Arthals的北京大学医学部课表转 Wakeup 课程表导入](https://arthals.ink/blog/bjmu-schedule-to-wakeup)
修改的适合黑龙江大学的版本。  

### 使用方法  
1. 登录黑龙江大学教学管理与服务平台，然后选择我的课表-导出。
2. 将 change.py 移动到与课表文件同一目录下，然后运行即可。  

### 注意事项
* 本脚本除了内置库外，需要安装`openpyxl`库来读写`xlsx`文件，如果你在运行过程中报错没有此库，可以在终端 / Windows Terminal 中使用`pip3 install openpyxl`来安装。
* 关于如何将 csv 文件导入到 Wakeup 课程表中，可以参见 Wakeup 课程表的[官方教程](https://www.wakeup.fun/doc/import_from_csv.html)
* **课表转换可能遗漏，请仔细核对课表。**