# -*- encoding:utf-8 -*-
#@Time		:	2022/08/30 02:01:39
#@File		:	converter.py
#@Author	:	Arthals
#@Contact	:	zhuozhiyongde@126.com
#@Software	:	Visual Studio Code

#Modified by:   yg
#Description:   modified version of the original converter to support Heilongjiang University grid-style Excel layouts.

from openpyxl import load_workbook
import re


wb = load_workbook('学生课表.xlsx')
ws = wb['sheet1']

START=0
END=2
maxRow = ws.max_row
maxCol = ws.max_column


def safe_str(strin):
    if strin is None:
        return ""
    return str(strin)


def extractName(strin):
    return strin.split("【")[0]


def extractSE(strin,char,n,SE):
    pos = -1
    for i in range(n):
        pos = strin.find(char,pos + 1)
        if pos == -1:
            return ""
    start_pos =pos + 3 +SE
    end_pos = start_pos + 1
    len_pos = strin[start_pos+1:start_pos + 2]
    if len_pos.isdigit():
        end_pos = end_pos + 1
    return strin[start_pos:end_pos]


def extractWeek(strin):
    try:
        strin = strin.split("[")[2].split("]")[0]
        weeks = re.sub(r"[周]", "", strin)
        weeks = re.sub(r",", r"、", weeks)
    except:
        weeks = ""
    return weeks


def extractLocation(strin):
    try:
        strin = strin.split("[")[3].split("]")[0]
        location = re.sub(r"[-]", "", strin)
    except:
        location = ""
    return location


def extractTeacher(strin):
    try:
        teacher = strin.split("[")[1].split("]")[0]
    except:
        teacher = ""
    return teacher


def extractDay(strin):
    dayDic = {
        "星期一": 1,
        "星期二": 2,
        "星期三": 3,
        "星期四": 4,
        "星期五": 5,
        "星期六": 6,
        "星期日": 7
    }
    return dayDic[strin]


courseList = []
for row in range(4, maxRow + 1):
    for col in range(2, maxCol):
        courseName = extractName(safe_str(ws.cell(row=row, column=col).value))
        courseStart = extractSE(safe_str(ws.cell(row=row, column=col).value),"]",3,START)
        courseEnd = extractSE(safe_str(ws.cell(row=row, column=col).value),"]",3,END)
        courseWeek = extractWeek(safe_str(ws.cell(row=row, column=col).value))
        courseDay = extractDay(ws.cell(row=3, column=col).value)
        courseLocation = extractLocation(safe_str(ws.cell(row=row, column=col).value))
        courseTeacher = extractTeacher(safe_str(ws.cell(row=row, column=col).value))
        if courseStart != "":
            courseStart = int(courseStart)
            courseEnd = int(courseEnd)
        else:
            courseStart = 0
            courseEnd = 0
        courseList.append([
            courseName, courseDay, courseStart, courseEnd, courseTeacher,
            courseLocation, courseWeek
        ])
        for course in courseList:
            if course[4] == "":
                courseList.remove(course)


wb.close()
output = open("mySchedule.csv", "w+")
output.write("课程名称,星期,开始节数,结束节数,老师,地点,周数\n")
for course in courseList:
    for info in range(len(course)):
        course[info] = f'"{course[info]}"'
    output.write(",".join('%s' % id for id in (course)) + "\n")
output.close()