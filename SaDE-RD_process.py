import copy

import numpy as np
import random
import matplotlib.pyplot as plt
import math as mt

import openpyxl
from openpyxl import load_workbook  # 从Excel中读取镇街名称
from haversine import haversine

#计算当前个体与交叉后的距离，用相应维度的距离相加
def computeDistance(p1,p2,schoolNum):
    sum=0.0
    for i in range(schoolNum):
        sum=sum+(haversine(p1[i], p2[i]))**2
    sum=mt.pow(sum,0.5)
    return sum

def funcFitNoSolu(stuData, popul, populNum, stuNum, fitList, stdList,bestGroupNum):
    stuCount = len(stuData)
    schoolNum = len(popul[0])
    fit0=200000
    bestGroupNum.append(0)
    # bestGroupNum=fit0
    allocIndex0 = []
    for group in range(populNum):  # 100次
        # 距离矩阵，14行，=[14*[和小区1距离,和小区2距离,...]]
        distanceMatrix = [[0 for i in range(stuCount)] for j in range(schoolNum)]
        # 计算距离矩阵
        for i in range(schoolNum):
            for j in range(stuCount):
                # 先用第一个种群就好。计算两个坐标距离，默认单位是公里。
                distanceMatrix[i][j] = haversine(popul[group][i], stuData[j][1])
        temDisMatrix = copy.deepcopy(distanceMatrix)  # 要用函数深复制，不能直接创造别名
        # 遍历找最大值
        maxDis = distanceMatrix[0][0]
        for i in range(schoolNum):
            for j in range(stuCount):
                if distanceMatrix[i][j] > maxDis:
                    maxDis = distanceMatrix[i][j]

        # 【距离排序标记变量】disSortedIndex = [最小距离[学校序号,小区序号], ..., 最大距离[学校序号,小区序号]]
        disNum = schoolNum * stuCount
        disSortedIndex = [[0 for i in range(2)] for j in range(disNum)]  # 是排序好的距离矩阵
        for i in range(disNum):
            minX = int(np.argmin(temDisMatrix) / stuCount)  # 当前最小元素的学校序号/行号
            minY = np.argmin(temDisMatrix) % stuCount  # 当前最小元素的小区序号/列号
            disSortedIndex[i][0] = minX
            disSortedIndex[i][1] = minY
            # disSortedIndex[i][2]=temDisMatrix[minX][minY]
            temDisMatrix[minX][minY] = maxDis + 1  # 改成最大值
        # np.min(List)#求列表最小值
        # np.argmin(List)#求列表最小值下标

        # 这样是元组,不能修改元素
        # #allocIndex = np.zeros((14,60))
        # 不能像下面这么赋初值，会导致变成14个相同变量，值会一起变
        # tem=[]#每一行的60个 0 or 1
        # for j in range(stuCount):
        #     tem.append(0)
        # for i in range(schoolNum):
        #     allocIndex.append(tem)
        # 【标记变量】幼儿园i是否包含学校j的学生。14行60列。0：不包含。其它：包含且值为学生数量。
        # allocIndex[学校序号][小区序号]=小区分配到学校的人数
        allocIndex = [[0 for i in range(stuCount)] for j in range(schoolNum)]
        stuNumAtHome = copy.deepcopy(stuNum)  # 第i个小区的现有学生人数
        stuNumInSchool = [0 for i in range(schoolNum)]  # 第i个学校的现有学生人数
        # 遍历距离，将距离最小的小区分配给还有容量的学校,第一次让学校人数以平均数为界限
        # disSortedIndex=[学校序号,小区序号][[2, 31], [2, 39], [12, 59], [10, 49], [2, 26], [2, 30], [0, 58], [7, 8], [5, 25],
        for i in range(len(disSortedIndex)):
            if stuNumAtHome[disSortedIndex[i][1]] == 0:  # 小区没学生了
                pass
            elif stuNumInSchool[disSortedIndex[i][0]] == 360:  # 学校满人了
                pass
            elif (stuNumInSchool[disSortedIndex[i][0]] + stuNumAtHome[disSortedIndex[i][1]]) <= 360:
                allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]] = stuNumAtHome[disSortedIndex[i][1]]
                stuNumAtHome[disSortedIndex[i][1]] = 0  # 学生全分配给这个学校
                stuNumInSchool[disSortedIndex[i][0]] += allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]]
            else:
                allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]] = 360 - stuNumInSchool[disSortedIndex[i][0]]
                stuNumAtHome[disSortedIndex[i][1]] -= allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]]
                stuNumInSchool[disSortedIndex[i][0]] = 360  # 学校没办法全分配，满了
        fitValue = 0
        for i in range(schoolNum):
            for j in range(stuCount):
                if allocIndex[i][j] != 0:
                    fitValue += allocIndex[i][j] * distanceMatrix[i][j]
        if fitValue<fit0:
            bestGroupNum[-1]=group
            fit0=fitValue
        fitList.append(fitValue)
        stdList.append(np.std(stuNumInSchool))


# def funcFitSinglePoint(stuData, popul, populNum, stuNum, fitList, stdList):不需要，会导致数据不全
# 适应度函数,计算总学生上学距离
# 目标：总上学距离和学校人数的标准差尽量小
def funcFitWithSolu(stuData, popul, populNum, stuNum, fitList, stdList, pathsl, sheetName, t):
    stuCount = len(stuData)
    schoolNum = len(popul[0])
    minfit = 0
    # allocIndexBest = []
    stuNumInSchoolBest = []
    for group in range(populNum):  # 100次
        # 距离矩阵，14行，=[14*[和小区1距离,和小区2距离,...]]
        distanceMatrix = [[0 for i in range(stuCount)] for j in range(schoolNum)]
        # 计算距离矩阵
        for i in range(schoolNum):
            for j in range(stuCount):
                # 先用第一个种群就好。计算两个坐标距离，默认单位是公里。
                distanceMatrix[i][j] = haversine(popul[group][i], stuData[j][1])
        temDisMatrix = copy.deepcopy(distanceMatrix)  # 要用函数深复制，不能直接创造别名
        # 遍历找最大值
        maxDis = distanceMatrix[0][0]
        for i in range(schoolNum):
            for j in range(stuCount):
                if distanceMatrix[i][j] > maxDis:
                    maxDis = distanceMatrix[i][j]

        # 【距离排序标记变量】disSortedIndex = [最小距离[学校序号,小区序号], ..., 最大距离[学校序号,小区序号]]
        disNum = schoolNum * stuCount
        disSortedIndex = [[0 for i in range(2)] for j in range(disNum)]
        for i in range(disNum):
            minX = int(np.argmin(temDisMatrix) / stuCount)  # 当前最小元素的学校序号/行号
            minY = np.argmin(temDisMatrix) % stuCount  # 当前最小元素的小区序号/列号
            disSortedIndex[i][0] = minX
            disSortedIndex[i][1] = minY
            # disSortedIndex[i][2]=temDisMatrix[minX][minY]
            temDisMatrix[minX][minY] = maxDis + 1  # 改成最大值
        # np.min(List)#求列表最小值
        # np.argmin(List)#求列表最小值下标

        # 这样是元组,不能修改元素
        # #allocIndex = np.zeros((14,60))
        # 不能像下面这么赋初值，会导致变成14个相同变量，值会一起变
        # tem=[]#每一行的60个 0 or 1
        # for j in range(stuCount):
        #     tem.append(0)
        # for i in range(schoolNum):
        #     allocIndex.append(tem)
        # 【标记变量】幼儿园i是否包含学校j的学生。14行60列。0：不包含。其它：包含且值为学生数量。
        # allocIndex[学校序号][小区序号]=小区分配到学校的人数
        allocIndex = [[0 for i in range(stuCount)] for j in range(schoolNum)]
        stuNumAtHome = copy.deepcopy(stuNum)  # 第i个小区的现有学生人数
        stuNumInSchool = [0 for i in range(schoolNum)]  # 第i个学校的现有学生人数
        # 遍历距离，将距离最小的小区分配给还有容量的学校,第一次让学校人数以平均数为界限
        # disSortedIndex=[学校序号,小区序号][[2, 31], [2, 39], [12, 59], [10, 49], [2, 26], [2, 30], [0, 58], [7, 8], [5, 25],
        for i in range(len(disSortedIndex)):
            if stuNumAtHome[disSortedIndex[i][1]] == 0:  # 小区没学生了
                pass
            elif stuNumInSchool[disSortedIndex[i][0]] == 360:  # 学校满人了
                pass
            elif (stuNumInSchool[disSortedIndex[i][0]] + stuNumAtHome[disSortedIndex[i][1]]) <= 360:
                allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]] = stuNumAtHome[disSortedIndex[i][1]]
                stuNumAtHome[disSortedIndex[i][1]] = 0  # 学生全分配给这个学校
                stuNumInSchool[disSortedIndex[i][0]] += allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]]
            else:
                allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]] = 360 - stuNumInSchool[disSortedIndex[i][0]]
                stuNumAtHome[disSortedIndex[i][1]] -= allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]]
                stuNumInSchool[disSortedIndex[i][0]] = 360  # 学校没办法全分配，满了
        fitValue = 0
        for i in range(schoolNum):
            for j in range(stuCount):
                if allocIndex[i][j] != 0:
                    fitValue += allocIndex[i][j] * distanceMatrix[i][j]
        if group == 0:
            minfit = fitValue
        else:
            if minfit < fitValue:
                minfit = fitValue
                # allocIndexBest = allocIndex.copy()
        stuNumInSchoolBest = copy.deepcopy(stuNumInSchool)  #
        fitList.append(fitValue)
        stdList.append(np.std(stuNumInSchool))
    bestSoluIndex = np.argmin(fitList)  # 最优那组学校的下标，从0开始
    # 保存最优位置
    wbook = openpyxl.load_workbook(pathsl)
    sheet = wbook[sheetName]
    sheet.cell(row=t * schoolNum + 2, column=1, value=t)
    sheet.cell(row=t * schoolNum + 2, column=2, value=bestSoluIndex)
    sheet.cell(row=t + 2, column=8, value=t)
    sheet.cell(row=t + 2, column=9, value=np.min(fitList))
    sheet.cell(row=t + 2, column=10, value=np.min(stdList))
    for i in range(schoolNum):
        # temCount = 0
        sheet.cell(row=t * schoolNum + i + 2, column=3, value=i)
        sheet.cell(row=t * schoolNum + i + 2, column=4, value=stuNumInSchoolBest[i])  # list out of range?
        sheet.cell(row=t * schoolNum + i + 2, column=5, value=popul[bestSoluIndex][i][0])
        sheet.cell(row=t * schoolNum + i + 2, column=6, value=popul[bestSoluIndex][i][1])

        # for j in range(stuCount):
        #     if allocIndexBest[i][j] != 0:  # 学校下标从1开始
        #         sheet.cell(row=t * schoolNum + 2 + i, column=5 + temCount * 2, value=j)
        #         sheet.cell(row=t * schoolNum + 2 + i, column=5 + temCount * 2 + 1, value=allocIndexBest[i][j])
        #         temCount += 1
    wbook.save(pathsl)


def save_to_excel(index, path, sheetName, listValue):
    minIndex = np.argmin(listValue)
    minFit = np.min(listValue)
    wbook = openpyxl.load_workbook(path)
    sheet = wbook[sheetName]
    sheet.cell(row=index + 2, column=1, value=index)
    sheet.cell(row=index + 2, column=2, value=minFit)
    sheet.cell(row=index + 2, column=3, value=minIndex)
    # for i in range(populNum):
    #     sheet.cell(row=index + 2, column=i + 4, value=listValue[i])
    wbook.save(path)


'''index是迭代次数'''


def save_to_excel_popul(index, path, sheetName, popul, fitList, schoolNum):
    minIndex = np.argmin(fitList)
    minFit = np.min(fitList)
    wbook = openpyxl.load_workbook(path)
    sheet = wbook[sheetName]
    sheet.cell(row=index * schoolNum + 2, column=1, value=index)
    sheet.cell(row=index * schoolNum + 2, column=2, value=minIndex)
    sheet.cell(row=index * schoolNum + 2, column=3, value=minFit)
    for j in range(schoolNum):
        sheet.cell(row=index * schoolNum + 2 + j, column=4, value=j)
        sheet.cell(row=index * schoolNum + 2 + j, column=5, value=popul[minIndex][j][0])
        sheet.cell(row=index * schoolNum + 2 + j, column=6, value=popul[minIndex][j][1])
    wbook.save(path)
