# coding=utf-8
# 鲁棒性建模
import copy
import math
import openpyxl
import numpy as np
from gurobipy import *
from haversine import haversine
from openpyxl import load_workbook  # 从Excel中读取镇街名称
import time

'''数据类，存放输入数据信息'''


class StudentData:
    def __init__(self):
        self.studentPointNum = 0  # 学生点数量 n
        self.studentNum = 0  # 学生总数量
        self.schoolNum = 0  # 学校数量 m
        self.volume = 360  # 学校容量 V
        self.studentID = []  # 学生点下标，从0开始  H
        self.studentNumList = []  # 学生点初始学生数  Hn
        self.studentX = []  # 学生点经度值
        self.studentY = []  # 学生点纬度值


class SchoolData:  # 存储每组最优学校的数据
    def __init__(self):
        self.Aij = []  # 学生i分到学校j的人数，计算得
        self.xij = []
        self.Dij = []  # 距离矩阵
        self.schoolID = []  # 学校下标，从0开始
        self.schStuNum = []  # 各学校学生总数量，计算得
        self.schoolNum = 0  # 学校总数量 m
        self.schoolX = []  # 学校经度值，读excel
        self.schoolY = []  # 学校纬度值，读excel


def readSchData(time, stuData, schoolData_path, schData):
    schData.schoolNum = stuData.schoolNum
    n = stuData.studentPointNum
    m = schData.schoolNum
    dataInfo = load_workbook(schoolData_path)
    nameSheet = dataInfo["sheet1"]
    for i in range(stuData.schoolNum):
        schData.schoolX.append(float(nameSheet["E%d" % (2 + i + schData.schoolNum * time)].value))
        schData.schoolY.append(float(nameSheet["F%d" % (2 + i + schData.schoolNum * time)].value))
        schData.schoolID.append(i)
    # stuCount = stuData.studentPointNum
    # schoolNum = stuData.schoolNum
    schData.Dij = [[0 for i in range(n)] for j in range(m)]
    # distanceMatrix = [[0 for i in range(stuCount)] for j in range(schoolNum)]
    schoolJwd = [0 for i in range(2)]
    studentJwd = [0 for i in range(2)]
    # 计算距离矩阵
    for i in range(m):  # 13个
        schoolJwd[0] = schData.schoolX[i]
        schoolJwd[1] = schData.schoolY[i]
        for j in range(n):  # 60个
            studentJwd[0] = stuData.studentX[j]
            studentJwd[1] = stuData.studentY[j]
            # 先用第一个种群就好。计算两个坐标距离，默认单位是公里。
            schData.Dij[i][j] = haversine(schoolJwd, studentJwd)
    # 计算距离矩阵
    # for i in range(schoolNum):
    #     for j in range(stuCount):
    #         # 先用第一个种群就好。计算两个坐标距离，默认单位是公里。
    #         schData.Dij[i][j] = haversine(popul[group][i], stuData[j][1])
    temDisMatrix = copy.deepcopy(schData.Dij)  # 要用函数深复制，不能直接创造别名
    # 遍历找最大值
    maxDis = temDisMatrix[0][0]
    for i in range(m):
        for j in range(n):
            if temDisMatrix[i][j] > maxDis:
                maxDis = temDisMatrix[i][j]
    # 【距离排序标记变量】disSortedIndex = [最小距离[学校序号,小区序号], ..., 最大距离[学校序号,小区序号]]
    disNum = m * n
    disSortedIndex = [[0 for i in range(2)] for j in range(disNum)]
    for i in range(disNum):
        minX = int(np.argmin(temDisMatrix) / n)  # 当前最小元素的学校序号/行号
        minY = np.argmin(temDisMatrix) % n  # 当前最小元素的小区序号/列号
        disSortedIndex[i][0] = minX
        disSortedIndex[i][1] = minY
        # disSortedIndex[i][2]=temDisMatrix[minX][minY]
        temDisMatrix[minX][minY] = maxDis + 1  # 改成最大值
    # 【标记变量】幼儿园i是否包含学校j的学生。14行60列。0：不包含。其它：包含且值为学生数量。
    # allocIndex[学校序号][小区序号]=小区分配到学校的人数
    # allocIndex = [[0 for i in range(stuCount)] for j in range(schoolNum)]
    schData.Aij = [[0 for i in range(n)] for j in range(m)]
    schData.xij = [[0 for i in range(n)] for j in range(m)]
    stuNumAtHome = copy.deepcopy(stuData.studentNumList)  # 第i个小区的现有学生人数
    schData.schStuNum = [0 for i in range(m)]  # 第i个学校的现有学生人数
    # stuNumInSchool = [0 for i in range(schoolNum)]  # 第i个学校的现有学生人数
    # 遍历距离，将距离最小的小区分配给还有容量的学校,第一次让学校人数以平均数为界限
    # disSortedIndex=[学校序号,小区序号][[2, 31], [2, 39], [12, 59], [10, 49], [2, 26], [2, 30], [0, 58], [7, 8], [5, 25],
    for i in range(len(disSortedIndex)):
        if stuNumAtHome[disSortedIndex[i][1]] == 0:  # 小区没学生了
            pass
        elif schData.schStuNum[disSortedIndex[i][0]] == 360:  # 学校满人了
            pass
        elif (schData.schStuNum[disSortedIndex[i][0]] + stuNumAtHome[disSortedIndex[i][1]]) <= 360:
            schData.Aij[disSortedIndex[i][0]][disSortedIndex[i][1]] = stuNumAtHome[disSortedIndex[i][1]]
            schData.xij[disSortedIndex[i][0]][disSortedIndex[i][1]] = 1
            stuNumAtHome[disSortedIndex[i][1]] = 0  # 学生全分配给这个学校
            schData.schStuNum[disSortedIndex[i][0]] += schData.Aij[disSortedIndex[i][0]][disSortedIndex[i][1]]
        else:
            schData.Aij[disSortedIndex[i][0]][disSortedIndex[i][1]] = 360 - schData.schStuNum[disSortedIndex[i][0]]
            schData.xij[disSortedIndex[i][0]][disSortedIndex[i][1]] = 1
            stuNumAtHome[disSortedIndex[i][1]] -= schData.Aij[disSortedIndex[i][0]][disSortedIndex[i][1]]
            schData.schStuNum[disSortedIndex[i][0]] = 360  # 学校没办法全分配，满了


def readStuData(stuData, studentData_path, studentPointNum):
    stuData.studentPointNum = studentPointNum
    dataInfo = load_workbook(studentData_path)
    nameSheet = dataInfo["sheet1"]
    for row in range(2, 2 + studentPointNum):
        stuData.studentID.append(row)
        stuData.studentX.append(float(nameSheet["C%d" % (row)].value))
        # stuData.studentX[row] -= 90.0  # 修正到能求解距离
        stuData.studentY.append(float(nameSheet["D%d" % (row)].value))
        stuData.studentNumList.append(int(nameSheet["E%d" % (row)].value))
        # stuData.studentNum += stuData.studentNumList[row]  # 累计学生总数
    for i in range(studentPointNum):
        stuData.studentX[i] -= 90.0
        stuData.studentNum += stuData.studentNumList[i]
    stuData.schoolNum = math.ceil(stuData.studentNum / stuData.volume)  # 计算需要新建多少学校


'''解决方案类，存放解的相关信息'''


class Solution:
    def __init__(self, data, model):
        self.ObjVal = 0  # 目标函数值


'''建模求解
data：学生数据；
'''


# u：生源数量
# v：学生上学距离
# gammaU：生源数量不确定性上限
# gammaV：学生上学距离不确定性上限
# Kij：不确定变量u的宽度
# Qij：不确定变量v的宽度
def modelingAndSolve(stuData, schData, gammaU, gammaV, Kij, Qij, result_path, iter, repeatSolveTime, repeat,
                     totalResult):
    model = Model('SLO')  # school location optimal
    n = stuData.studentPointNum
    m = schData.schoolNum
    V = 360  # stuData.volume
    index_set = []
    i_set = [i for i in range(0, n)]  # 学生数,下标从0开始
    j_set = [j for j in range(0, m)]  # 学校数，下标从0开始
    # 建立下标列表
    for i in i_set:
        for j in j_set:
            index_set.append((i, j))
    # 将下标转为元组
    index_set_tplst = tuplelist(index_set)
    # 赋值
    A = {}
    D = {}
    x = {}
    for i in range(n):
        for j in range(m):
            A[i, j] = schData.Aij[j][i]
            D[i, j] = schData.Dij[j][i]
            x[i, j] = schData.xij[j][i]
    # 建立变量
    rho = model.addVars(index_set_tplst, vtype=GRB.CONTINUOUS, lb=0.0, name='rho')
    mu = model.addVars(index_set_tplst, vtype=GRB.CONTINUOUS, lb=0.0, name='mu')
    eta = model.addVars(index_set_tplst, vtype=GRB.CONTINUOUS, lb=0.0, name='eta')
    pi = model.addVars(index_set_tplst, vtype=GRB.CONTINUOUS, lb=0.0, name='pi')
    thetaU = model.addVar(obj=1, vtype=GRB.CONTINUOUS, lb=0.0, name='thetaU')
    thetaV = model.addVar(obj=1, vtype=GRB.CONTINUOUS, lb=0.0, name='thetaV')
    model.update()

    # 目标函数
    model.setObjective(quicksum(A[i, j] * D[i, j] * x[i, j] + rho[i, j] + mu[i, j] for i, j in
                                index_set_tplst) + gammaU * thetaU + gammaV * thetaV, sense=GRB.MINIMIZE)
    # 定义约束
    model.addConstrs(
        (quicksum(A[i, j] for i, j in index_set_tplst.select(I, '*')) == stuData.studentNumList[I] for I in range(n)),
        "constraint-1")
    model.addConstrs(
        (quicksum(A[i, j] for i, j in index_set_tplst.select('*', J)) <= V for J in range(m)), "constraint-2")
    model.addConstrs(
        ((rho[i, j] - quicksum(eta[I, J] for I, J in index_set_tplst) + thetaU) >= D[i, j] * Kij * x[i, j] for i, j in
         index_set_tplst),
        "constraint-3")
    model.addConstrs(
        ((mu[i, j] - quicksum(pi[I, J] for I, J in index_set_tplst) + thetaV) >= A[i, j] * Qij * x[i, j] for i, j in
         index_set_tplst),
        "constraint-4")
    model.addConstrs(((mu[i, j] + pi[i, j]) >= Kij * Qij * x[i, j] for i, j in index_set_tplst), "constraint-5")
    # 设置求解时间限制为300秒（5分钟）
    model.setParam('TimeLimit', 10000)

    start_time = time.time()
    # 求解
    model.optimize()
    # model.write('CVRP.lp')
    if model.status == GRB.OPTIMAL:
        # print("-" * 20, "最优解求解成功", '-' * 20)
        timeUsed = time.time() - start_time
        totalResult[0] += timeUsed
        totalResult[1] += model.ObjVal
        # 输出求解总用时
        # print(f"求解时间: {time.time() - start_time} s")
        # print(f"最优目标函数值: {model.ObjVal}")

        # wbook = openpyxl.load_workbook(result_path)
        # sheet = wbook["Sheet1"]
        # sheet.cell(row=iter * repeatSolveTime + repeat + 2, column=2, value=repeat)
        # sheet.cell(row=iter * repeatSolveTime + repeat + 2, column=3, value=timeUsed)
        # sheet.cell(row=iter * repeatSolveTime + repeat + 2, column=4, value=model.ObjVal)
        # wbook.save(result_path)
    elif model.status == GRB.Status.TIME_LIMIT:
        # print("-" * 20, "时间限制求解成功", '-' * 20)
        # 输出求解总用时
        timeUsed = time.time() - start_time
        totalResult[0] += timeUsed
        totalResult[1] += model.ObjVal

        # wbook = openpyxl.load_workbook(result_path)
        # sheet = wbook["Sheet1"]
        # sheet.cell(row=iter * repeatSolveTime + repeat + 2, column=2, value=repeat)
        # sheet.cell(row=iter * repeatSolveTime + repeat + 2, column=5, value=timeUsed)
        # sheet.cell(row=iter * repeatSolveTime + repeat + 2, column=6, value=model.ObjVal)
        # wbook.save(result_path)
    else:
        print("无解")
    return totalResult


if __name__ == "__main__":
    # 数据集路径
    studentNum = 90
    gammaU = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    gammaV = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]
    maxV = 13
    testTime = 30  # 30组方案
    Kij = 4
    Qij = 2
    result_path = "D:\ytwork\mycode\\robust-data\\AR-aDE\\" + str(studentNum) + "\\results-robust.xlsx"
    studentData_path = "D:\ytwork\mycode\\robust-data\\data\\" + str(
        studentNum) + "-students.xlsx"
    schoolData_path = "D:\ytwork\mycode\\AR-aDE-data\\" + str(studentNum) + "student-13school\\solution\\BestSolution.xlsx"  # 这里是节点文件

    repeatSolveTime = 5  # 重复求解次数
    # schoolList=[]#保存30个最优学校位置
    stuData = StudentData()
    readStuData(stuData, studentData_path, studentNum)
    for u in range(0,13):#13是U、V的个数
        for v in range(0,13):
            for iter in range(testTime):
                totalResult = [0.0, 0.0]
                schData = SchoolData()
                readSchData(iter, stuData, schoolData_path, schData)
                wbook = openpyxl.load_workbook(result_path)
                sheet = wbook["Sheet1"]
                sheet.cell(row=iter * repeatSolveTime + 2, column=1, value=iter)
                wbook.save(result_path)
                for r in range(repeatSolveTime):
                    totalResult = modelingAndSolve(stuData, schData, u, v, Kij, Qij, result_path, iter, repeatSolveTime,
                                                   r,
                                                   totalResult)
                wbook = openpyxl.load_workbook(result_path)
                sheet = wbook["Sheet1"]
                # sheet.cell(row=iter + 2, column=8, value=iter)
                # sheet.cell(row=2, column=9 + u * maxV + v * 2, value=u)
                # sheet.cell(row=3, column=9 + u * maxV * 2 + v * 2, value=v)
                # sheet.cell(row=iter + 4, column=9 + u * maxV * 2 + v * 2, value=totalResult[0] / float(repeatSolveTime))
                sheet.cell(row=2, column=10 + u * maxV + v, value=u)
                sheet.cell(row=3, column=10 + u * maxV + v, value=v)
                sheet.cell(row=iter + 4, column=10 + u * maxV + v,value=totalResult[1] / float(repeatSolveTime))
                wbook.save(result_path)
