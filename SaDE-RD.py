# 增加了
# coding=utf-8
import copy
import time

# import Fi as Fi
import numpy as np
import random
import matplotlib.pyplot as plt
import math
import ii_process_ourDE as process
import openpyxl
from openpyxl import load_workbook  # 从Excel中读取镇街名称
from haversine import haversine
import datetime

# import xlwt
# import xlrd
# from xlutils import copy

# import seaborn as sns
# sns.set_style('darkgrid')

# 求解决方案的学校人数标准差
# schoolStd=np.std(stuNum)

dataInfo = load_workbook('D:\\ytwork\mycode\\final-DE-data\\data\\90-students.xlsx')
nameSheet_stuPos = dataInfo["sheet1"]

fitSavePath = "D:\\ytwork\mycode\\final-DE-data\\90student-13school\\fit\\"
stdSavePath = "D:\\ytwork\mycode\\final-DE-data\\90student-13school\std\\"
populSavePath = "D:\\ytwork\mycode\\final-DE-data\\90student-13school\popul\\"
solutSavePath = "D:\\ytwork\mycode\\final-DE-data\\90student-13school\solution\\"
# %%
populNum = 50  # 初始化种群数
# 将学生总人数除以360or120，得出学校数量范围
schoolNum = 0  # 单条染色体基因数目，14个的学校坐标（经度，纬度）
stuCount = 90  # 最初小区数量
# CR = 0.1  # 交叉算子
# F0 = 0.4  # 初始变异算子
maxIteration = 800  # 最大遗传代数
# 实验运行次数
testTimes = 30

stuIndex = []  # 小区下标
stuJingdu = []  # 小区经度
stuWeidu = []  # 小区纬度
stuNum = []  # 小区学生数量
# 从excel中读取的循环
for row in range(2, 2 + stuCount):
    stuIndex.append(int(nameSheet_stuPos["A%d" % (row)].value))
    stuJingdu.append(float(nameSheet_stuPos["C%d" % (row)].value))
    stuWeidu.append(float(nameSheet_stuPos["D%d" % (row)].value))
    stuNum.append(int(nameSheet_stuPos["E%d" % (row)].value))
# stuIndex = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29,
#             30, 31, 32, 33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 56,
#             57, 58, 59, 60]
# stuJingdu = [113.141105, 113.141706, 113.14358, 113.070761, 113.070023, 113.11996, 113.106114, 113.105192, 113.087956,
#              113.083791, 113.13418, 113.13299, 113.130292, 113.131433, 113.132436, 113.138538, 113.137443, 113.13817,
#              113.143083, 113.135261, 113.121467, 113.136179, 113.134064, 113.134927, 113.134264, 113.073562, 113.133079,
#              113.130971, 113.129406, 113.127348, 113.128404, 113.129739, 113.134308, 113.134041, 113.134965, 113.12401,
#              113.136371, 113.136738, 113.099922, 113.128358, 113.073619, 113.127901, 113.098678, 113.122421, 113.047458,
#              113.138678, 113.124884, 113.11285, 113.141874, 113.127033, 113.090002, 113.074519, 113.072889, 113.085163,
#              113.107292, 113.086533, 113.109234, 113.082084, 113.149438, 113.09647]
# stuWeidu = [27.824994, 27.824674, 27.823753, 27.819586, 27.820057, 27.810206, 27.83455, 27.837326, 27.799766, 27.806267,
#             27.840092, 27.841442, 27.841461, 27.842685, 27.843778, 27.831376, 27.834624, 27.835371, 27.831641, 27.82936,
#             27.828082, 27.822621, 27.825393, 27.827101, 27.820774, 27.805812, 27.832198, 27.81486, 27.813579, 27.816493,
#             27.829608, 27.832793, 27.837319, 27.839037, 27.840186, 27.831036, 27.817158, 27.819886, 27.841426,
#             27.830644, 27.803417, 27.826322, 27.80171, 27.837594, 27.809581, 27.818809, 27.831439, 27.81247, 27.808404,
#             27.845846, 27.840385, 27.844889, 27.79518, 27.846234, 27.817662, 27.777342, 27.848102, 27.845149, 27.835247,
#             27.850342]
# stuNum = [37, 9, 64, 65, 33, 97, 94, 90, 82, 79, 34, 31, 3, 10, 10, 42, 6, 10, 17, 42, 72, 47, 12, 12, 16, 69, 59, 50,
#           49, 5, 5, 44, 41, 9, 32, 36, 34, 24, 28, 27, 26, 17, 16, 10, 6, 5, 2, 70, 18, 707, 495, 130, 340, 273, 214,
#           164, 153, 146, 133, 25]
studentsNum = 0
for i in range(stuCount):
    studentsNum += stuNum[i]
schoolNum = math.ceil(studentsNum / 360)
# 随机干扰向量
disturbStuNum = [0 for i in range(stuCount)]

# 学校经纬度范围
maxJingdu = 0.0
maxWeidu = 0.0
minJingdu = 180.0
minWeidu = 180.0
for i in range(stuCount):
    if stuJingdu[i] > maxJingdu:
        maxJingdu = stuJingdu[i]
    if stuJingdu[i] < minJingdu:
        minJingdu = stuJingdu[i]
    if stuWeidu[i] > maxWeidu:
        maxWeidu = stuWeidu[i]
    if stuWeidu[i] < minWeidu:
        minWeidu = stuWeidu[i]
maxJingdu = maxJingdu - 90.0
minJingdu = minJingdu - 90.0  # 修正成能求解的距离

# 如果学生数量大于360，将该幼儿园位置记为一个幼儿园位置酌情建造，同时人数-360。
# solution=[[[学校经度,学校纬度],学校总人数,[小区序号1,小区序号2,...,小区序号n],[序号1人数,序号2人数,...,序号n人数]], ..., []]
# solution=[[temsolution, temNum, temIndexList, temNumList]]
# 最终的总方案，初始就超过360的已经确定的，直接加到最终的解决方案中
solution = []
for i in range(stuCount):
    while stuNum[i] >= 360:
        temPos = [0.0, 0.0]
        temNum = 360
        temIndex = stuIndex[i]
        temPos[0] = stuJingdu[i]
        temPos[1] = stuWeidu[i]
        tem = []
        tem.append(temPos)  # temp是学校位置临时变量
        temIndexList = []
        temIndexList.append(temIndex)
        temNumList = []
        temNumList.append(temNum)
        # 加入最终解决方案
        temsolution = []
        temsolution.append(tem)
        temsolution.append(temNum)
        temsolution.append(temIndexList)
        temsolution.append(temNumList)
        # 初始就超过360的已经确定的，直接加到最终的解决方案中
        solution.append(temsolution)
        stuNum[i] = stuNum[i] - 360
    # if stuNum[i] == 0:  # 刚好是360的倍数，则直接删除这个学生数据
    #     stuNum.pop(i)
    #     stuJingdu.pop(i)
    #     stuWeidu.pop(i)
    #     stuIndex.pop(i)
# 学生经纬度坐标及人数
# stuData=[[小区序号,[小区经度,小区纬度],小区总人数], ..., []]
stuData = []
for i in range(len(stuIndex)):
    tempPos = [0.0, 0.0]
    tempPos[0] = stuJingdu[i] - 90.0  # 修正成能求解的距离
    tempPos[1] = stuWeidu[i]
    temp = []
    temp.append(stuIndex[i])
    temp.append(tempPos)
    temp.append(stuNum[i])
    stuData.append(temp)

# solutSavePath = "D:\ytwork\mycode\DE-data\\150student-13school\solution\\"
solutSaveName = "BestSolution.xlsx"
sheetName = 'sheet1'
# experimentTimes = 0
# 保存std excel,中途开始跑不用再新建
pathsl = solutSavePath + solutSaveName
# wbsl = openpyxl.Workbook()
# sheetsl = wbsl.active
# sheetsl.title = sheetName
# sheetsl.cell(row=1, column=1, value="ExperimentTimes")
# sheetsl.cell(row=1, column=2, value="BestSchoolsIndex")  # 最后一次迭代时
# sheetsl.cell(row=1, column=3, value="SchoolIndex")  # 最后一次迭代时最优方案的学校下标
# sheetsl.cell(row=1, column=4, value="TotalStudentNum")
# sheetsl.cell(row=1, column=5, value="SchoolX")
# sheetsl.cell(row=1, column=6, value="SchoolY")
# wbsl.save(pathsl)

for t in range(0, testTimes):
    print(datetime.datetime.now())
    # 生成初始种群，也就是生成100个染色体，每个染色体上有14个学校位置
    # popul=[[染色体1的第1个学校经纬度,染色体1的第2个学校经纬度,...], ..., [染色体n的第1个学校经纬度,染色体n的第2个学校经纬度,...]]
    # PopulNum = 100  # 初始化种群数
    # schoolNum = 14  # 单条染色体基因数目，14个的学校坐标（经度，纬度）
    # maxIteration = 1000  # 最大遗传代数
    popul = []
    for i in range(populNum):
        temChro = []
        for j in range(schoolNum):
            # 每个染色体临时变量
            ranPos = [0.0, 0.0]
            ranPos[0] = random.uniform(minJingdu, maxJingdu)
            ranPos[1] = random.uniform(minWeidu, maxWeidu)
            temChro.append(ranPos)
        popul.append(temChro)
    # 先固定一个种群，里面有100组学校位置
    # 如何解决第一次分配
    # 初始学校数量不确定，用贪婪算法按最近距离累计到容量，直到分配完毕，得到初始容量
    # 初始学校数量确定，从距离最近开始累计到360

    # 100组学校位置迭代几次就几个适应度值，100*1000
    # fit
    fitList = []
    stdList = []
    bestSolu = []
    bestGroupNum = []  # 用于算子选择的best序号
    process.funcFitNoSolu(stuData, popul, populNum, stuNum, fitList, stdList, bestGroupNum)
    trace = []
    trace.append(np.min(fitList))
    BESTFIT = trace[-1]  # 当前最优适应值
    BTi = 0  # 当前适应值保持最优的的次数
    # BT_total = 0  # 适应值保持最优的的总次数
    fitSaveName = str(t) + "_fitValueMatrix.xlsx"
    stdSaveName = str(t) + "_stdValueMatrix.xlsx"
    populSaveName = str(t) + "_populValue.xlsx"
    # 保存fit excel
    sheetName = 'sheet1'
    pathf = fitSavePath + fitSaveName
    wbf = openpyxl.Workbook()
    sheetf = wbf.active
    sheetf.title = sheetName
    sheetf.cell(row=1, column=1, value="IterationTimes")
    sheetf.cell(row=1, column=2, value="BestFitValues")
    sheetf.cell(row=1, column=3, value="BestFitIndexs")
    sheetf.cell(row=1, column=4, value="FitValues")
    wbf.save(pathf)
    # 保存std excel
    paths = stdSavePath + stdSaveName
    wbs = openpyxl.Workbook()
    sheets = wbs.active
    sheets.title = sheetName
    sheets.cell(row=1, column=1, value="IterationTimes")
    sheets.cell(row=1, column=2, value="BestStdValues")
    sheets.cell(row=1, column=3, value="BestStdIndexs")
    sheets.cell(row=1, column=4, value="StdValues")
    wbs.save(paths)
    # 保存每次迭代最优popul个体
    pathp = populSavePath + populSaveName
    wbp = openpyxl.Workbook()
    sheetp = wbp.active
    sheetp.title = sheetName
    sheetp.cell(row=1, column=1, value="IterationTimes")
    sheetp.cell(row=1, column=2, value="BestPopulIndex")
    sheetp.cell(row=1, column=3, value="BestPopulFit")
    sheetp.cell(row=1, column=4, value="SchoolIndex")
    sheetp.cell(row=1, column=5, value="BestPopulX")
    sheetp.cell(row=1, column=6, value="BestPopulY")
    wbp.save(pathp)

    F = [0.4, 0.6, 0.8, 1.0, 1.2]
    CR = [0.1, 0.2, 0.3, 0.4, 0.5]
    Fi = 0.4
    CRi = 0.1
    paraThreshold = 10
    thresholdCount = 0
    thresholdIndex = 0
    successSumOfDkg = 0.0
    successTime = 1
    Tit = [0.0, 0.0, 0.0, 0.0, 0.0]  # 更新当前解所需要的迭代总次数
    Ut = [1.0, 0.0, 0.0, 0.0, 0.0]
    Ait = [5.0, 5.0, 5.0, 5.0, 5.0]  # 更新解的平均迭代次数AIT
    p = [0.2, 0.2, 0.2, 0.2, 0.2]
    thresholdIndex = np.argmin(p)
    chooseP = 0
    chooseI = 0
    IsBetterSolution = 0
    # temp=0
    print(t)
    for iter in range(maxIteration):
        if iter % 10 == 0:
            print(iter)
            print(datetime.datetime.now())
        # timeb = time.time()
        mutaPopul = []  # 变异后的种群
        crossPopul = [[] for i in range(populNum)]  # 交叉种群，组合变异种群和原种群
        if np.argmin(p) == thresholdIndex:
            thresholdCount = thresholdCount + 1
            if thresholdCount == paraThreshold:
                temp1 = 0
                temp2 = 0
                for i in range(5):
                    if i == thresholdIndex:
                        pass
                    else:
                        temp2 = temp2 + CR[i] - CR[thresholdIndex]
                        temp1 = temp1 + F[i] - F[thresholdIndex]
                if F[thresholdIndex] < 1:
                    F[thresholdIndex] = F[thresholdIndex] + temp1 / 4 + random.uniform(0, F[thresholdIndex])
                else:
                    F[thresholdIndex] = F[thresholdIndex] + temp1 / 4 - random.uniform(F[thresholdIndex], 2)
                if CR[thresholdIndex] < 0.5:
                    CR[thresholdIndex] = CR[thresholdIndex] + temp2 / 4 + random.uniform(0, CR[thresholdIndex])
                else:
                    CR[thresholdIndex] = CR[thresholdIndex] + temp2 / 4 - random.uniform(CR[thresholdIndex], 1)
        if IsBetterSolution == 1:
            chooseP = np.random.rand()
            if chooseP < p[0]:
                chooseI = 0
            elif chooseP < p[0] + p[1]:
                chooseI = 1
            elif chooseP < p[0] + p[1] + p[2]:
                chooseI = 2
            elif chooseP < p[0] + p[1] + p[2] + p[3]:
                chooseI = 3
            else:
                chooseI = 4
            if iter < 0.5 * maxIteration:
                Fi = 0.8 * F[chooseI]
            CRi = CR[chooseI]
            Ut[chooseI] += 1
            IsBetterSolution = 0
        # 变异操作，和遗传算法的变异不同！,得到任意两个个体的差值，与变异算子相乘加第三个个体
        for m in range(populNum):  # random.sample(range(0, NP), 1)返回的是列表，加一个[0]得到选中的那个数
            r1 = random.sample(range(0, populNum), 1)[0]  # 随机选一个个体
            while r1 == m:  # 保证是两个不同个体
                r1 = random.sample(range(0, populNum), 1)[0]
            r2 = random.sample(range(0, populNum), 1)[0]
            while r2 == m or r2 == r1:  # 保证是3个不同个体
                r2 = random.sample(range(0, populNum), 1)[0]
            r3 = random.sample(range(0, populNum), 1)[0]
            while r3 == m or r3 == r2 or r3 == r1:  # 保证是4个不同个体序号
                r3 = random.sample(range(0, populNum), 1)[0]
            r4 = random.sample(range(0, populNum), 1)[0]
            while r4 == m or r4 == r3 or r4 == r2 or r4 == r1:  # 保证是4个不同个体序号
                r4 = random.sample(range(0, populNum), 1)[0]
            r5 = random.sample(range(0, populNum), 1)[0]
            while r5 == m or r5 == r4 or r5 == r3 or r5 == r2 or r5 == r1:  # 保证是4个不同个体序号
                r5 = random.sample(range(0, populNum), 1)[0]
            l1 = [[0 for j in range(2)] for i in range(schoolNum)]
            # 差分进化算法算子改进
            for i in range(schoolNum):
                randNum = np.random.rand()  # 0-1之间的随机数，CR=0.1
                if randNum < 0.5:
                    # DE/rand/1
                    # v_i=x_(r,1)+F(x_(r,2)-x_(r,3))
                    l1[i][0] = popul[r1][i][0] + Fi * (popul[r2][i][0] - popul[r3][i][0])
                    l1[i][1] = popul[r1][i][1] + Fi * (popul[r2][i][1] - popul[r3][i][1])
                elif randNum < 0.6:
                    # DE/best/1
                    # v_i=x_b+F(x_(r,1)-x_(r,2) )
                    l1[i][0] = popul[bestGroupNum[-1]][i][0] + Fi * (popul[r1][i][0] - popul[r2][i][0])
                    l1[i][1] = popul[bestGroupNum[-1]][i][1] + Fi * (popul[r1][i][1] - popul[r2][i][1])
                elif randNum < 0.7:
                    # DE/rand/2
                    # M_k^G=Y_r1^G+F[(Y_r2^G-Y_r3^G )+(Y_r4^G-Y_r5^G )]
                    l1[i][0] = popul[r1][i][0] + Fi * (
                                (popul[r2][i][0] - popul[r3][i][0]) + (popul[r4][i][0] - popul[r5][i][0]))
                    l1[i][1] = popul[r1][i][1] + Fi * (
                                (popul[r2][i][1] - popul[r3][i][1]) + (popul[r4][i][1] - popul[r5][i][1]))
                elif randNum < 0.8:
                    # DE/best/2
                    # M_k^G=Y_best^G+F[(Y_r1^G-Y_r2^G )+(Y_r3^G-Y_r4^G )]
                    l1[i][0] = popul[bestGroupNum[-1]][i][0] + Fi * (
                                (popul[r1][i][0] - popul[r2][i][0]) + (popul[r3][i][0] - popul[r4][i][0]))
                    l1[i][1] = popul[bestGroupNum[-1]][i][1] + Fi * (
                                (popul[r1][i][1] - popul[r2][i][1]) + (popul[r3][i][1] - popul[r4][i][1]))
                elif randNum < 0.9:
                    # DE/rand-to-current/1
                    # v_i=x_i+F[(x_(r,1)-x_i )+(x_(r,2)-x_(r,3) )]
                    l1[i][0] = popul[m][i][0] + Fi * (
                            (popul[r1][i][0] - popul[m][i][0]) + (popul[r2][i][0] - popul[r3][i][0]))
                    l1[i][1] = popul[m][i][1] + Fi * (
                            (popul[r1][i][1] - popul[m][i][1]) + (popul[r2][i][1] - popul[r3][i][1]))
                else:
                    # DE/current-to-best/1
                    # M_k^G=Y_k^G+F[(Y_best^G-Y_k^G )+(Y_r1^G-Y_r2^G )]
                    l1[i][0] = popul[m][i][0] + Fi * (
                            (popul[bestGroupNum[-1]][i][0] - popul[m][i][0]) + (popul[r1][i][0] - popul[r2][i][0]))
                    l1[i][1] = popul[m][i][1] + Fi * (
                            (popul[bestGroupNum[-1]][i][1] - popul[m][i][1]) + (popul[r1][i][1] - popul[r2][i][1]))
            mutaPopul.append(l1)
        # 交叉操作,交叉所有个体的第j维
        r = random.sample(range(0, populNum), 1)[0]
        for j in range(schoolNum):  # D=10个基因
            cr = np.random.rand()  # 0-1之间的随机数，CR=0.1
            tem = []
            # 0.1的概率u[k]里是变异后的群体vec的第j维
            if cr <= CRi or j == r:  # cr小于交叉算子CR or
                for k in range(populNum):  # 100个个体
                    crossPopul[k].append(mutaPopul[k][j])  # 添加所有个体的第j维。一个list，100*10
            else:
                for k in range(populNum):
                    crossPopul[k].append(popul[k][j])  # 一个100*10的元组
        # 边界条件处理
        # 缺容量判断
        for j in range(populNum):  # 100个
            for m in range(schoolNum):  # 14个
                if crossPopul[j][m][0] < minJingdu or crossPopul[j][m][0] > maxJingdu:
                    crossPopul[j][m][0] = np.random.rand() * (
                            maxJingdu - minJingdu) + minJingdu  # 因为mutaPopul是变异得到的，所以不一定在取值范围之内
                if crossPopul[j][m][1] < minWeidu or crossPopul[j][m][1] > maxWeidu:
                    crossPopul[j][m][1] = np.random.rand() * (maxWeidu - minWeidu) + minWeidu
        # 选择操作
        crossFit = []
        crossStd = []
        process.funcFitNoSolu(stuData, crossPopul, populNum, stuNum, crossFit, crossStd, bestGroupNum)
        betterNum = 0  # 个体中有优化的个体数目betterNum
        # for m in range(populNum):
        #     if crossFit[m] < fitList[m]:
        #         betterNum += 1
        #         popul[m].clear()
        #         popul[m] = copy.deepcopy(crossPopul[m])
        for m in range(populNum):
            if crossFit[m] < fitList[m]:
                betterNum += 1
                DkG = process.computeDistance(popul[m], crossPopul[m], schoolNum)
                successTime = successTime + 1
                successSumOfDkg = successSumOfDkg + DkG
                popul[m].clear()
                popul[m] = copy.deepcopy(crossPopul[m])
            else:  # 使用距离概率判断是否接受这个未优化的新解
                nonbestRan = np.random.rand()
                DkG = process.computeDistance(popul[m], crossPopul[m], schoolNum)
                if nonbestRan < 0.1 and DkG < (successSumOfDkg / successTime):
                    popul[m].clear()
                    popul[m] = copy.deepcopy(crossPopul[m])
        # timee = time.time()
        # timeList.append(timee - timeb)
        # print("平均运行时间：", np.mean(timeList))
        # print("100个个体优化数目betterNum：", betterNum)
        if betterNum > 0 or iter == maxIteration - 1:
            fitList.clear()
            stdList.clear()
            if iter < maxIteration - 1:
                process.funcFitNoSolu(stuData, popul, populNum, stuNum, fitList, stdList, bestGroupNum)
            else:
                # 最后一次迭代，结果肯定是最优的，只要知道这时popul里面哪组的fit最小就行了
                process.funcFitWithSolu(stuData, popul, populNum, stuNum, fitList, stdList, pathsl, sheetName,
                                        t)
        trace.append(np.min(fitList))
        BTi += 1
        if BESTFIT != trace[-1]:
            #     BTi += 1
            # else:#更新了解，更新平均迭代次数，
            Tit[chooseI] += BTi
            BTi = 0
            BESTFIT = trace[-1]
            IsBetterSolution = 1
            Ait[chooseI] = Tit[chooseI] / Ut[chooseI]
            # for i in range(5):不行  初始0
            #     Ait[i]=Tit[i]/Ut[i]
            temP = [0.2, 0.2, 0.2, 0.2, 0.2]
            for i in range(5):
                temP[i] = Ait[i] / (Ait[0] + Ait[1] + Ait[2] + Ait[3] + Ait[4])
            temP.sort(reverse=True)  # 从大到小
            minmaxOrder = [0, 0, 0, 0, 0]
            temAit = copy.deepcopy(Ait)
            maxA = np.max(temAit) + 1
            for i in range(5):
                minAI = np.argmin(temAit)
                minmaxOrder[minAI] = i
                temAit[minAI] = maxA
            for i in range(5):
                p[i] = temP[minmaxOrder[i]]

        # 保存适应度
        # DiffEvolProcess.save_to_excel(iter, pathf, sheetName, fitList)
        # # 保存标准差
        # DiffEvolProcess.save_to_excel(iter, paths, sheetName, stdList)
        # # popul写很多，非必要不保存了
        # DiffEvolProcess.save_to_excel_popul(iter, pathp, sheetName, popul, fitList, schoolNum)

        # print("当前最小适应值：", min(trace))

    # print("解决方案：",bestSolu)

    # # 距离矩阵，14行，=[14*[和小区1距离,和小区2距离,...]]
    # distanceMatrix = [[0 for i in range(stuCount)] for j in range(schoolNum)]
    # # 计算距离矩阵
    # for i in range(schoolNum):
    #     for j in range(stuCount):
    #         # 先用第一个种群就好。计算两个坐标距离，默认单位是公里。
    #         distanceMatrix[i][j] = haversine(popul[group][i], stuData[j][1])
    # temDisMatrix = distanceMatrix.copy()  # .copy()是浅复制，创建一堆别名。copy.deepcopy(list)才是深复制
    # 要用函数深复制，不能直接创造别名
    # # 遍历找最大值
    # maxDis = distanceMatrix[0][0]
    # for i in range(schoolNum):
    #     for j in range(stuCount):
    #         if distanceMatrix[i][j] > maxDis:
    #             maxDis = distanceMatrix[i][j]
    #
    # # 【距离排序标记变量】disSortedIndex = [最小距离[学校序号,小区序号], ..., 最大距离[学校序号,小区序号]]
    # disNum = schoolNum * stuCount
    # disSortedIndex = [[0 for i in range(2)] for j in range(disNum)]
    # for i in range(disNum):
    #     minX = int(np.argmin(temDisMatrix) / stuCount)  # 当前最小元素的学校序号/行号
    #     minY = np.argmin(temDisMatrix) % stuCount  # 当前最小元素的小区序号/列号
    #     disSortedIndex[i][0] = minX
    #     disSortedIndex[i][1] = minY
    #     # disSortedIndex[i][2]=temDisMatrix[minX][minY]
    #     temDisMatrix[minX][minY] = maxDis + 1  # 改成最大值
    # # np.min(List)#求列表最小值
    # # np.argmin(List)#求列表最小值下标
    #
    # #这样是元组,不能修改元素
    # # #allocIndex = np.zeros((14,60))
    # # 不能像下面这么赋初值，会导致变成14个相同变量，值会一起变
    # # tem=[]#每一行的60个 0 or 1
    # # for j in range(stuCount):
    # #     tem.append(0)
    # # for i in range(schoolNum):
    # #     allocIndex.append(tem)
    # # 【标记变量】幼儿园i是否包含学校j的学生。14行60列。0：不包含。其它：包含且值为学生数量。
    # # allocIndex[学校序号][小区序号]=小区分配到学校的人数
    # allocIndex = [[0 for i in range(stuCount)] for j in range(schoolNum)]
    # stuNumAtHome = stuNum.copy()  # 第i个小区的现有学生人数
    # stuNumInSchool = [0 for i in range(schoolNum)]  # 第i个学校的现有学生人数
    # # 遍历距离，将距离最小的小区分配给还有容量的学校,第一次让学校人数以平均数为界限
    # # disSortedIndex=[学校序号,小区序号][[2, 31], [2, 39], [12, 59], [10, 49], [2, 26], [2, 30], [0, 58], [7, 8], [5, 25],
    # for i in range(len(disSortedIndex)):
    #     if stuNumAtHome[disSortedIndex[i][1]] == 0:  # 小区没学生了
    #         pass
    #     elif stuNumInSchool[disSortedIndex[i][0]] == 360:  # 学校满人了
    #         pass
    #     elif (stuNumInSchool[disSortedIndex[i][0]] + stuNumAtHome[disSortedIndex[i][1]]) <= 360:
    #         allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]] = stuNumAtHome[disSortedIndex[i][1]]
    #         stuNumAtHome[disSortedIndex[i][1]] = 0  # 学生全分配给这个学校
    #         stuNumInSchool[disSortedIndex[i][0]] += allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]]
    #     else:
    #         allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]] = 360 - stuNumInSchool[disSortedIndex[i][0]]
    #         stuNumAtHome[disSortedIndex[i][1]] -= allocIndex[disSortedIndex[i][0]][disSortedIndex[i][1]]
    #         stuNumInSchool[disSortedIndex[i][0]] = 360  # 学校没办法全分配，满了
    #
    # fitList = []  # 适应度计算存储列表
    # stdList=[] #标准差列表
    # fitValue=0
    # for i in range(schoolNum):
    #     for j in range(stuCount):
    #         if allocIndex[i][j]!=0:
    #             fitValue+=allocIndex[i][j]*distanceMatrix[i][j]
    # fitList.append(fitValue)
    # print(np.std(stuNumInSchool))
    # stdList.append(np.std(stuNumInSchool))
