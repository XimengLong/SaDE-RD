# SaDE-RD
# coding=utf-8
import copy
import time
import numpy as np
import random
import matplotlib.pyplot as plt
import math
import ii_process_ourDE as process
import openpyxl
from openpyxl import load_workbook
from haversine import haversine
import datetime

# Data file storage directory
dataInfo = load_workbook('D:\\work\mycode\\final-DE-data\\data\\90-students.xlsx')
nameSheet_stuPos = dataInfo["sheet1"]

fitSavePath = "D:\\work\mycode\\final-DE-data\\90student-13school\\fit\\"
stdSavePath = "D:\\work\mycode\\final-DE-data\\90student-13school\std\\"
populSavePath = "D:\\work\mycode\\final-DE-data\\90student-13school\popul\\"
solutSavePath = "D:\\work\mycode\\final-DE-data\\90student-13school\solution\\"

# Initialize the population size
populNum = 50
# Number of genes on a single chromosome, 14 school coordinates (longitude, latitude)
schoolNum = 0
# The initial number of student residential areas
stuCount = 90
# Maximum Genetic Algebra
maxIteration = 800
# Number of experimental runs
testTimes = 30

stuIndex = []  # Community index
stuJingdu = []  # Longitude of the community
stuWeidu = []  # Residential latitude
stuNum = []  # Number of students in the community
# Loop Read from Excel
for row in range(2, 2 + stuCount):
    stuIndex.append(int(nameSheet_stuPos["A%d" % (row)].value))
    stuJingdu.append(float(nameSheet_stuPos["C%d" % (row)].value))
    stuWeidu.append(float(nameSheet_stuPos["D%d" % (row)].value))
    stuNum.append(int(nameSheet_stuPos["E%d" % (row)].value))

studentsNum = 0
for i in range(stuCount):
    studentsNum += stuNum[i]
schoolNum = math.ceil(studentsNum / 360)
# Random interference vector
disturbStuNum = [0 for i in range(stuCount)]

# School latitude and longitude range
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
minJingdu = minJingdu - 90.0  # Revised to a distance that can be solved

# If the number of students is greater than 360, the location of the kindergarten will be recorded as one kindergarten location and constructed as appropriate, with a population of -360.
# Solution=[[[School longitude, school latitude], total number of students in the school, [Community number 1, Community number 2,..., Community number n], [Number 1, Number 2,..., Number n]] .., []]
# solution=[[temsolution, temNum, temIndexList, temNumList]]
solution = []
for i in range(stuCount):
    while stuNum[i] >= 360:
        temPos = [0.0, 0.0]
        temNum = 360
        temIndex = stuIndex[i]
        temPos[0] = stuJingdu[i]
        temPos[1] = stuWeidu[i]
        tem = []
        tem.append(temPos)  # Temp is a temporary variable for school location
        temIndexList = []
        temIndexList.append(temIndex)
        temNumList = []
        temNumList.append(temNum)
        # Join the final solution
        temsolution = []
        temsolution.append(tem)
        temsolution.append(temNum)
        temsolution.append(temIndexList)
        temsolution.append(temNumList)
        # Those that have already been determined to exceed 360 from the beginning will be directly added to the final solution
        solution.append(temsolution)
        stuNum[i] = stuNum[i] - 360

# Student latitude and longitude coordinates and number of students
# StuData=[[neighborhood number, [neighborhood longitude, neighborhood latitude], total number of people in the neighborhood] .., []]
stuData = []
for i in range(len(stuIndex)): 
    tempPos = [0.0, 0.0]
    tempPos[0] = stuJingdu[i] - 90.0
    tempPos[1] = stuWeidu[i]
    temp = []
    temp.append(stuIndex[i])
    temp.append(tempPos)
    temp.append(stuNum[i])
    stuData.append(temp)

solutSaveName = "BestSolution.xlsx"
sheetName = 'sheet1'
pathsl = solutSavePath + solutSaveName

for t in range(0, testTimes):
    print(datetime.datetime.now())
    # Generate an initial population, which means generating 100 chromosomes with 14 school positions on each chromosome
    # Popul=[[The latitude and longitude of the first school on chromosome 1, the latitude and longitude of the second school on chromosome 1 ..], . The first school latitude and longitude of chromosome n, the second school latitude and longitude of chromosome n ..]]
    popul = []
    for i in range(populNum):
        temChro = []
        for j in range(schoolNum):
            # Temporary variables for each chromosome
            ranPos = [0.0, 0.0]
            ranPos[0] = random.uniform(minJingdu, maxJingdu)
            ranPos[1] = random.uniform(minWeidu, maxWeidu)
            temChro.append(ranPos)
        popul.append(temChro)

    fitList = []
    stdList = []
    bestSolu = []
    bestGroupNum = []  # Best index used for operator selection
    process.funcFitNoSolu(stuData, popul, populNum, stuNum, fitList, stdList, bestGroupNum)
    trace = []
    trace.append(np.min(fitList))
    BESTFIT = trace[-1]  # Current optimal fitness value
    BTi = 0  # The number of times the current fitness value remains optimal
    # BT_total = 0  # The total number of times the fitness value remains optimal
    fitSaveName = str(t) + "_fitValueMatrix.xlsx"
    stdSaveName = str(t) + "_stdValueMatrix.xlsx"
    populSaveName = str(t) + "_populValue.xlsx"
    # save fit excel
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
    # save std excel
    paths = stdSavePath + stdSaveName
    wbs = openpyxl.Workbook()
    sheets = wbs.active
    sheets.title = sheetName
    sheets.cell(row=1, column=1, value="IterationTimes")
    sheets.cell(row=1, column=2, value="BestStdValues")
    sheets.cell(row=1, column=3, value="BestStdIndexs")
    sheets.cell(row=1, column=4, value="StdValues")
    wbs.save(paths)
    # Save the optimal Popul individual for each iteration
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
    Tit = [0.0, 0.0, 0.0, 0.0, 0.0]  # The total number of iterations required to update the current solution
    Ut = [1.0, 0.0, 0.0, 0.0, 0.0]
    Ait = [5.0, 5.0, 5.0, 5.0, 5.0]  # The average number of iterations for updating the solution AIT
    p = [0.2, 0.2, 0.2, 0.2, 0.2]
    thresholdIndex = np.argmin(p)
    chooseP = 0
    chooseI = 0
    IsBetterSolution = 0

    print(t)
    for iter in range(maxIteration):
        mutaPopul = []  # The mutated population
        crossPopul = [[] for i in
                      range(populNum)]  # Cross population, combined mutant population, and original population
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
        # Mutation operation is different from genetic algorithm mutation! Obtain the difference between any two individuals, multiply it with the mutation operator, and add the third individual
        for m in range(populNum):
            r1 = random.sample(range(0, populNum), 1)[0]
            while r1 == m:
                r1 = random.sample(range(0, populNum), 1)[0]
            r2 = random.sample(range(0, populNum), 1)[0]
            while r2 == m or r2 == r1:
                r2 = random.sample(range(0, populNum), 1)[0]
            r3 = random.sample(range(0, populNum), 1)[0]
            while r3 == m or r3 == r2 or r3 == r1:
                r3 = random.sample(range(0, populNum), 1)[0]
            r4 = random.sample(range(0, populNum), 1)[0]
            while r4 == m or r4 == r3 or r4 == r2 or r4 == r1:
                r4 = random.sample(range(0, populNum), 1)[0]
            r5 = random.sample(range(0, populNum), 1)[0]
            while r5 == m or r5 == r4 or r5 == r3 or r5 == r2 or r5 == r1:
                r5 = random.sample(range(0, populNum), 1)[0]
            l1 = [[0 for j in range(2)] for i in range(schoolNum)]

            for i in range(schoolNum):
                randNum = np.random.rand()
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
        # Cross operation, cross the jth dimension of all individuals
        r = random.sample(range(0, populNum), 1)[0]
        for j in range(schoolNum):  # D=10 genes
            cr = np.random.rand()  # Random numbers between 0-1, CR=0.1
            tem = []
            # The probability u [k] of cr is the jth dimension of the mutated population vec
            if cr <= CRi or j == r:
                for k in range(populNum):
                    crossPopul[k].append(mutaPopul[k][j])  # Add the jth dimension for all individuals.
            else:
                for k in range(populNum):
                    crossPopul[k].append(popul[k][j])
        # Boundary condition processing, capacity deficiency judgment
        for j in range(populNum):
            for m in range(schoolNum):
                if crossPopul[j][m][0] < minJingdu or crossPopul[j][m][0] > maxJingdu:
                    crossPopul[j][m][0] = np.random.rand() * (
                            maxJingdu - minJingdu) + minJingdu
                if crossPopul[j][m][1] < minWeidu or crossPopul[j][m][1] > maxWeidu:
                    crossPopul[j][m][1] = np.random.rand() * (maxWeidu - minWeidu) + minWeidu
        # selection operation
        crossFit = []
        crossStd = []
        process.funcFitNoSolu(stuData, crossPopul, populNum, stuNum, crossFit, crossStd, bestGroupNum)
        betterNum = 0  # The number of optimized individuals among individuals is better than Num
        for m in range(populNum):
            if crossFit[m] < fitList[m]:
                betterNum += 1
                DkG = process.computeDistance(popul[m], crossPopul[m], schoolNum)
                successTime = successTime + 1
                successSumOfDkg = successSumOfDkg + DkG
                popul[m].clear()
                popul[m] = copy.deepcopy(crossPopul[m])
            else:  # Use distance probability to determine whether to accept this unoptimized new solution
                nonbestRan = np.random.rand()
                DkG = process.computeDistance(popul[m], crossPopul[m], schoolNum)
                if nonbestRan < 0.1 and DkG < (successSumOfDkg / successTime):
                    popul[m].clear()
                    popul[m] = copy.deepcopy(crossPopul[m])
        if betterNum > 0 or iter == maxIteration - 1:
            fitList.clear()
            stdList.clear()
            if iter < maxIteration - 1:
                process.funcFitNoSolu(stuData, popul, populNum, stuNum, fitList, stdList, bestGroupNum)
            else:
                # The final iteration will definitely yield the best result, as long as we know which group in the popup has the smallest fit at this time
                process.funcFitWithSolu(stuData, popul, populNum, stuNum, fitList, stdList, pathsl, sheetName,
                                        t)
        trace.append(np.min(fitList))
        BTi += 1
        if BESTFIT != trace[-1]:
            Tit[chooseI] += BTi
            BTi = 0
            BESTFIT = trace[-1]
            IsBetterSolution = 1
            Ait[chooseI] = Tit[chooseI] / Ut[chooseI]

            temP = [0.2, 0.2, 0.2, 0.2, 0.2]
            for i in range(5):
                temP[i] = Ait[i] / (Ait[0] + Ait[1] + Ait[2] + Ait[3] + Ait[4])
            temP.sort(reverse=True)
            minmaxOrder = [0, 0, 0, 0, 0]
            temAit = copy.deepcopy(Ait)
            maxA = np.max(temAit) + 1
            for i in range(5):
                minAI = np.argmin(temAit)
                minmaxOrder[minAI] = i
                temAit[minAI] = maxA
            for i in range(5):
                p[i] = temP[minmaxOrder[i]]
