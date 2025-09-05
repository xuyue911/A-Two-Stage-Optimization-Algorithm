import time
import numpy as np
import xlwt
import math
import pandas as pd
import copy
import random

# 5047群组2014/03/03--2014/03/09来电量
#cv0 = ('0	10	35	41	71	38	49	54	61	46	36	22	31	38	11,'
#'1	6	16	38	30	23	39	29	44	39	45	24	16	10	17,'
#'2	9	20	31	44	29	28	33	36	44	24	24	27	11	12,'
#'0	3	21	39	30	36	49	45	47	55	32	25	17	13	9,'
#'1	2	22	29	35	27	31	34	38	41	29	21	15	17	17,'
#'0	12	12	22	19	18	20	21	17	20	19	13	11	13	15,'
#'2	9	9	12	17	11	7	10	15	16	9	12	7	3	9')


# 5047群组2014/03/10--2014/03/16来电量
#cv0 = ('0	4	29	43	35	28	41	43	32	43	42	26	17	14	11,'
#'1	11	21	35	30	23	18	33	36	33	29	20	20	19	19,'
#'1	2	29	29	45	13	19	32	27	29	30	21	20	13	9,'
#'0	4	18	25	35	30	29	44	35	26	21	14	15	12	6,'
#'0	4	22	32	34	18	35	35	37	34	30	18	14	27	5,'
#'1	4	16	12	27	25	18	15	17	12	18	6	12	10	12,'
#'0	2	6	10	14	14	14	11	14	7	6	7	6	5	12')


# 5047群组2014/03/17--2014/03/23来电量
#cv0 = ('1	3	16	47	45	36	35	31	36	31	28	19	12	19	9,'
#'2	10	18	37	29	23	38	35	37	38	29	18	16	26	14,'
#'4	5	25	33	34	20	21	31	32	32	30	28	24	13	11,'
#'2	10	15	27	29	21	20	25	23	13	19	12	16	13	8,'
#'0	4	23	27	19	14	26	20	21	41	20	15	17	10	10,'
#'2	5	10	18	11	14	25	20	11	19	18	15	9	10	6,'
#'1	7	5	6	10	14	6	9	10	10	9	4	7	4	7')


# 5047群组2014/03/17--2014/03/23来电量*1.5
cv0 = ('2 	5 	24 	71 	68 	54 	53 	47 	54 	47 	42 	29 	18 	29 	14,' 
'3 	15 	27 	56 	44 	35 	57 	53 	56 	57 	44 	27 	24 	39 	21,' 
'6 	8 	38 	50 	51 	30 	32 	47 	48 	48 	45 	42 	36 	20 	17,' 
'3 	15 	23 	41 	44 	32 	30 	38 	35 	20 	29 	18 	24 	20 	12,' 
'0 	6 	35 	41 	29 	21 	39 	30 	32 	62 	30 	23 	26 	15 	15,' 
'3 	8 	15 	27 	17 	21 	38 	30 	17 	29 	27 	23 	14 	15 	9,' 
'2 	11 	8 	9 	15 	21 	9 	14 	15 	15 	14 	6 	11 	6 	11')


def cvzh(x): # 将cv0转化为列表
    cv = list(x)
    for i in range(len(cv)-1):
        if cv[i] == '	' or cv[i] == ' ':
            cv[i] = 'a'
    cv.append('a')
#    print(cv)
    b = []
    b.append([])
    j = 0
    k = 0
    c = []
    for i in range(len(cv)):
        if cv[i] != 'a' and (cv[i] != ','):
            k += 1
            c.append(cv[i])
            continue
        if cv[i] == 'a' or cv[i] == ',':
            if c != []:
                d = 0
                for q in range(k):
                    d += (10**(k-q-1))*int(c[q])
                b[j].append(d)
                c = []
                k = 0
        if cv[i] == ',':
            j += 1
            b.append([])
            c = []
            k = 0    
    return(b)



cv = cvzh(cv0) #将cv0转化为来电量列表,cv为7行15列的列表
print(cv)


def data_write(file_path, datas):
    f = xlwt.Workbook()
    sheet1 = f.add_sheet(u'sheet1',cell_overwrite_ok=True) #创建sheet  
    #将数据写入第 i 行，第 j 列
    i = 0
    for data in datas:
        for j in range(len(data)):
            sheet1.write(i,j,str(data[j])) ##这里因为读取的时候报错，将其强制转化为字符串形式（可以去掉str()）
        i = i + 1       
    f.save(file_path) #保存文件


#data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/周内各时段来电量.xls', cv)
     
        
def minstaffing(x): #x为某天某时段的来电量，若每天各时段服务水平要求不小于50%,输出结果为 (该天该区段最少的人力需求，该需求下的服务水平)
    lambda0 = x #该天某时段来电量
    if x == 0:
        s = 0
        br = 0
        l = 1
    if x > 0:
        lambda1 = lambda0/3600 ##该天该时段每秒来电量
        h = 196.41 #每通电话平均处理时长（秒）
        b = 135.8176 #平均耐心时间(秒)
        #s = math.ceil(lambda1*h)-1 #该天该时段需要的最少的员工-1
        s = 0 #################从第0号员工开始+1试,可修改
        l = 0
        while l < 0.5: ###############################################################这是最低服务水平，可修改
            s += 1
        ##################若不规定服务水平必须是30秒内接通80%，那么以上三行(12-14行)可以删掉，下面代码取消缩进######
            p = [1 for i in range(s+1)] #近似概率列表
            for i in range(s-1,-1,-1):
            #    print(i)
                p[i] = (i+1)*p[i+1]/(lambda1*h)
        #    print(p)    
            c = 0
            for i in range(len(p)):
            #    print(i)
                c += p[i]
        #    print(c)
            n = s
            ru = (lambda1*h)/s
        #    print(ru)
            
            while ru*p[n] > (1-ru)*c*0.00001:
            #    print("当n=%d时前者%f大于后者%f"%(n,ru*p[n],(1-ru)*c*0.00001))
                n = n+1
            #    print("n变为%d"%(n))   
                ru = lambda1/((s/h)+(n-s)/b)
            #    print("ru变为%f"%(ru))
                p.append(ru*p[n-1])
            #    print("p变为")
            #    print(p)
                c += p[n]
            #    print("c变为")
            #    print(c)
            
            for i in range(len(p)):
                p[i] = p[i]/c #经过截断处理归一后的概率
            #print(p)
                
            q = 0 #排队长
            for i in range(s+1,len(p)):
                q += (i-s)*p[i]
        #    print(q) 
            
            br = q/(b*lambda1) #弃话率
        #    print(br)
            
            ###接下来是计算当安排员工s名的服务水平
            d = p[s]
            f = 1
            g = 1
            for i in range(s+1,len(p)):
                g = g*((s*b/h)+i-s-1)*(1-math.exp(-30/b))/(i-s)
                f += g
                d += f*p[i]  
            l = (1-d*math.exp(-s*30/h))*(1-br)
    #        print("当员工数量为%d时，弃话率为%f,服务水平为%f"%(s,br,l)) 
    return(s,l)
        


minstaffinglist = [] #各天各区段在最低服务水平下所需要的最少的员工列表，7行15列
minsllist = [] #各天各区段在最低服务水平下所需要的最少的员工所对应的服务水平，7行15列
for day in range(len(cv)):
    minstaffinglist.append([])
    minsllist.append([])
    for interval in range(len(cv[0])):
        a = cv[day][interval]
        b = minstaffing(a)
        minstaffinglist[day].append(b[0])
        minsllist[day].append(b[1])

#print("各天各时段在最低服务水平下所需要的最少员工列表",minstaffinglist)
#print("各天各时段在最低服务水平下所需要的最少的员工所对应的服务水平列表",minsllist)

#data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/周内各时段服务水平(大于50%).xls',minsllist)


def totalcall(x): #x为来电量列表（7行15列）,输出周内来电量的加总
    a = 0
    for i in range(len(x)):
        for j in range(len(x[0])):
            a += x[i][j]
    return a

def globalsl(x): ###x为7行15列的服务水平列表，输出改服务水平列表对应的全局服务水平   
    a = 0 ##周内30秒内的接通总量
    for i in range(len(x)):
        for j in range(len(x[0])):
            a += x[i][j]*cv[i][j]
    b = totalcall(cv)
    c = a/b  
    return c



totalcv = totalcall(cv)
#print("周内来电量的加总",totalcv)

globalsl_0 = globalsl(minsllist)

#print("周内全局服务水平",globalsl_0) #各天各时段在最低服务水平下对应的全局服务水平



cover = [
[1,1,1,1,1,0,1,1,1,0,0,0,0,0,0],
[0,1,1,1,1,0,1,1,1,1,0,0,0,0,0],
[0,0,1,1,1,1,0,1,1,1,1,0,0,0,0],
[0,0,0,1,1,1,0,1,1,1,1,1,0,0,0],
[0,0,0,0,1,1,1,1,1,0,1,1,1,0,0],
[0,0,0,0,0,1,1,1,1,0,1,1,1,1,0],
[0,0,0,0,0,0,1,1,1,1,0,1,1,1,1],
[0,0,1,1,1,1,0,0,0,0,1,1,1,1,0],
[0,0,1,1,1,1,0,0,0,0,0,1,1,1,1],
[0,0,1,1,1,0,0,0,0,1,1,1,1,1,0],
[0,0,1,1,1,0,0,0,0,0,1,1,1,1,1]] ###各班次的时段覆盖情况，11行15列



def selecttwodays(): #随机生成两个不相等的[0,6]的整数列表，分别代表周内休息的两天
    a = []
    b = np.random.randint(0,7) #随机生成大于等于0小于7的整数
    a.append(b)
    c = np.random.randint(0,7) #随机生成大于等于0小于7的整数
    while b == c:
        c = np.random.randint(0,7) #随机生成大于等于0小于7的整数
    a.append(c)
    return a 
        
    

def minstaffinguncovered(x): #判断周内各时段最少的人力需求(x,此处一般指minstaffinglist0)有没有被完全覆盖，如果完全覆盖则为0，否则大于0
    a = 0
    for i in range(len(x)):
        for j in range(len(x[0])):
            if x[i][j] > 0:
                a += 1
    return a


def yxcover(x,y,z): #x为班次，y为休假列表，z为当前周内各时段最少的人力需求覆盖情况，看该方案是否能够有效覆盖 尚未覆盖完全的 周内各时段最少的人力需求,如果可以有效覆盖则为大于0，否则等于0
    a = 0
    for i in range(len(cv)):
        if i != y[0] and i != y[1]:
            for j in range(len(cv[0])):
                if cover[x][j] == 1 and z[i][j] > 0:
                    a += 1
    return a


    

def updateminstaffinguncovered(x,y,z):#x为班次，y为休假列表，z为当前周内各时段最少的人力需求覆盖情况，更新周内各时段最少的人力需求覆盖情况(x,此处一般指minstaffinglist0),这都是基于yxcover(selectshift,selectoffdays,minstaffinglist0)>0的前提下 
    for i in range(len(cv)):
            if i != y[0] and i != y[1]:
                for j in range(len(cv[0])):
                    if cover[x][j] == 1:
                        z[i][j] -= 1
    return z







def schemezh(x): #x为排班方案(此处特指scheme,行为员工编号，列为日期编号，值为班次编号，其中-1为在该天不上班),将scheme转化为周内每天各个时段的人力供给
    a = []
    for i in range(len(x[0])):#日期
        a.append([0 for z in range(len(cv[0]))])
        for k in range(len(x)): #员工编号
            if x[k][i] != -1:
                b = x[k][i]
                for j in range(len(cv[0])):#区段                   
                    if cover[b][j] == 1:
                        a[i][j] += 1
    return a


def staffing(x,y): #x为某天某时段的来电量,y为安排的人力,输出结果为该人力下的服务水平
    lambda0 = x #该天某时段来电量
    if x == 0:
        s = y
        br = 0
        l = 1
    if x > 0:
        lambda1 = lambda0/3600 ##该天该时段每秒来电量
        h = 196.41 #每通电话平均处理时长（秒）
        b = 135.8176 #平均耐心时间(秒)
        #s = math.ceil(lambda1*h)-1 #该天该时段需要的最少的员工-1
        s = y #################若服务员工有y名
        p = [1 for i in range(s+1)] #近似概率列表
        for i in range(s-1,-1,-1):
        #    print(i)
            p[i] = (i+1)*p[i+1]/(lambda1*h)
    #    print(p)    
        c = 0
        for i in range(len(p)):
        #    print(i)
            c += p[i]
    #    print(c)
        n = s
        ru = (lambda1*h)/s
    #    print(ru)
        
        while ru*p[n] > (1-ru)*c*0.00001:
        #    print("当n=%d时前者%f大于后者%f"%(n,ru*p[n],(1-ru)*c*0.00001))
            n = n+1
        #    print("n变为%d"%(n))   
            ru = lambda1/((s/h)+(n-s)/b)
        #    print("ru变为%f"%(ru))
            p.append(ru*p[n-1])
        #    print("p变为")
        #    print(p)
            c += p[n]
        #    print("c变为")
        #    print(c)
        
        for i in range(len(p)):
            p[i] = p[i]/c #经过截断处理归一后的概率
        #print(p)
            
        q = 0 #排队长
        for i in range(s+1,len(p)):
            q += (i-s)*p[i]
    #    print(q) 
        
        br = q/(b*lambda1) #弃话率
    #    print(br)
        
        ###接下来是计算当安排员工s名的服务水平
        d = p[s]
        f = 1
        g = 1
        for i in range(s+1,len(p)):
            g = g*((s*b/h)+i-s-1)*(1-math.exp(-30/b))/(i-s)
            f += g
            d += f*p[i]  
        l = (1-d*math.exp(-s*30/h))*(1-br)
#        print("当员工数量为%d时，弃话率为%f,服务水平为%f"%(s,br,l)) 
    return l                      

#################################################################初始解的生成###########################################
def sl(x,y): #x为周内来电量（7行15列）,y为每天各个时段的人力供给；输出在该人力供给下，每天各时段的服务水平列表
    a = []
    for i in range(len(x)):
        a.append([])
        for j in range(len(x[0])):
            a[i].append(staffing(x[i][j],y[i][j]))
    return a
    




schemedict = {} #排班方案 字典
staffnumberdict = {} #排班方案所对应的用工人数 字典
minstaffing0dict = {} #排班方案所对应的每天各区段最少人力需求覆盖情况 字典
staffingdict = {} #排班方案所对应的每天各时段的人力供给 字典
sldict = {} #排班方案所对应的每天各时段的服务水平 字典
globalsl0dict = {} #排班方案所对应的全局服务水平 字典

N = 30 #食物源个数---------------------可改

for sn in range(N):
    minstaffinglist0 = copy.deepcopy(minstaffinglist) ###接下来对minstaffinglist0进行操作      
    scheme = [] #周内排班方案列表，行为员工编号，列为日期编号
    staffnumber = 0
    while (minstaffinguncovered(minstaffinglist0) > 0):
        selectshift = np.random.randint(0,11) #随机生成一个大于等于0小于11的整数
    #    print('选择的班次是:',selectshift)
        selectoffdays = selecttwodays() #随机生成两个不相等的[0,6]的整数列表
    #    print('选择的两天休假列表是:',selectoffdays)
        if yxcover(selectshift,selectoffdays,minstaffinglist0) > 0:
    #        print('接下来是%d号员工的指派方案'%(staffnumber))
            minstaffinglist0 = updateminstaffinguncovered(selectshift,selectoffdays,minstaffinglist0)        
            scheme.append([])
            for day in range(len(cv)):
                if day != selectoffdays[0] and day != selectoffdays[1]:
                    scheme[staffnumber].append(selectshift)
                if day == selectoffdays[0] or day == selectoffdays[1]:
                    scheme[staffnumber].append(-1)
    #        print(scheme[staffnumber])       
    #        print('指派后的最低人力需求覆盖情况为',minstaffinglist0)
            staffnumber += 1

    schemedict[sn] = scheme #排班方案 字典
    staffnumberdict[sn] = staffnumber #排班方案所对应的用工人数 字典
    minstaffing0dict[sn] = minstaffinglist0 #排班方案所对应的每天各区段最少人力需求覆盖情况 字典

    
    staffinglist = schemezh(scheme) #排班方案scheme所对应的每天各个时段的人力供给
    
    staffingdict[sn] = staffinglist #排班方案所对应的每天各时段的人力供给 字典
    
                          
    sllist = sl(cv,staffinglist)
#    print(sllist)
            
    sldict[sn] = sllist  #排班方案所对应的每天各时段的服务水平 字典
    
    globalsl0 = globalsl(sllist) #服务水平列表sllist对应的全局服务水平  
          
    globalsl0dict[sn] = globalsl0 #排班方案所对应的全局服务水平 字典                 
 


def check():#看生成的N个蜜源的 每天各个时段的最少人力需求覆盖情况 和 排班方案所对应的每天各时段的人力供给 是否匹配，若匹配为0，否则为1
    c = 0            
    for k in range(N):
#        print(k)
        a = minstaffing0dict[k]
        b = staffingdict[k]
        for i in range(len(cv)):
            for j in range(len(cv[0])):
                if a[i][j] != minstaffinglist[i][j] - b[i][j]:
                    c = 1
    return c

print(check())
            
print("生成初始解结束!!!!!!!!!!!!!!!!!!!!!!!!!") 


         
#data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/每天各时段最少人力需求(大于50%).xls',minstaffinglist)
#data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/scheme周方案.xls',schemedict[6])
#data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/scheme对应的每天各时段最少需求覆盖情况.xls',minstaffing0dict[6])                
#data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/scheme对应的每天各时段的人力供给.xls',staffingdict[6]) 
#data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/scheme对应的每天各时段的服务水平.xls',sldict[6])     

schemedict0 = copy.deepcopy(schemedict) #排班方案 字典
staffnumberdict0 = copy.deepcopy(staffnumberdict) #排班方案所对应的用工人数 字典
minstaffing0dict0 = copy.deepcopy(minstaffing0dict) #排班方案所对应的每天各区段最少人力需求覆盖情况 字典
staffingdict0 = copy.deepcopy(staffingdict) #排班方案所对应的每天各时段的人力供给 字典      
sldict0 = copy.deepcopy(sldict)  #排班方案所对应的每天各时段的服务水平 字典    
globalsl0dict0 = copy.deepcopy(globalsl0dict) #排班方案所对应的全局服务水平 字典 








    
######################################################接下来是操作算子的设计###################################################      
schemedict = copy.deepcopy(schemedict0) #排班方案 字典
staffnumberdict = copy.deepcopy(staffnumberdict0) #排班方案所对应的用工人数 字典
minstaffing0dict = copy.deepcopy(minstaffing0dict0) #排班方案所对应的每天各区段最少人力需求覆盖情况 字典
staffingdict = copy.deepcopy(staffingdict0) #排班方案所对应的每天各时段的人力供给 字典      
sldict = copy.deepcopy(sldict0)  #排班方案所对应的每天各时段的服务水平 字典    
globalsl0dict = copy.deepcopy(globalsl0dict0) #排班方案所对应的全局服务水平 字典 



def delectcheck(x,y,z):#判断在x天，如果将班次y去除，对于最小需求覆盖情况是否会出现没有完全覆盖的情况。如果有，则返回值大于0；否则为0
    a = 0
    for i in range(len(cover[0])):
        if cover[y][i] == 1 and z[x][i] == 0:
            a += 1
    return a
    

def updateminstaffing(x,y,z):#在x天，去除班次y,更新最小需求覆盖z;输出z
    for i in range(len(cover[0])):
        if cover[y][i] == 1:
            z[x][i] += 1
    return z

def updateminstaffing1(x,y,z):#在x天，增加班次y,更新最小需求覆盖z;输出z
    for i in range(len(cover[0])):
        if cover[y][i] == 1:
            z[x][i] -= 1
    return z


def schemeadjust(x):#x为排班方案,去除周内没有任何排班的员工，输出删除这些员工后的排班方案
    a = []
    for i in range(len(x)):
        b = 0
        for j in range(len(x[0])):
            if x[i][j] == -1:
                b += 1
        if b == 7:
            a.append(i)
    while a != []:
#        print("可以删除员工的集合为:",a)
        c = a[0]
#        print("先删除%d号员工"%(c))
        del x[c]
        a = []
        for i in range(len(x)):
            b = 0
            for j in range(len(x[0])):
                if x[i][j] == -1:
                    b += 1
            if b == 7:
                a.append(i)
    return x


def lowattend(x):##x为排班方案(行为员工编号，列为日期)；输出周内低勤员工的编号集合（周内上班天数小于5天）
    a = []
    for i in range(len(x)):
        b = 0
        for j in range(len(x[0])):
            if x[i][j] != -1:
                b += 1
        if b < 5:
            a.append(i)
    return a


def shiftnum(x,y):###x为排班方案，y为员工编号，输出该员工周内所值班次
    z = -1
    for i in range(len(x[0])):
        if x[y][i] != -1:
            z = x[y][i]
            break
    return z

     

def lowattennonwork(x,y):##x为排班方案(行为员工编号，列为日期)；y为日期编号，输出周内低勤且在该天不上班的员工编号集合（周内上班天数小于5天）
    a = []
    for i in range(len(x)):
        b = 0
        for j in range(len(x[0])):
            if x[i][j] != -1:
                b += 1
        if b < 5:
            a.append(i)
    b = copy.deepcopy(a)
    for i in a:
        if x[i][y] != -1:
            b.remove(i)
    return b
    


def pdshftkz(x,y,z0,z1): ##x为需求覆盖情况，y为日期编号，判断班次z0是否可以转化为班次z1(不违背需求覆盖),若可以则输出0；否则输出大于0
    a = 0
    for i in range(len(x[0])):
        if cover[z0][i] == 1 and cover[z1][i] == 0 and x[y][i] == 0:
            a += 1
    return a
            
        
    

def fullattend(x): ##x为排班方案，行为员工编号，列为日期；输出周内全勤员工的编号集合（周内上班天数等于5天）
    a = []
    for i in range(len(x)):
        b = 0
        for j in range(len(x[0])):
            if x[i][j] != -1:
                b += 1
        if b == 5:
            a.append(i)
    return a


def minmaxp(x): ####x为最小需求覆盖情况，输出周内冗余最多和最少的区段
    a = []
    for i in range(len(x[0])):
        b = 0
        for j in range(len(x)):
            b -= x[j][i]
        a.append(b)
#    print("各时段冗余为",a)
    c = a[0]
    c1 = 0
    d = a[0]
    d1 = 0
    for i in range(len(a)):
        if a[i] <= c:
            c = a[i] ##冗余最小
            c1 = i
        if a[i] >= d:
            d = a[i] ##冗余最大
            d1 = i
    return [c1,d1]
        
    
def shiftperiod(x): #x为区段编号，输出能够覆盖该区段的班次编号集合
    a = []
    for i in range(len(cover)):
        if cover[i][x] == 1:
            a.append(i)
    return a


def workshift(x): #x为排班方案，输出该方案员工涉及到的班次集合
    a = []
    for i in range(len(x)):
        for j in range(len(x[0])):
            if x[i][j] != -1:
                a.append(x[i][j])
#    print(a)
    a = list(set(a))
    return a
        


def jiaoji(x,y): ##x,y为两个列表，输出两个列表的交集
    a = []
    for i in x:
        if i in y:
            a.append(i)
    return a             


def shiftemployee(x,y): #x为排班方案,y班次编号，输出排班方案中当值该班次的员工编号
    a = []
    for i in range(len(x)):
        for j in range(len(x[0])):
            if x[i][j] == y:
                a.append(i)
                break
    return a 


first_time = time.time()
nonopt = [0 for i in range(N)]
iteration = 0
zuizhongobj = 100000000
reciterationobj = []
reciterationbestglobalsl0 = []
nonoptiteration = 0


while (time.time() - first_time <= 90):
    print("接下来是%d号迭代"%(iteration))
############################################下面是employed stage阶段####################################################
    for sn in range(N):
        
        scheme = copy.deepcopy(schemedict[sn]) ###排班方案scheme
        staffnumber = copy.deepcopy(staffnumberdict[sn]) ####排班方案scheme对应的员工数量
        minstaffinglist0 = copy.deepcopy(minstaffing0dict[sn]) ####排班方案scheme所对应的每天各时段最少需求覆盖情况
        staffinglist = copy.deepcopy(staffingdict[sn])  ##排班方案scheme所对应的每天各时段的人力供给
        sllist = copy.deepcopy(sldict[sn]) ##排班方案scheme所对应的每天各时段的服务水平
        globalsl0 = copy.deepcopy(globalsl0dict[sn]) ###排班方案对应的全局服务水平
        oper = np.random.choice([0,1,2,3]) ###随机选择0-3中间的任意整数        
        
    ###########################接下来是redundancy removal邻域结构#######################
    ##对于每一天，遍历所有员工，若该员工在该天可以不上班，则让其在该天不上班，然后更新需求覆盖情况和服务水平##############
        if oper == 0:
#            print("接下来是emloyed bee对%d号蜜源进行%d号操作"%(sn,oper))
            judge = 0
            for day in range(len(scheme[0])):
        #        print("接下来是第%d天进行冗余去除"%(day))
                empnumsj = [i for i in range(len(scheme))]#---------员工编号
                random.shuffle(empnumsj)#随机将员工编号打乱  
        #        print("该天依次进行冗余删除的员工编号为",empnumsj)
                for employee in empnumsj:
        #            print("接下来是对第%d号员工进行冗余去除"%(employee))
                    if scheme[employee][day] != -1:###该员工在该天上班的班次编号
        #                print("在该天去除班次%d会带来%d个时段的最小需求没有被完全覆盖"%(scheme[employee][day],delectcheck(day,scheme[employee][day],minstaffinglist0)))
                        if delectcheck(day,scheme[employee][day],minstaffinglist0) == 0:
                            updateminstaffing(day,scheme[employee][day],minstaffinglist0) #更新排班方案scheme0所对应的每天各时段最少需求覆盖情况
        #                    print("去除该冗余后得到的最小需求覆盖情况为",minstaffinglist0)
                            scheme[employee][day] = -1 #让该员工在该天不上班
        #                    print("去除该冗余后得到的排班方案为",scheme)                    
                            judge = 1
            if judge == 1:       
                scheme = schemeadjust(scheme)
        #        print("调整之后的排班方案为",scheme)
                schemedict[sn] = copy.deepcopy(scheme)
                staffnumber = len(scheme)
                staffnumberdict[sn] = copy.deepcopy(staffnumber)
                minstaffing0dict[sn] = copy.deepcopy(minstaffinglist0)
                staffinglist = schemezh(scheme) #排班方案scheme所对应的每天各个时段的人力供给
                staffingdict[sn] = copy.deepcopy(staffinglist)        
                sllist = sl(cv,staffinglist)
                sldict[sn] = copy.deepcopy(sllist)
                globalsl0 = globalsl(sllist)
                globalsl0dict[sn] = copy.deepcopy(globalsl0)
                nonopt[sn] = 0
            if judge == 0:
                nonopt[sn] += 1
            if check() != 0:
                print("第%d号操作有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"%(oper))
                            
                          
        ###########################接下来是shift fusion邻域结构####################### 
        ##########选取一个周内低出勤的员工，依次每天和另外一个低出勤且该天不上班的员工进行融合（直到找到一个不会影响到最小覆盖需求的员工为止）##              
        if oper == 1:
#            print("接下来是emloyed bee对%d号蜜源进行%d号操作"%(sn,oper))
            judge = 0
            if lowattend(scheme) != []:
                e0 = np.random.choice(lowattend(scheme))
                s0 = shiftnum(scheme,e0)
        #        print("选出的低勤员工编号为%d,所值班次为%d"%(e0,s0))       
                for day in range(len(scheme[0])):
                    if scheme[e0][day] != -1:
        #                print("接下来尝试进行第%d天的班次融合"%(day))
                        empnumsj = lowattennonwork(scheme,day)
                        random.shuffle(empnumsj)
        #                print("依次尝试将以下低出勤且在该天不上班的员工和该班次进行融合",empnumsj)
                        for e1 in empnumsj:
                            s1 = shiftnum(scheme,e1)
        #                    print("接下来是低出勤且在该天不上班的员工编号%d,所值班次%d尝试进行融合"%(e1,s1))
        #                    print("若%d天将班次%d转化为%d,有%d个区段会违背最小人力需求覆盖"%(day,s0,s1,pdshftkz(minstaffinglist0,day,s0,s1)))
                            if pdshftkz(minstaffinglist0,day,s0,s1) == 0:
                                scheme[e0][day] = -1
                                scheme[e1][day] = s1
        #                        print("班次融合后得到的排班方案为",scheme)
                                updateminstaffing(day,s0,minstaffinglist0)
                                updateminstaffing1(day,s1,minstaffinglist0)
        #                        print("班次融合后得到的最小需求覆盖情况为",minstaffinglist0)
                                judge = 1
                                break
            if judge == 1:       
                scheme = schemeadjust(scheme)
        #        print("调整之后的排班方案为",scheme)
                schemedict[sn] = copy.deepcopy(scheme)
                staffnumber = len(scheme)
                staffnumberdict[sn] = copy.deepcopy(staffnumber)
                minstaffing0dict[sn] = copy.deepcopy(minstaffinglist0)
                staffinglist = schemezh(scheme) #排班方案scheme所对应的每天各个时段的人力供给
                staffingdict[sn] = copy.deepcopy(staffinglist)        
                sllist = sl(cv,staffinglist)
                sldict[sn] = copy.deepcopy(sllist)
                globalsl0 = globalsl(sllist)
                globalsl0dict[sn] = copy.deepcopy(globalsl0)
                nonopt[sn] = 0                    
            if judge == 0:
                nonopt[sn] += 1    
            if check() != 0:
                print("第%d号操作有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"%(oper))        
        
        ###########################接下来是redundancy balance邻域结构#################
        ########先找出周内方案冗余最多和最少的区段p0,p1;找出周内员工e0当值班次s0(需要覆盖区段p0);随机选出班次s1(需要覆盖区段p1);依次看员工e0
        ########当值s0是否可以转化为s1,若全部可以，则将s0转化为s1;否则，对于周内出勤s1且不满勤的员工，安排他们上班
        if oper == 2:
#            print("接下来是emloyed bee对%d号蜜源进行%d号操作"%(sn,oper))
            judge = 0    
            minmaxplist = minmaxp(minstaffinglist0)
            p0 = minmaxplist[1] ##冗余最多的区段
        #    print("冗余最多的区段为",p0)
            p1 = minmaxplist[0] ##冗余最少的区段
        #    print("冗余最少的区段为",p1)
            kxshift1 = shiftperiod(p1) ##能够覆盖冗余最少的区段的班次集合
        #    print("能够覆盖冗余最少区段的班次集合为",kxshift1)
            s1 = np.random.choice(kxshift1)
        #    print("挑出的覆盖冗余最少区段的班次为",s1)
            kxshift0 = shiftperiod(p0) ##能够覆盖冗余最多的区段的班次集合
        #    print("能够覆盖冗余最多区段的班次集合为",kxshift0)
            workshifts = workshift(scheme)
        #    print("周内涉及到的班次集合为",workshifts)
            kxshift0 = jiaoji(kxshift0,workshifts)
        #    print("能够覆盖冗余最多区段且周内方案涉及到的班次集合为",kxshift0)
            s0 = np.random.choice(kxshift0)
        #    print("挑出的覆盖冗余最多区段的班次为",s0)
            e0 = np.random.choice(shiftemployee(scheme,s0))
        #    print("挑出当值该班次的员工编号",e0)
            
            workingdays = 0
            for day in range(len(scheme[0])):
                if scheme[e0][day] != -1:
                    workingdays += 1
        #    print("员工%d周内上班天数为%d"%(e0,workingdays))       
            khdays = 0
            for day in range(len(scheme[0])):
                if scheme[e0][day] != -1:
        #            print("若%d天将班次%d转化为%d,有%d个区段会违背最小人力需求覆盖"%(day,s0,s1,pdshftkz(minstaffinglist0,day,s0,s1)))
                    if pdshftkz(minstaffinglist0,day,s0,s1) == 0:
                        khdays += 1
        #    print("员工%d周内班次%d可换成班次%d的上班天数为%d"%(e0,s0,s1,khdays))
            
            if workingdays == khdays:
                for day in range(len(scheme[0])):
                    if scheme[e0][day] != -1: 
                        scheme[e0][day] = s1
        #                print("冗余均衡后得到的排班方案为",scheme)
                        updateminstaffing(day,s0,minstaffinglist0)
                        updateminstaffing1(day,s1,minstaffinglist0)
        #                print("冗余均衡后得到的最小需求覆盖情况为",minstaffinglist0)
                        judge = 1
         
            if workingdays != khdays:
                if shiftemployee(scheme,s1) != []:
                    for day in range(len(scheme[0])):
                        if scheme[e0][day] != -1:
        #                    print("接下来进行第%d天的班次添加"%(day))
                            kxe1 = jiaoji(shiftemployee(scheme,s1),lowattennonwork(scheme,day))
        #                    print("周内当值班次%d且在该天不上班的员工集合为"%(s1),kxe1)
                            if  kxe1 != []:
                                e1 = np.random.choice(kxe1)
        #                        print("选出的周内当值班次%d且在该天不上班的员工为"%(s1),e1)
                                scheme[e1][day] = s1
        #                        print("冗余均衡后得到的排班方案为",scheme)
                                updateminstaffing1(day,s1,minstaffinglist0)
        #                        print("冗余均衡后得到的最小需求覆盖情况为",minstaffinglist0)
                                judge = 1                        
                                
            if judge == 1:       
                scheme = schemeadjust(scheme)
        #        print("调整之后的排班方案为",scheme)
                schemedict[sn] = copy.deepcopy(scheme)
                staffnumber = len(scheme)
                staffnumberdict[sn] = copy.deepcopy(staffnumber)
                minstaffing0dict[sn] = copy.deepcopy(minstaffinglist0)
                staffinglist = schemezh(scheme) #排班方案scheme所对应的每天各个时段的人力供给
                staffingdict[sn] = copy.deepcopy(staffinglist)        
                sllist = sl(cv,staffinglist)
                sldict[sn] = copy.deepcopy(sllist)
                globalsl0 = globalsl(sllist)
                globalsl0dict[sn] = copy.deepcopy(globalsl0)
                nonopt[sn] = 0                     
            if judge == 0:
                nonopt[sn] += 1                        
            if check() != 0:
                print("第%d号操作有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"%(oper))
                               
        ###########################接下来是shift split邻域结构####################### 
        ##########选取一个周内全出勤的员工，依次每天和另外一个低出勤且该天不上班的员工进行融合（直到找到一个不会影响到最小覆盖需求的员工为止）##              
        if oper == 3: 
#            print("接下来是emloyed bee对%d号蜜源进行%d号操作"%(sn,oper))                   
            judge = 0
            if fullattend(scheme) != []:
                e0 = np.random.choice(fullattend(scheme))
                s0 = shiftnum(scheme,e0)
    #            print("选出的全勤员工编号为%d,所值班次为%d"%(e0,s0))       
                for day in range(len(scheme[0])):
                    if scheme[e0][day] != -1:
    #                    print("接下来尝试进行第%d天的班次分解"%(day))
                        empnumsj = lowattennonwork(scheme,day)
                        random.shuffle(empnumsj)
    #                    print("依次尝试将以下低出勤且在该天不上班的员工和该班次进行融合",empnumsj)
                        for e1 in empnumsj:
                            s1 = shiftnum(scheme,e1)
    #                        print("接下来是低出勤且在该天不上班的员工编号%d,所值班次%d尝试进行融合"%(e1,s1))
    #                        print("若%d天将班次%d转化为%d,有%d个区段会违背最小人力需求覆盖"%(day,s0,s1,pdshftkz(minstaffinglist0,day,s0,s1)))
                            if pdshftkz(minstaffinglist0,day,s0,s1) == 0:
                                scheme[e0][day] = -1
                                scheme[e1][day] = s1
    #                            print("班次分解后得到的排班方案为",scheme)
                                updateminstaffing(day,s0,minstaffinglist0)
                                updateminstaffing1(day,s1,minstaffinglist0)
    #                            print("班次分解后得到的最小需求覆盖情况为",minstaffinglist0)
                                judge = 1
                                break
            if judge == 1:       
                scheme = schemeadjust(scheme)
        #        print("调整之后的排班方案为",scheme)
                schemedict[sn] = copy.deepcopy(scheme)
                staffnumber = len(scheme)
                staffnumberdict[sn] = copy.deepcopy(staffnumber)
                minstaffing0dict[sn] = copy.deepcopy(minstaffinglist0)
                staffinglist = schemezh(scheme) #排班方案scheme所对应的每天各个时段的人力供给
                staffingdict[sn] = copy.deepcopy(staffinglist)        
                sllist = sl(cv,staffinglist)
                sldict[sn] = copy.deepcopy(sllist)
                globalsl0 = globalsl(sllist)
                globalsl0dict[sn] = copy.deepcopy(globalsl0)
                nonopt[sn] = 0                      
            if judge == 0:
                nonopt[sn] += 1                
            if check() != 0:
                print("第%d号操作有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"%(oper))

############################################下面是onlooker stage阶段####################################################
    for sn in range(N):
        ####################################轮盘赌############################
        zz = 10000
        
        for i in range(N):
            if staffnumberdict[i] <= zz:
                zz = staffnumberdict[i]
        
#        print(zz)
        
        fit = []
        for i in range(N):
            fit.append(round((1/(1+staffnumberdict[i]-zz)),2))
#        print(fit)
        
        
        
        sum0 = 0
        for i in range(N):
            sum0 += fit[i]
        
#        print(sum0)
        
        prob = []
        for i in range(N):
            prob.append(round(fit[i]/sum0,3))
#        print(prob)
        
        
        for i in range(1,N):
            prob[i] += prob[i-1]
            
    #    print(prob)
      
        random01 = random.random()
    
        #######选择蜜源#######
        if random01 <= prob[0]:
            selectn = 0
        else:
            for i in range(1,N):
                if (random01 > prob[i-1]) and (random01 <= prob[i]):
                    selectn = i        
                
        
        ########选择操作算子#######
        oper = np.random.choice([0,1,2,3])

        scheme = copy.deepcopy(schemedict[selectn]) ###排班方案scheme
        staffnumber = copy.deepcopy(staffnumberdict[selectn]) ####排班方案scheme对应的员工数量
        minstaffinglist0 = copy.deepcopy(minstaffing0dict[selectn]) ####排班方案scheme所对应的每天各时段最少需求覆盖情况
        staffinglist = copy.deepcopy(staffingdict[selectn])  ##排班方案scheme所对应的每天各时段的人力供给
        sllist = copy.deepcopy(sldict[selectn]) ##排班方案scheme所对应的每天各时段的服务水平
        globalsl0 = copy.deepcopy(globalsl0dict[selectn]) ###排班方案对应的全局服务水平
        oper = np.random.choice([0,1,2,3]) ###随机选择0-3中间的任意整数        
        
    ###########################接下来是redundancy removal邻域结构#######################
    ##对于每一天，遍历所有员工，若该员工在该天可以不上班，则让其在该天不上班，然后更新需求覆盖情况和服务水平##############
        if oper == 0:
#            print("接下来是onlooker bee对%d号蜜源进行%d号操作"%(selectn,oper))            
            judge = 0
            for day in range(len(scheme[0])):
        #        print("接下来是第%d天进行冗余去除"%(day))
                empnumsj = [i for i in range(len(scheme))]#---------员工编号
                random.shuffle(empnumsj)#随机将员工编号打乱  
        #        print("该天依次进行冗余删除的员工编号为",empnumsj)
                for employee in empnumsj:
        #            print("接下来是对第%d号员工进行冗余去除"%(employee))
                    if scheme[employee][day] != -1:###该员工在该天上班的班次编号
        #                print("在该天去除班次%d会带来%d个时段的最小需求没有被完全覆盖"%(scheme[employee][day],delectcheck(day,scheme[employee][day],minstaffinglist0)))
                        if delectcheck(day,scheme[employee][day],minstaffinglist0) == 0:
                            updateminstaffing(day,scheme[employee][day],minstaffinglist0) #更新排班方案scheme0所对应的每天各时段最少需求覆盖情况
        #                    print("去除该冗余后得到的最小需求覆盖情况为",minstaffinglist0)
                            scheme[employee][day] = -1 #让该员工在该天不上班
        #                    print("去除该冗余后得到的排班方案为",scheme)                    
                            judge = 1
            if judge == 1:       
                scheme = schemeadjust(scheme)
        #        print("调整之后的排班方案为",scheme)
                schemedict[selectn] = copy.deepcopy(scheme)
                staffnumber = len(scheme)
                staffnumberdict[selectn] = copy.deepcopy(staffnumber)
                minstaffing0dict[selectn] = copy.deepcopy(minstaffinglist0)
                staffinglist = schemezh(scheme) #排班方案scheme所对应的每天各个时段的人力供给
                staffingdict[selectn] = copy.deepcopy(staffinglist)        
                sllist = sl(cv,staffinglist)
                sldict[selectn] = copy.deepcopy(sllist)
                globalsl0 = globalsl(sllist)
                globalsl0dict[selectn] = copy.deepcopy(globalsl0)
                nonopt[selectn] = 0
            if judge == 0:
                nonopt[selectn] += 1
            if check() != 0:
                print("第%d号操作有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"%(oper))                            
                          
        ###########################接下来是shift fusion邻域结构####################### 
        ##########选取一个周内低出勤的员工，依次每天和另外一个低出勤且该天不上班的员工进行融合（直到找到一个不会影响到最小覆盖需求的员工为止）##              
        if oper == 1:
#            print("接下来是onlooker bee对%d号蜜源进行%d号操作"%(selectn,oper))  
            judge = 0
            if lowattend(scheme) != []:
                e0 = np.random.choice(lowattend(scheme))
                s0 = shiftnum(scheme,e0)
        #        print("选出的低勤员工编号为%d,所值班次为%d"%(e0,s0))       
                for day in range(len(scheme[0])):
                    if scheme[e0][day] != -1:
        #                print("接下来尝试进行第%d天的班次融合"%(day))
                        empnumsj = lowattennonwork(scheme,day)
                        random.shuffle(empnumsj)
        #                print("依次尝试将以下低出勤且在该天不上班的员工和该班次进行融合",empnumsj)
                        for e1 in empnumsj:
                            s1 = shiftnum(scheme,e1)
        #                    print("接下来是低出勤且在该天不上班的员工编号%d,所值班次%d尝试进行融合"%(e1,s1))
        #                    print("若%d天将班次%d转化为%d,有%d个区段会违背最小人力需求覆盖"%(day,s0,s1,pdshftkz(minstaffinglist0,day,s0,s1)))
                            if pdshftkz(minstaffinglist0,day,s0,s1) == 0:
                                scheme[e0][day] = -1
                                scheme[e1][day] = s1
        #                        print("班次融合后得到的排班方案为",scheme)
                                updateminstaffing(day,s0,minstaffinglist0)
                                updateminstaffing1(day,s1,minstaffinglist0)
        #                        print("班次融合后得到的最小需求覆盖情况为",minstaffinglist0)
                                judge = 1
                                break
            if judge == 1:       
                scheme = schemeadjust(scheme)
        #        print("调整之后的排班方案为",scheme)
                schemedict[selectn] = copy.deepcopy(scheme)
                staffnumber = len(scheme)
                staffnumberdict[selectn] = copy.deepcopy(staffnumber)
                minstaffing0dict[selectn] = copy.deepcopy(minstaffinglist0)
                staffinglist = schemezh(scheme) #排班方案scheme所对应的每天各个时段的人力供给
                staffingdict[selectn] = copy.deepcopy(staffinglist)        
                sllist = sl(cv,staffinglist)
                sldict[selectn] = copy.deepcopy(sllist)
                globalsl0 = globalsl(sllist)
                globalsl0dict[selectn] = copy.deepcopy(globalsl0)
                nonopt[selectn] = 0                    
            if judge == 0:
                nonopt[selectn] += 1    
            if check() != 0:
                print("第%d号操作有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"%(oper))        
        
        ###########################接下来是redundancy balance邻域结构#################
        ########先找出周内方案冗余最多和最少的区段p0,p1;找出周内员工e0当值班次s0(需要覆盖区段p0);随机选出班次s1(需要覆盖区段p1);依次看员工e0
        ########当值s0是否可以转化为s1,若全部可以，则将s0转化为s1;否则，对于周内出勤s1且不满勤的员工，安排他们上班
        if oper == 2:
#            print("接下来是onlooker bee对%d号蜜源进行%d号操作"%(selectn,oper))  
            judge = 0    
            minmaxplist = minmaxp(minstaffinglist0)
            p0 = minmaxplist[1] ##冗余最多的区段
        #    print("冗余最多的区段为",p0)
            p1 = minmaxplist[0] ##冗余最少的区段
        #    print("冗余最少的区段为",p1)
            kxshift1 = shiftperiod(p1) ##能够覆盖冗余最少的区段的班次集合
        #    print("能够覆盖冗余最少区段的班次集合为",kxshift1)
            s1 = np.random.choice(kxshift1)
        #    print("挑出的覆盖冗余最少区段的班次为",s1)
            kxshift0 = shiftperiod(p0) ##能够覆盖冗余最多的区段的班次集合
        #    print("能够覆盖冗余最多区段的班次集合为",kxshift0)
            workshifts = workshift(scheme)
        #    print("周内涉及到的班次集合为",workshifts)
            kxshift0 = jiaoji(kxshift0,workshifts)
        #    print("能够覆盖冗余最多区段且周内方案涉及到的班次集合为",kxshift0)
            s0 = np.random.choice(kxshift0)
        #    print("挑出的覆盖冗余最多区段的班次为",s0)
            e0 = np.random.choice(shiftemployee(scheme,s0))
        #    print("挑出当值该班次的员工编号",e0)
            
            workingdays = 0
            for day in range(len(scheme[0])):
                if scheme[e0][day] != -1:
                    workingdays += 1
        #    print("员工%d周内上班天数为%d"%(e0,workingdays))       
            khdays = 0
            for day in range(len(scheme[0])):
                if scheme[e0][day] != -1:
        #            print("若%d天将班次%d转化为%d,有%d个区段会违背最小人力需求覆盖"%(day,s0,s1,pdshftkz(minstaffinglist0,day,s0,s1)))
                    if pdshftkz(minstaffinglist0,day,s0,s1) == 0:
                        khdays += 1
        #    print("员工%d周内班次%d可换成班次%d的上班天数为%d"%(e0,s0,s1,khdays))
            
            if workingdays == khdays:
                for day in range(len(scheme[0])):
                    if scheme[e0][day] != -1: 
                        scheme[e0][day] = s1
        #                print("冗余均衡后得到的排班方案为",scheme)
                        updateminstaffing(day,s0,minstaffinglist0)
                        updateminstaffing1(day,s1,minstaffinglist0)
        #                print("冗余均衡后得到的最小需求覆盖情况为",minstaffinglist0)
                        judge = 1
         
            if workingdays != khdays:
                if shiftemployee(scheme,s1) != []:
                    for day in range(len(scheme[0])):
                        if scheme[e0][day] != -1:
        #                    print("接下来进行第%d天的班次添加"%(day))
                            kxe1 = jiaoji(shiftemployee(scheme,s1),lowattennonwork(scheme,day))
        #                    print("周内当值班次%d且在该天不上班的员工集合为"%(s1),kxe1)
                            if  kxe1 != []:
                                e1 = np.random.choice(kxe1)
        #                        print("选出的周内当值班次%d且在该天不上班的员工为"%(s1),e1)
                                scheme[e1][day] = s1
        #                        print("冗余均衡后得到的排班方案为",scheme)
                                updateminstaffing1(day,s1,minstaffinglist0)
        #                        print("冗余均衡后得到的最小需求覆盖情况为",minstaffinglist0)
                                judge = 1                        
                                
            if judge == 1:       
                scheme = schemeadjust(scheme)
        #        print("调整之后的排班方案为",scheme)
                schemedict[selectn] = copy.deepcopy(scheme)
                staffnumber = len(scheme)
                staffnumberdict[selectn] = copy.deepcopy(staffnumber)
                minstaffing0dict[selectn] = copy.deepcopy(minstaffinglist0)
                staffinglist = schemezh(scheme) #排班方案scheme所对应的每天各个时段的人力供给
                staffingdict[selectn] = copy.deepcopy(staffinglist)        
                sllist = sl(cv,staffinglist)
                sldict[selectn] = copy.deepcopy(sllist)
                globalsl0 = globalsl(sllist)
                globalsl0dict[selectn] = copy.deepcopy(globalsl0)
                nonopt[selectn] = 0                     
            if judge == 0:
                nonopt[selectn] += 1                        
            if check() != 0:
                print("第%d号操作有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"%(oper))
                               
        ###########################接下来是shift split邻域结构####################### 
        ##########选取一个周内全出勤的员工，依次每天和另外一个低出勤且该天不上班的员工进行融合（直到找到一个不会影响到最小覆盖需求的员工为止）##              
        if oper == 3:
#            print("接下来是onlooker bee对%d号蜜源进行%d号操作"%(selectn,oper))                      
            judge = 0
            if fullattend(scheme) != []:
                e0 = np.random.choice(fullattend(scheme))
                s0 = shiftnum(scheme,e0)
    #            print("选出的全勤员工编号为%d,所值班次为%d"%(e0,s0))       
                for day in range(len(scheme[0])):
                    if scheme[e0][day] != -1:
    #                    print("接下来尝试进行第%d天的班次分解"%(day))
                        empnumsj = lowattennonwork(scheme,day)
                        random.shuffle(empnumsj)
    #                    print("依次尝试将以下低出勤且在该天不上班的员工和该班次进行融合",empnumsj)
                        for e1 in empnumsj:
                            s1 = shiftnum(scheme,e1)
    #                        print("接下来是低出勤且在该天不上班的员工编号%d,所值班次%d尝试进行融合"%(e1,s1))
    #                        print("若%d天将班次%d转化为%d,有%d个区段会违背最小人力需求覆盖"%(day,s0,s1,pdshftkz(minstaffinglist0,day,s0,s1)))
                            if pdshftkz(minstaffinglist0,day,s0,s1) == 0:
                                scheme[e0][day] = -1
                                scheme[e1][day] = s1
    #                            print("班次分解后得到的排班方案为",scheme)
                                updateminstaffing(day,s0,minstaffinglist0)
                                updateminstaffing1(day,s1,minstaffinglist0)
    #                            print("班次分解后得到的最小需求覆盖情况为",minstaffinglist0)
                                judge = 1
                                break
            if judge == 1:       
                scheme = schemeadjust(scheme)
        #        print("调整之后的排班方案为",scheme)
                schemedict[selectn] = copy.deepcopy(scheme)
                staffnumber = len(scheme)
                staffnumberdict[selectn] = copy.deepcopy(staffnumber)
                minstaffing0dict[selectn] = copy.deepcopy(minstaffinglist0)
                staffinglist = schemezh(scheme) #排班方案scheme所对应的每天各个时段的人力供给
                staffingdict[selectn] = copy.deepcopy(staffinglist)        
                sllist = sl(cv,staffinglist)
                sldict[selectn] = copy.deepcopy(sllist)
                globalsl0 = globalsl(sllist)
                globalsl0dict[selectn] = copy.deepcopy(globalsl0)
                nonopt[selectn] = 0                      
            if judge == 0:
                nonopt[selectn] += 1
            if check() != 0:
                print("第%d号操作有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"%(oper))

#####################################################scouts stage##########################################                
    for sn in range(N):
        if nonopt[sn] > 10:
            print("第%d号蜜源达到搜索极限"%(sn))                                          
            minstaffinglist0 = copy.deepcopy(minstaffinglist) ###接下来对minstaffinglist0进行操作      
            scheme = [] #周内排班方案列表，行为员工编号，列为日期编号
            staffnumber = 0
            while (minstaffinguncovered(minstaffinglist0) > 0):
                selectshift = np.random.randint(0,11) #随机生成一个大于等于0小于11的整数
            #    print('选择的班次是:',selectshift)
                selectoffdays = selecttwodays() #随机生成两个不相等的[0,6]的整数列表
            #    print('选择的两天休假列表是:',selectoffdays)
                if yxcover(selectshift,selectoffdays,minstaffinglist0) > 0:
            #        print('接下来是%d号员工的指派方案'%(staffnumber))
                    minstaffinglist0 = updateminstaffinguncovered(selectshift,selectoffdays,minstaffinglist0)        
                    scheme.append([])
                    for day in range(len(cv)):
                        if day != selectoffdays[0] and day != selectoffdays[1]:
                            scheme[staffnumber].append(selectshift)
                        if day == selectoffdays[0] or day == selectoffdays[1]:
                            scheme[staffnumber].append(-1)
            #        print(scheme[staffnumber])       
            #        print('指派后的最低人力需求覆盖情况为',minstaffinglist0)
                    staffnumber += 1
        
            schemedict[sn] = scheme #排班方案 字典
            staffnumberdict[sn] = staffnumber #排班方案所对应的用工人数 字典
            minstaffing0dict[sn] = minstaffinglist0 #排班方案所对应的每天各区段最少人力需求覆盖情况 字典
        
            
            staffinglist = schemezh(scheme) #排班方案scheme所对应的每天各个时段的人力供给
            
            staffingdict[sn] = staffinglist #排班方案所对应的每天各时段的人力供给 字典
            
                                  
            sllist = sl(cv,staffinglist)
        #    print(sllist)
                    
            sldict[sn] = sllist  #排班方案所对应的每天各时段的服务水平 字典
            
            globalsl0 = globalsl(sllist) #服务水平列表sllist对应的全局服务水平  
                  
            globalsl0dict[sn] = globalsl0 #排班方案所对应的全局服务水平 字典 
                 
            if check() != 0:
                print("生成初始解有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!")                    
                
    iteration += 1
    ##########################记录迭代迄今最好的解##########################
    beststaffnumber = staffnumberdict[0]
    bestsn = 0
    for sn in range(1,N):
        if staffnumberdict[sn] < beststaffnumber:
            beststaffnumber = staffnumberdict[sn]
            bestsn = sn
    
    if beststaffnumber < zuizhongobj:
        nonoptiteration = 0
        zuizhongobj = beststaffnumber
        bestscheme = copy.deepcopy(schemedict[bestsn])
        bestminstaffinglist0 = copy.deepcopy(minstaffing0dict[bestsn])
        beststaffinglist = copy.deepcopy(staffingdict[bestsn])
        bestsllist = copy.deepcopy(sldict[bestsn])
        bestglobalsl0 = copy.deepcopy(globalsl0dict[bestsn])
    else:
        nonoptiteration += 1
        
    reciterationobj.append(zuizhongobj)

    reciterationbestglobalsl0.append(bestglobalsl0)        
    
    print("此时时间为",time.time()-first_time)
    print("截止此时目标值为:",zuizhongobj)
    print("截止此时服务水平为:",bestglobalsl0)
        
        
        
##################################接下来是对排班方案进行调整，使得全局服务水平得到提高####################################
##从三个维度进行调整：一从区段不满足全局服务水平的数量出发，二从日期不满足全局服务水平的数量出发，三是相近班次间的转化
    #################实在不行，只能加人##################
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme周方案.xls',bestscheme)
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段最少需求覆盖情况.xls',bestminstaffinglist0)                
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的人力供给.xls',beststaffinglist) 
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的服务水平.xls',bestsllist) 



minglobalsl = 0.85

def check1():
    a = 0
    for i in range(len(minstaffinglist)):
        for j in range(len(minstaffinglist[0])):
            if bestminstaffinglist0[i][j] != minstaffinglist[i][j] - beststaffinglist[i][j]:
                a = 1
    return a


def countlowsl(x):#输入服务水平列表（7行15列,即bestsllist0），输出各区段服务水平低于85%的个数列表（15列）
    a = []
    for i in range(len(x[0])):
        b = 0
        for j in range(len(x)):
            if x[j][i] < minglobalsl:
                b += 1
        a.append(b) 
    return a





def minmaxlowslp(x):#####输入服务水平列表（7行15列,即bestsllist0）,低于85%的个数最多和最少对应的时段编号
    a = countlowsl(x)
    b = 0
    b1 = a[0]
    c = 0
    c1 = a[0]
    for i in range(len(a)):
        if a[i] >= b1:
            b1 = a[i]
            b = i
        if a[i] <= c1:
            c1 = a[i]
            c = i
    return [b,c]
            





def countlowsl1(x):#输入服务水平列表（7行15列），输出各天服务水平低于85%的个数列表（7列）
    a = []
    for i in range(len(x)):
        b = 0
        for j in range(len(x[0])):
            if x[i][j] < minglobalsl:
                b += 1
        a.append(b) 
    return a


def minmaxlowslday(x):#####输入服务水平列表（7行15列,即bestsllist0）,低于85%的个数最多和最少对应的日期编号
    a = countlowsl1(x)
    b = 0
    b1 = a[0]
    c = 0
    c1 = a[0]
    for i in range(len(a)):
        if a[i] >= b1:
            b1 = a[i]
            b = i
        if a[i] <= c1:
            c1 = a[i]
            c = i
    return [b,c] ####b为低于85%最多的一天，C为低于85%最少的一天
            

def workingnonworkingemployee(x):###输入x为排班方案,输出在低于85%最多的一天上班，而低于85%最少的一天不上班的员工集合
    a = []
    b = minmaxlowslday(bestsllist0)
    c0 = b[0]
    c1 = b[1]   
    for i in range(len(x)):
        if x[i][c0] != -1 and x[i][c1] == -1:
            a.append(i)
    return a


def nonworkingworkingemployee(x):###输入x为排班方案,输出在低于85%最多的一天不上班，而低于85%最少的一天上班的员工集合
    a = []
    b = minmaxlowslday(bestsllist0)
    c0 = b[0]
    c1 = b[1]   
    for i in range(len(x)):
        if x[i][c0] == -1 and x[i][c1] != -1:
            a.append(i)
    return a



def similarity(x):#####输入班次编号，输出和其相似的班次编号
    b = []
    for i in range(len(cover)):
        if i != x:
            a = 0
            for j in range(len(cover[0])):
                if cover[x][j] == 1 and cover[i][j] == 1:
                    a += 1
            if a >= 5:##########这个可以更改
                b.append(i)
    return b



first_time = time.time()
iteration = 0 

while (time.time() - first_time <= 90):
    print("接下来是%d号迭代"%(iteration))
    bestscheme0 = copy.deepcopy(bestscheme)
    bestminstaffinglist00 = copy.deepcopy(bestminstaffinglist0)
    beststaffinglist0 = copy.deepcopy(beststaffinglist)
    bestsllist0 = copy.deepcopy(bestsllist)
    bestglobalsl00 = copy.deepcopy(bestglobalsl0)  
#    print("调整前的排班方案为",bestscheme)
#    print("调整前的人力需求覆盖情况表为",bestminstaffinglist0)
#    print("调整前的人力供给情况为",beststaffinglist)
#    print("调整前的服务水平列表为",bestsllist)
#    print("调整前的全局服务水平为",bestglobalsl0)    
    
    
    oper = np.random.choice([0,1,2]) ###随机选择0-3中间的任意整数
##################################################第一种方式###############################################
    if oper == 0:       
        minmaxslplist = minmaxlowslp(bestsllist0)
        p0 = minmaxslplist[0] ##冗余最多的区段
#        print("服务水平低于85%数量最多的区段为",p0)
        kxshift0 = shiftperiod(p0) ##能够覆盖冗余最少的区段的班次集合
#        print("能够覆盖服务水平低于85%数量最多的区段的班次集合为",kxshift0)
        s0 = np.random.choice(kxshift0)
#        print("挑出的服务水平低于85%数量最多的区段的班次为",s0)
        
        p1 = minmaxslplist[1] ##冗余最少的区段
#        print("服务水平低于85%数量最少的区段为",p1) 
        kxshift1 = shiftperiod(p1) ##能够覆盖冗余最少的区段的班次集合
#        print("能够覆盖服务水平低于85%数量最少的区段的班次集合为",kxshift1)
        workshifts = workshift(bestscheme0)
#        print("周内涉及到的班次集合为",workshifts)
        kxshift1 = jiaoji(kxshift1,workshifts)
#        print("能够覆盖服务水平低于85%数量最少的区段且周内方案涉及到的班次集合为",kxshift1)
        s1 = np.random.choice(kxshift1)
#        print("挑出的覆盖服务水平低于85%数量最少的区段的班次为",s1)
        e0 = np.random.choice(shiftemployee(bestscheme0,s1))
#        print("挑出当值该班次的员工编号",e0)
        
        workingdays = 0
        for day in range(len(bestscheme0[0])):
            if bestscheme0[e0][day] != -1:
                workingdays += 1
#        print("员工%d周内上班天数为%d"%(e0,workingdays)) 
        
        
        khdays = 0
        for day in range(len(bestscheme0[0])):
            if bestscheme0[e0][day] != -1:
#                print("若%d天将班次%d转化为%d,有%d个区段会违背最小人力需求覆盖"%(day,s1,s0,pdshftkz(bestminstaffinglist00,day,s1,s0)))
                if pdshftkz(bestminstaffinglist00,day,s1,s0) == 0:
                    khdays += 1
        
#        print("员工%d周内班次%d可换成班次%d的上班天数为%d"%(e0,s1,s0,khdays))
        
        if workingdays == khdays:
            for day in range(len(bestscheme0[0])):
                if bestscheme0[e0][day] != -1: 
                    bestscheme0[e0][day] = s0
                    updateminstaffing(day,s1,bestminstaffinglist00)
                    updateminstaffing1(day,s0,bestminstaffinglist00)
        
#            print("调整班次得到的排班方案为",bestscheme0)
#            print("调整班次得到的最小需求覆盖情况为",bestminstaffinglist00)
            beststaffinglist0 = schemezh(bestscheme0)
#            print("调整班次得到的人力供给情况为",beststaffinglist0)
            bestsllist0 = sl(cv,beststaffinglist0)
#            print("调整班次得到的各天各时段的服务水平为",bestsllist0)
            bestglobalsl00 = globalsl(bestsllist0) #服务水平列表bestsllist0对应的全局服务水平
#            print("调整班次得到的全局服务水平为",bestglobalsl00)
            if bestglobalsl00 >= bestglobalsl0:
                print("调整有改进!!!!!!!!!!!!!!!!!!!!!!!")
                bestscheme = copy.deepcopy(bestscheme0)
                bestminstaffinglist0 = copy.deepcopy(bestminstaffinglist00)
                beststaffinglist = copy.deepcopy(beststaffinglist0)
                bestsllist = copy.deepcopy(bestsllist0)
                bestglobalsl0 = bestglobalsl00
#                data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme周方案.xls',bestscheme)
#                data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段最少需求覆盖情况.xls',bestminstaffinglist0)                
#                data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的人力供给.xls',beststaffinglist) 
#                data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的服务水平.xls',bestsllist) 
        
        if check1() != 0:
            print("第%d号操作有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"%(oper))          




#####################################################第二种方式########################################################      
    if oper == 1: 
        if (workingnonworkingemployee(bestscheme0) != []) and (nonworkingworkingemployee(bestscheme0) != []):
            minmaxlowsldayset = (minmaxlowslday(bestsllist0))
#            print("低于85%的个数最多和最少对应的日期编号集合为",minmaxlowsldayset)
            kxemployee0 = workingnonworkingemployee(bestscheme0)
#            print("在低于85%最多的一天上班，而低于85%最少的一天不上班的员工集合为",kxemployee0)
            e0 = np.random.choice(kxemployee0)
#            print("选择的第一个员工为",e0)
            day0 = minmaxlowsldayset[0]
            s0 = bestscheme0[e0][day0]
#            print("该员工周内上班班次为",s0)
            
            kxemployee1 = nonworkingworkingemployee(bestscheme0)
#            print("在低于85%最多的一天不上班，而低于85%最少的一天上班的员工集合为",kxemployee1)
            e1 = np.random.choice(kxemployee1)
#            print("选择的第二个员工为",e1)
            day1 = minmaxlowsldayset[1]
            s1 = bestscheme0[e1][day1]
#            print("该员工周内上班班次为",s1)
            
            ##判断在day0天s0是否可以转化为s1,在day1天s1是否可以转化为s0
#            print(bestscheme0[e0][day0])
#            print(bestscheme0[e0][day1])
#            print(bestscheme0[e1][day0])
#            print(bestscheme0[e1][day1])
#            print("若%d天将班次%d转化为%d,有%d个区段会违背最小人力需求覆盖"%(day0,s0,s1,pdshftkz(bestminstaffinglist00,day0,s0,s1)))
#            print("若%d天将班次%d转化为%d,有%d个区段会违背最小人力需求覆盖"%(day1,s1,s0,pdshftkz(bestminstaffinglist00,day1,s1,s0))) 
            if pdshftkz(bestminstaffinglist00,day0,s0,s1) == 0 and pdshftkz(bestminstaffinglist00,day1,s1,s0) == 0:
                bestscheme0[e0][day0] = -1
                bestscheme0[e1][day0] = s1
                bestscheme0[e0][day1] = s0
                bestscheme0[e1][day1] = -1
                updateminstaffing(day0,s0,bestminstaffinglist00)
                updateminstaffing1(day0,s1,bestminstaffinglist00)
                
                updateminstaffing(day1,s1,bestminstaffinglist00)
                updateminstaffing1(day1,s0,bestminstaffinglist00)
#                print("调整班次得到的排班方案为",bestscheme0)
#                print("调整班次得到的最小需求覆盖情况为",bestminstaffinglist00)
                beststaffinglist0 = schemezh(bestscheme0)
#                print("调整班次得到的人力供给情况为",beststaffinglist0)
                bestsllist0 = sl(cv,beststaffinglist0)
#                print("调整班次得到的各天各时段的服务水平为",bestsllist0)
                bestglobalsl00 = globalsl(bestsllist0) #服务水平列表bestsllist0对应的全局服务水平
#                print("调整班次得到的全局服务水平为",bestglobalsl00)
                
                if bestglobalsl00 >= bestglobalsl0:
                    print("调整有改进!!!!!!!!!!!!!!!!!!!!!!!")
                    bestscheme = copy.deepcopy(bestscheme0)
                    bestminstaffinglist0 = copy.deepcopy(bestminstaffinglist00)
                    beststaffinglist = copy.deepcopy(beststaffinglist0)
                    bestsllist = copy.deepcopy(bestsllist0)
                    bestglobalsl0 = bestglobalsl00
#                    data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme周方案.xls',bestscheme)
#                    data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段最少需求覆盖情况.xls',bestminstaffinglist0)                
#                    data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的人力供给.xls',beststaffinglist) 
#                    data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的服务水平.xls',bestsllist)         
        if check1() != 0:
            print("第%d号操作有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"%(oper)) 
    

#################################################第三种方式#############################################################
#####相近的班次尝试进行周内转化#################
    if oper == 2:
        e0 = np.random.randint(0,len(bestscheme0)) #随机生成一个大于等于0小于11的整数
#        print("挑出的员工编号为",e0)
        
        s1 = shiftnum(bestscheme0,e0)
#        print("该员工在该周所值班次为",s1)
        
        kxshift0 = similarity(s1)
#        print("可供代替的班次列表为",kxshift0)
        s0 = np.random.choice(kxshift0)
#        print("挑出的一个可供代替的班次为",s0)
        
        workingdays = 0
        for day in range(len(bestscheme0[0])):
            if bestscheme0[e0][day] != -1:
                workingdays += 1
#        print("员工%d周内上班天数为%d"%(e0,workingdays)) 
        
        
        khdays = 0
        for day in range(len(bestscheme0[0])):
            if bestscheme0[e0][day] != -1:
#                print("若%d天将班次%d转化为%d,有%d个区段会违背最小人力需求覆盖"%(day,s1,s0,pdshftkz(bestminstaffinglist00,day,s1,s0)))
                if pdshftkz(bestminstaffinglist00,day,s1,s0) == 0:
                    khdays += 1
        
#        print("员工%d周内班次%d可换成班次%d的上班天数为%d"%(e0,s1,s0,khdays))
        
        if workingdays == khdays:
            for day in range(len(bestscheme0[0])):
                if bestscheme0[e0][day] != -1: 
                    bestscheme0[e0][day] = s0
                    updateminstaffing(day,s1,bestminstaffinglist00)
                    updateminstaffing1(day,s0,bestminstaffinglist00)
        
#            print("调整班次得到的排班方案为",bestscheme0)
#            print("调整班次得到的最小需求覆盖情况为",bestminstaffinglist00)
            beststaffinglist0 = schemezh(bestscheme0)
#            print("调整班次得到的人力供给情况为",beststaffinglist0)
            bestsllist0 = sl(cv,beststaffinglist0)
#            print("调整班次得到的各天各时段的服务水平为",bestsllist0)
            bestglobalsl00 = globalsl(bestsllist0) #服务水平列表bestsllist0对应的全局服务水平
#            print("调整班次得到的全局服务水平为",bestglobalsl00)
            if bestglobalsl00 >= bestglobalsl0:
                print("调整有改进!!!!!!!!!!!!!!!!!!!!!!!")
                bestscheme = copy.deepcopy(bestscheme0)
                bestminstaffinglist0 = copy.deepcopy(bestminstaffinglist00)
                beststaffinglist = copy.deepcopy(beststaffinglist0)
                bestsllist = copy.deepcopy(bestsllist0)
                bestglobalsl0 = bestglobalsl00
#                data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme周方案.xls',bestscheme)
#                data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段最少需求覆盖情况.xls',bestminstaffinglist0)                
#                data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的人力供给.xls',beststaffinglist) 
#                data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的服务水平.xls',bestsllist) 
        
        if check1() != 0:
            print("第%d号操作有问题!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!"%(oper))  

    iteration += 1
    
    print("此时时间为",time.time()-first_time)
    print("截止此时服务水平为:",bestglobalsl0)   
#if bestglobalsl00 < 0.85:
#    print('全局服务水平没有达到%s%%，此时全局服务水平为%f'%(minglobalsl*100,bestglobalsl00))
    ###############第一个维度：从区段不满足全局服务水平的数量出发#########################
    
    
    
    
    
    

      


        
    
