###问题描述：求解各阶段服务水平不低于50%，全局服务水平不低于85%，周内同班次且上班天数不超过5天的最少员工人数
###事实证明，cplex并不能求解非线性的规划问题

from docplex.mp.model import Model
import math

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
[0,0,1,1,1,0,0,0,0,0,1,1,1,1,1]]

# 5047群组2014/03/17--2014/03/23来电量*1.5-------（1502.55秒解出来9，若每天各时段服务水平50%）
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
    
require = [] #各天各区段在最低服务水平下所需要的最少的员工列表，7行15列
for day in range(len(cv)):
    require.append([])
    for interval in range(len(cv[0])):
        a = cv[day][interval]
        b = minstaffing(a)
        require[day].append(b[0])


print("各天各时段在最低服务水平下所需要的最少员工列表",require)




########全局服务水平相关函数##############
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


def quzheng(x):
    if (x//2)%2 != 0:
        x = (x//2)*2+1
    if (x//2)%2 == 0:
        x = (x//2)*2
    return x           



def staffing(x,y): #x为某天某时段的来电量,y为安排的人力,输出结果为该人力下的服务水平
    lambda0 = x #该天某时段来电量
    if x == 0:
#        s = copy.deepcopy(y)
        br = 0
        l = 1
    if x > 0:
        lambda1 = lambda0/3600 ##该天该时段每秒来电量
        h = 196.41 #每通电话平均处理时长（秒）
        b = 135.8176 #平均耐心时间(秒)
        #s = math.ceil(lambda1*h)-1 #该天该时段需要的最少的员工-1
        s = int(quzheng(y))   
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



totalcv = totalcall(cv)
print("周内来电量的加总",totalcv)




shift = [i for i in range(len(cover))] # 班次0-10

nbemployee = [i for i in range(0, 50)] #员工0-99（可调）

#week = [i for i in range(0, 4)] #周0-3

day = [i for i in range(len(require))] #优化周期

period = [i for i in range(len(cover[0]))] #时段集合

assign = [(i,j,k) for i in nbemployee for j in day for k in shift] #具体排班方案，是否某员工在某天当值某班次

assignds = [(i,j) for i in day for j in shift] # 某天当值某班次的员工数量

#assignew = [(i,j) for i in nbemployee for j in week] # 某员工在某周末是否上班

assigned = [(i,j) for i in nbemployee for j in day] # 某员工某天是否上班

supply = [(i,j) for i in day for j in period] # 某天某时段的需求覆盖情况

mdl = Model('CC')
xed = mdl.binary_var_dict(assigned,name='xed') # 0-1变量
nds = mdl.integer_var_dict(assignds,name='nds') # 连续变量
xeds = mdl.binary_var_dict(assign,name='xeds') # 0-1变量
xe = mdl.binary_var_dict(nbemployee,name='xe') # 0-1变量
sldict = mdl.continuous_var_dict(supply,name='sldict') #连续变量
#xew = mdl.binary_var_dict(assignew,name='xew') # 0-1变量
sup = mdl.integer_var_dict(supply,name='sup') # 整数变量
#f1 =  mdl.continuous_var_dict(nbemployee,name='f1') # 连续变量
#f10 =  mdl.continuous_var_dict(assigned,name='f10') # 连续变量
#f2 =  mdl.continuous_var_dict(nbemployee,name='f2') # 连续变量
#f20 =  mdl.continuous_var_dict(assigned,name='f20') # 连续变量
#f3 =  mdl.continuous_var_dict(nbemployee,name='f3') # 连续变量
#f30 =  mdl.continuous_var_dict(assigned,name='f30') # 连续变量
#f4 =  mdl.continuous_var_dict(nbemployee,name='f4') # 连续变量
#f5 =  mdl.continuous_var_dict(nbemployee,name='f5') # 连续变量

mdl.minimize(mdl.sum(xe[i] for i in nbemployee))

#mdl.minimize(mdl.sum(f1[i]+f2[i]+f3[i]+f4[i]+f5[i] for i in nbemployee))
mdl.add_constraints(sldict[i,j] == staffing(cv[i][j],sup[i,j]) for i,j in supply) ##决策变量之间的关系，非线性的
mdl.add_constraints(mdl.sum(sldict[i,j]*cv[i][j] for i,j in supply)/totalcv >= 0.85) ###全局服务水平大于等于85%

mdl.add_constraints(mdl.sum(xeds[i,j,k]for k in shift) == xed[i,j]  for i,j in assigned) # 决策变量之间的关系
mdl.add_constraints(mdl.sum(xeds[i,j,k]for i in nbemployee) == nds[j,k] for j,k in assignds) # 决策变量之间的关系
mdl.add_constraints(mdl.sum(nds[i,j]*cover[j][k] for j in shift) == sup [i,k] for i,k in supply) # 决策变量之间的关系
mdl.add_constraints(sup[i,j] >= require[i][j] for i,j in supply) # 覆盖必须大于等于需求
mdl.add_constraints(xe[i] >= xed[i,j] for i,j in assigned) # 覆盖必须大于等于需求

#mdl.add_constraints(f10[i,j]>=-xed[i,j-1] + xed[i,j] - xed[i,j+1] for i in nbemployee for j in range(1,27)) # 避免出现 0-1-0
#mdl.add_constraints(f10[i,j]>= 0 for i in nbemployee for j in range(1,27))
#mdl.add_constraints(f10[i,0]>= xed[i,0] - xed[i,1] for i in nbemployee)# 避免第一天单独上班
#mdl.add_constraints(f10[i,0]>= 0 for i in nbemployee)
#mdl.add_constraints(f10[i,27]>= xed[i,27] - xed[i,26] for i in nbemployee)# 避免最后一天单独上班
#mdl.add_constraints(f10[i,27]>= 0 for i in nbemployee)
#mdl.add_constraints(mdl.sum(f10[i,j]for j in day) == f1[i]  for i in nbemployee)


#mdl.add_constraints(f20[i,j]>=xed[i,j-1] - xed[i,j] + xed[i,j+1] - 1 for i in nbemployee for j in range(1,27)) # 避免出现 1-0-1
#mdl.add_constraints(f20[i,j]>= 0 for i in nbemployee for j in range(1,27))
#mdl.add_constraints(f20[i,0]>= -xed[i,0] - xed[i,1] for i in nbemployee) #避免第一天单独休假
#mdl.add_constraints(f10[i,0]>= 0 for i in nbemployee)
#mdl.add_constraints(f10[i,27]>= -xed[i,27] + xed[i,26] for i in nbemployee)#避免最后一天单独休假
#mdl.add_constraints(f10[i,27]>= 0 for i in nbemployee)
#mdl.add_constraints(mdl.sum(f20[i,j]for j in day) == f2[i]  for i in nbemployee)



#mdl.add_constraints(f30[i,j] >= xed[i,j-6] + xed[i,j-5] + xed[i,j-4] + xed[i,j-3] + xed[i,j-2] + xed[i,j-1] +xed[i,j]- 6 for i in nbemployee for j in range(6,28)) # 连续上班天数不超过6天
#mdl.add_constraints(f30[i,j] >= 0 for i in nbemployee for j in range(6,28)) # 连续上班天数不超过6天
#mdl.add_constraints(f30[i,j] == 0 for i in nbemployee for j in range(0,6)) 
#mdl.add_constraints(mdl.sum(f30[i,j]for j in day) == f3[i]  for i in nbemployee)


#mdl.add_constraints(f4[i] >= mdl.sum(xew[i,j] for j in week) - 3 for i in nbemployee) # 四个周末至少完整休假一次
#mdl.add_constraints(f4[i] >= 0 for i in nbemployee) 
#mdl.add_constraints(xew[i,0] - xed[i,5] >= 0 for i in nbemployee) 
#mdl.add_constraints(xew[i,0] - xed[i,6] >= 0 for i in nbemployee) 
#mdl.add_constraints(xew[i,0] <= xed[i,5] + xed[i,6] for i in nbemployee) # 决策变量之间的关系
#mdl.add_constraints(xew[i,1] - xed[i,12] >= 0 for i in nbemployee) 
#mdl.add_constraints(xew[i,1] - xed[i,13] >= 0 for i in nbemployee) 
#mdl.add_constraints(xew[i,1] <= xed[i,12] + xed[i,13] for i in nbemployee) # 决策变量之间的关系
#mdl.add_constraints(xew[i,2] - xed[i,19] >= 0 for i in nbemployee) 
#mdl.add_constraints(xew[i,2] - xed[i,20] >= 0 for i in nbemployee) 
#mdl.add_constraints(xew[i,2] <= xed[i,19] + xed[i,20] for i in nbemployee) # 决策变量之间的关系
#mdl.add_constraints(xew[i,3] - xed[i,26] >= 0 for i in nbemployee) 
#mdl.add_constraints(xew[i,3] - xed[i,27] >= 0 for i in nbemployee) 
#mdl.add_constraints(xew[i,3] <= xed[i,26] + xed[i,27] for i in nbemployee) # 决策变量之间的关系

mdl.add_constraints(mdl.sum(xeds[i,j,k] for j in day) >= mdl.sum(xed[i,j] for j in day) + (xeds[i,m,k] + xed[i,m] -2) * 10000 for i in nbemployee for m in day for k in shift) # 周内同班次
#mdl.add_constraints(mdl.sum(xeds[i,j,k] for j in range(7,14)) >= mdl.sum(xed[i,j] for j in range(7,14)) + (xeds[i,m,k] + xed[i,m] -2) * 10000 for i in nbemployee for m in range(7,14) for k in shift) # 周内同班次
#mdl.add_constraints(mdl.sum(xeds[i,j,k] for j in range(14,21)) >= mdl.sum(xed[i,j] for j in range(14,21)) + (xeds[i,m,k] + xed[i,m] -2) * 10000 for i in nbemployee for m in range(14,21) for k in shift) # 周内同班次
#mdl.add_constraints(mdl.sum(xeds[i,j,k] for j in range(21,28)) >= mdl.sum(xed[i,j] for j in range(21,28)) + (xeds[i,m,k] + xed[i,m] -2) * 10000 for i in nbemployee for m in range(21,28) for k in shift) # 周内同班次

#mdl.add_constraints(f5[i] >= mdl.sum(xed[i,j] for j in day) - 20 for i in nbemployee) # 各员工周内上班不超过20天
#mdl.add_constraints(f5[i] >= 0 for i in nbemployee)    

#mdl.add_constraints(mdl.sum(xed[i,j] for j in day) == 5*xe[i] for i in nbemployee) # 各员工周内上班等于5天
mdl.add_constraints(mdl.sum(xed[i,j] for j in day) <= 5 for i in nbemployee) # 各员工周内上班小于5天

mdl.parameters.timelimit=3600 # 运行时间不超过600秒
solution=mdl.solve(log_output=True)
mdl.get_solve_status()
print(solution.solve_status)
obj = mdl.objective_value
print('此方案需要人数为',obj)


print(solution)


print(solution.solve_details)



x = 12.9
if (x//2)%2 != 0:
    x = (x//2)*2+1
if (x//2)%2 == 0:
    x = (x//2)*2
print(x)
    
    
    
#
#
#if solution.solve_details.is_feasible_solution() :
#    print("!!!!!!!!!!!!!!!!!!!!!!!!!!!!!")
#    
#    
#
#
#if solution.solve_details.status == "integer optimal solution":
#    print("!!!!!!!!!!!!!!!!!!!!!!!!!!!")
#else:
#    print("###########################")



employday = [[i,j] for i,j in assigned if xed[i,j].solution_value > 0.9] # 各员工及其出席的日期的列表
employdayshift =[[i,j,k] for i,j,k in assign if xeds[i,j,k].solution_value > 0.9] # 各员工出席的日期及班次的列表
#employweek = [[i,j] for i,j in assignew if xew[i,j].solution_value > 0.9] #各员工及其出席的周末编号的列表
dayshift = [[nds[i,j].solution_value for j in shift] for i in day] #各天各班次出席的人数
sllist = [[sldict[i,j].solution_value for j in period] for i in day] # 各天各时段的服务水平情况
supply0 = [[sup[i,j].solution_value for j in period] for i in day] # 各天各时段的需求覆盖情况
employass = [i for i in nbemployee if xe[i].solution_value > 0.9] # 各员工及其出席的日期的列表
#

print('周内上班的各员工编号:',employass)
print('各员工编号+上班日期的列表:', employday)
print('各员工编号+上班日期及班次的列表:',employdayshift)
#print('各员工编号+周末上班对应的周编号列表:',employweek)
#
#employweekset = []
#for i in range(len(nbemployee)):
#    employweekset.append([])
#    for j in range(len(employweek)):
#        if nbemployee[i] == employweek[j][0]:
#            employweekset[i].append(employweek[j][1])
#   
#print('各员工周末上班所对应的周编号列表(行及对应着员工编号):',employweekset)
#
#employdayset = []
#
#for i in range(len(nbemployee)):
#    employdayset.append([])
#    for j in range(len(employday)):
#        if nbemployee[i] == employday[j][0]:
#            employdayset[i].append(employday[j][1])
#   
#print('各员工上班日期的列表(行对应着员工编号):',employdayset)
#
#print('班次覆盖情况列表:',supply0)
##
#print('各天各班次的个数列表:',dayshift)
#
## 注意：此处获得的班次覆盖表以及每天各班次个数需要进行四舍五入round()处理
#
for i in range(len(dayshift)):
    for j in range(len(dayshift[0])):
        dayshift[i][j] = round(dayshift[i][j])
print('取整后的各天各班次的个数列表:',dayshift)


for i in range(len(supply0)):
    for j in range(len(supply0[0])):
        supply0[i][j] = round(supply0[i][j])
print('取整后的班次覆盖情况列表:',supply0)



########全局服务水平相关函数##############



sllist = sl(cv,supply0)
print("周内各区段的服务水平",sllist)


globalsl_0 = 0
for i in range(len(sllist)):
    for j in range(len(sllist[0])):
        globalsl_0 += cv[i][j]*sllist[i][j]
        
globalsl_0 = globalsl_0/totalcv
print("周内全局服务水平",globalsl_0) #各天各时段在最低服务水平下对应的全局服务水平



####注：要想改变最低服务水平，即改变代码77行





