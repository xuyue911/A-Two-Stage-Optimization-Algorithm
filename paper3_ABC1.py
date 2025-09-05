import time
import numpy as np
import xlwt
import math
import pandas as pd
import copy
import random
from docplex.mp.model import Model


# 5047群组2014/03/17--2014/03/23来电量*1.5 （1619.7秒解出来9，若每天各时段服务水平50%）小1号案例
#cv0 = ('2 	5 	24 	71 	68 	54 	53 	47 	54 	47 	42 	29 	18 	29 	14,' 
#'3 	15 	27 	56 	44 	35 	57 	53 	56 	57 	44 	27 	24 	39 	21,' 
#'6 	8 	38 	50 	51 	30 	32 	47 	48 	48 	45 	42 	36 	20 	17,' 
#'3 	15 	23 	41 	44 	32 	30 	38 	35 	20 	29 	18 	24 	20 	12,' 
#'0 	6 	35 	41 	29 	21 	39 	30 	32 	62 	30 	23 	26 	15 	15,' 
#'3 	8 	15 	27 	17 	21 	38 	30 	17 	29 	27 	23 	14 	15 	9,' 
#'2 	11 	8 	9 	15 	21 	9 	14 	15 	15 	14 	6 	11 	6 	11')


# 5047群组2014/03/17--2014/03/23来电量*1.5+10 （21.5秒解出来11）小3号案例
#cv0 = ('12 	15 	34 	81 	78 	64 	63 	57 	64 	57 	52 	39 	28 	39 	24,' 
#'13 	25 	37 	66 	54 	45 	67 	63 	66 	67 	54 	37 	34 	49 	31,' 
#'16 	18 	48 	60 	61 	40 	42 	57 	58 	58 	55 	52 	46 	30 	27,' 
#'13 	25 	33 	51 	54 	42 	40 	48 	45 	30 	39 	28 	34 	30 	22,' 
#'10 	16 	45 	51 	39 	31 	49 	40 	42 	72 	40 	33 	36 	25 	25,' 
#'13 	18 	25 	37 	27 	31 	48 	40 	27 	39 	37 	33 	24 	25 	19,' 
#'12 	21 	18 	19 	25 	31 	19 	24 	25 	25 	24 	16 	21 	16 	21')


# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5（243.1秒解出来12）小5号案例
#cv0 = ('17 	20 	39 	86 	83 	69 68 	62 	69 	62 	57 	44 	33 	44 	29,' 
#'18 	30 	42 	71 	59 	50 	72 	68 	71 	72 	59 	42 	39 	54 	36,' 
#'21 	23 	53 	65 	66 	45 	47 	62 	63 	63 	60 	57 	51 	35 	32,' 
#'18 	30 	38 	56 	59 	47 	45 	53 	50 	35 	44 	33 	39 	35 	27,' 
#'15 	21 	50 	56 	44 	36 	54 	45 	47 	77 	45 	38 	41 	30 	30,' 
#'18 	23 	30 	42 	32 	36 	53 	45 	32 	44 	42 	38 	29 	30 	24,' 
#'17 	26 	23 	24 	30 	36 	24 	29 	30 	30 	29 	21 	26 	21 	26')


# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5微调
#cv0 = ('19 	22 	40 	87 	84 	70 69 	63 	70 	63 	58 	45 	34 	45 	40,' 
#'20 	32 	43 	72 	60 	51 	73 	69 	72 	73 	60 	43 	40 	55 	37,' 
#'23 	25 	54 	66 	67 	46 	48 	63 	64 	64 	61 	58 	52 	36 	33,' 
#'20 	32 	39 	57 	60 	48 	46 	54 	51 	36 	45 	34 	40 	36 	28,' 
#'19 	23 	51 	57 	45 	37 	55 	46 	48 	78 	46 	39 	42 	31 	31,' 
#'20 	25 	31 	43 	33 	37 	54 	46 	33 	45 	43 	39 	30 	31 	25,' 
#'20 	36 	40 	45 	51 	57 	45 	50 	51 	51 	50 	42 	47 	32 	37')

# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5微调1
#cv0 = ('56 	58 	77 	86 	83 	69 68 	62 	69 	62 	57 	44 	33 	44 	29,' 
#'18 	30 	42 	71 	59 	50 	72 	68 	71 	72 	59 	42 	39 	54 	36,' 
#'21 	23 	53 	65 	66 	45 	47 	62 	63 	63 	60 	57 	51 	35 	32,' 
#'18 	30 	38 	56 	59 	47 	45 	53 	50 	35 	44 	33 	39 	35 	27,' 
#'15 	21 	50 	56 	44 	36 	54 	45 	47 	77 	45 	38 	41 	30 	30,' 
#'18 	23 	30 	42 	32 	36 	53 	45 	32 	44 	42 	38 	29 	30 	24,' 
#'17 	26 	23 	24 	30 	36 	29 	29 	30 	30 	29 	21 	26 	21 	26')



# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5微调2
#cv0 = ('17 	58 	60 	86 	83 	69 68 	62 	69 	62 	57 	44 	33 	44 	29,' 
#'17 	58 	60 	86 	83 	69 68 	62 	69 	62 	57 	44 	33 	44 	29,'       
#'17 	58 	60 	86 	83 	69 68 	62 	69 	62 	57 	44 	33 	44 	29,' 
#'17 	58 	60 	86 	83 	69 68 	62 	69 	62 	57 	44 	33 	44 	29,'  
#'17 	58 	60 	86 	83 	69 68 	62 	69 	62 	57 	44 	33 	44 	29,'       
#'18 	23 	30 	42 	32 	36 	53 	45 	32 	44 	42 	38 	29 	30 	24,' 
#'17 	26 	23 	24 	30 	36 	24 	29 	30 	30 	29 	21 	26 	21 	26')

# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5+10
#cv0 = ('27 	30 	49 	96 	93 	79 78 	72 	79 	72 	67 	54 	43 	54 	39,' 
#'28 	40 	52 	81 	69 	60 	82 	78 	81 	82 	69 	52 	49 	64 	46,' 
#'31 	33 	63 	75 	76 	55 	57 	72 	73 	73 	70 	67 	61 	45 	42,' 
#'28 	40 	48 	66 	69 	57 	55 	63 	60 	45 	54 	43 	49 	45 	37,' 
#'25 	31 	60 	66 	54 	46 	64 	55 	57 	87 	55 	48 	51 	40 	40,' 
#'28 	33 	40 	52 	42 	46 	63 	55 	42 	54 	52 	48 	39 	40 	34,' 
#'27 	36 	33 	34 	40 	46 	34 	39 	40 	40 	39 	31 	36 	31 	36')

# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5+5----232.5秒解出13 小6号案例
#cv0 = ('22 	25 	44 	91 	88 	74 73 	67 	74 	67 	62 	49 	38 	49 	34,' 
#'23 	35 	47 	76 	64 	55 	77 	73 	76 	77 	64 	47 	44 	59 	41,' 
#'26 	28 	58 	70 	71 	50 	52 	67 	68 	68 	65 	62 	56 	40 	37,' 
#'23 	35 	43 	61 	65 	52 	50 	58 	55 	40 	49 	38 	44 	40 	32,' 
#'20 	26 	55 	61 	49 	41 	59 	50 	52 	82 	50 	43 	46 	35 	35,' 
#'23 	28 	35 	47 	37 	41 	58 	50 	37 	49 	47 	43 	34 	35 	29,' 
#'22 	31 	28 	29 	35 	41 	29 	34 	35 	35 	34 	26 	31 	26 	31')


# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5+5----301.6秒解出13[10 10 9 9 8 8 8]小8号案例
#cv0 = ('29 	29 	44 	91 	88 	74 73 	67 	74 	67 	62 	49 	38 	49 	34,' 
#'23 	35 	47 	76 	64 	55 	77 	73 	76 	77 	64 	47 	44 	59 	41,' 
#'26 	28 	58 	70 	71 	50 	52 	67 	68 	68 	65 	62 	56 	40 	37,' 
#'23 	35 	43 	61 	65 	52 	50 	58 	55 	40 	49 	38 	44 	40 	32,' 
#'20 	26 	55 	61 	49 	41 	59 	50 	52 	82 	50 	43 	46 	35 	35,' 
#'23 	28 	35 	47 	37 	41 	58 	50 	37 	49 	47 	43 	34 	35 	29,' 
#'22 	31 	28 	29 	35 	41 	29 	34 	35 	35 	34 	26 	31 	26 	31')

# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5+5
#cv0 = ('22 	25 	44 	91 	88 	74 73 	67 	74 	67 	62 	49 	38 	49 	34,' 
#'23 	35 	47 	76 	64 	55 	77 	73 	76 	77 	64 	47 	44 	59 	41,' 
#'26 	28 	58 	70 	71 	50 	52 	67 	68 	68 	65 	62 	56 	40 	37,' 
#'23 	35 	43 	61 	65 	52 	50 	58 	55 	40 	49 	38 	44 	40 	32,' 
#'20 	26 	55 	61 	49 	41 	59 	50 	52 	82 	50 	43 	46 	35 	35,' 
#'23 	28 	35 	47 	37 	41 	58 	50 	37 	49 	47 	43 	34 	35 	29,' 
#'22 	31 	28 	29 	35 	41 	29 	34 	35 	35 	34 	26 	31 	26 	31')


# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5+5部分调整
#cv0 = ('25 	29 	44 	91 	88 	74 73 	67 	74 	67 	62 	49 	38 	49 	34,' 
#'29 	35 	47 	76 	64 	55 	77 	73 	76 	77 	64 	47 	44 	59 	41,' 
#'26 	29 	58 	70 	71 	50 	52 	67 	68 	68 	65 	62 	56 	40 	37,' 
#'29 	35 	43 	61 	65 	52 	50 	58 	55 	40 	49 	38 	44 	40 	32,' 
#'20 	29 	55 	61 	49 	41 	59 	50 	52 	82 	50 	43 	46 	35 	35,' 
#'23 	28 	35 	47 	37 	41 	58 	50 	37 	49 	47 	43 	34 	35 	29,' 
#'22 	31 	28 	29 	35 	41 	29 	34 	35 	35 	34 	26 	31 	26 	31')



# 5047群组2014/03/17--2014/03/23来电量*1.5+5----88.2秒10 小2号案例
#cv0 = ('7 	10 	29 	76 	73 	59 	58 	52 	59 	52 	47 	36 	23 	33 	19,' 
#'14 	20 	32 	61 	49 	40 	62 	58 	61 	62 	49 	32 	29 	44 	26,' 
#'11 	14 	43 	55 	56 	35 	37 	52 	53 	53 	50 	47 	41 	25 	22,' 
#'14 	20 	28 	46 	49 	37 	35 	43 	40 	25 	34 	23 	29 	25 	17,' 
#'14 	14 	40 	46 	34 	26 	44 	35 	37 	67 	35 	28 	31 	20 	20,' 
#'8 	13 	20 	32 	22 	26 	43 	35 	22 	34 	32 	28 	19 	20 	14,' 
#'14 	16 	14 	14 	20 	26 	14 	19 	20 	20 	19 	11 	16 	11 	16')

# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5+5部分调整-------564.0秒解出13 小7号案例
#cv0 = ('25 	29 	44 	91 	88 	74 73 	67 	74 	67 	62 	49 	38 	49 	34,' 
#'29 	35 	47 	76 	64 	55 	77 	73 	76 	77 	64 	47 	44 	59 	41,' 
#'26 	29 	58 	70 	71 	50 	52 	67 	68 	68 	65 	62 	56 	40 	37,' 
#'29 	35 	43 	61 	65 	52 	50 	58 	55 	40 	49 	38 	44 	40 	32,' 
#'20 	29 	55 	61 	49 	41 	59 	50 	52 	82 	50 	43 	46 	35 	35,' 
#'23 	28 	35 	47 	37 	41 	58 	50 	37 	49 	47 	43 	34 	35 	29,' 
#'22 	31 	28 	29 	35 	41 	29 	34 	35 	35 	34 	26 	31 	26 	31')


# 5047群组2014/03/17--2014/03/23来电量*1.5+10 修改
#cv0 = ('12 	15 	34 	81 	78 	64 	63 	57 	64 	57 	52 	39 	28 	39 	24,' 
#'13 	25 	37 	66 	54 	45 	67 	63 	66 	67 	54 	37 	34 	49 	31,' 
#'16 	18 	48 	60 	61 	40 	42 	57 	58 	58 	55 	52 	46 	30 	27,' 
#'13 	25 	33 	51 	54 	42 	40 	48 	45 	30 	39 	28 	34 	30 	22,' 
#'10 	16 	45 	51 	39 	31 	49 	40 	42 	72 	40 	33 	36 	25 	25,' 
#'8 	13 	20 	32 	22 	26 	43 	35 	22 	34 	32 	28 	19 	20 	14,' 
#'7 	16 	13 	14 	20 	26 	14 	19 	20 	20 	19 	11 	16 	11 	16')


# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5+5+5
#cv0 = ('34 	34 	49 	96 	93 	79 78 	72 	79 	72 	67 	54 	43 	54 	39,' 
#'28 	40 	52 	81 	69 	60 	82 	78 	81 	82 	69 	52 	49 	64 	46,' 
#'26 	28 	58 	70 	71 	50 	52 	67 	68 	68 	65 	62 	56 	40 	37,' 
#'23 	35 	43 	61 	65 	52 	50 	58 	55 	40 	49 	38 	44 	40 	32,' 
#'20 	26 	55 	61 	49 	41 	59 	50 	52 	82 	50 	43 	46 	35 	35,' 
#'23 	28 	35 	47 	37 	41 	58 	50 	37 	49 	47 	43 	34 	35 	29,' 
#'22 	31 	28 	29 	35 	41 	29 	34 	35 	35 	34 	26 	31 	26 	31')

# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5+5+5
#cv0 = ('34 	34 	49 	96 	93 	79 78 	72 	79 	72 	67 	54 	43 	54 	39,' 
#'28 	40 	52 	81 	69 	60 	82 	78 	81 	82 	69 	52 	49 	64 	46,' 
#'31 	33 	63 	75 	76 	55 	57 	72 	73 	73 	70 	67 	61 	45 	42,' 
#'28 	40 	48 	66 	70 	57 	55 	63 	60 	45 	54 	43 	49 	45 	37,' 
#'25 	31 	60 	66 	54 	46 	64 	55 	57 	87 	55 	48 	51 	40 	40,' 
#'28 	33 	40 	52 	42 	46 	63 	55 	42 	54 	52 	48 	39 	40 	34,' 
#'27 	36 	33 	34 	40 	46 	34 	39 	40 	40 	39 	31 	36 	31 	36')

#构造的数据下界为10 解出来11 初始员工放11名,python求解237.4秒，用cplex求解需要1260.6秒 小4号案例
#cv0 = ('2 	13 	39 	52 	58 	35 58 	56 	37 	59 	76 	37 	36 	36 	35,' 
#'1 	34 	38 	54 	56 	58 	38 	50 	54 	56 	56 	33 	36 	34 	11,' 
#'2 	18 	33 	56 	59 	36 	39 	52 	38 	50 	51 	38 	30 	20 	30,' 
#'1 	14 	31 	75 	37 	35 	38 	34 	30 	35 	36 	34 	51 	36 	30,' 
#'1 	15 	30 	51 	53 	38 	35 	31 	33 	36 	51 	38 	35 	23 	13,' 
#'2 	10 	23 	35 	38 	36 	35 	31 	34 	36 	33 	20 	19	20 	18,' 
#'2 	11 	2 	15 	18 	19 	23 	35 	23 	21 	19 	19 	19 	18 	15')

# 5047群组2014/03/17--2014/03/23来电量*1.5+10+5+5+5 3600秒解不出来
#cv0 = ('34 	34 	49 	96 	93 	79 78 	72 	79 	72 	67 	54 	43 	54 	39,' 
#'28 	40 	52 	81 	69 	60 	82 	78 	81 	82 	69 	52 	49 	64 	46,' 
#'31 	33 	63 	75 	76 	55 	57 	72 	73 	73 	70 	67 	61 	45 	42,' 
#'28 	40 	48 	66 	70 	57 	55 	63 	60 	45 	54 	43 	49 	45 	37,' 
#'25 	31 	60 	66 	54 	46 	64 	55 	57 	87 	55 	48 	51 	40 	40,' 
#'28 	33 	40 	52 	42 	46 	63 	55 	42 	54 	52 	48 	39 	40 	34,' 
#'27 	36 	33 	34 	40 	46 	34 	39 	40 	40 	39 	31 	36 	31 	36')

##########接下来是构造的大规模案例###############################

#############大规模案例1#############45[32 31 32 31 31 30 30]下界44
#cv0 = ('202 	205 	224 	271 	268 	254 	253 	247 	254 	247 	242 	229 	218 	229 	214,' 
#'203 	215 	227 	256 	244 	235 	257 	253 	256 	257 	244 	227 	224 	239 	221,' 
#'206 	208 	238 	250 	251 	230 	232 	247 	248 	248 	245 	242 	236 	220 	217,' 
#'203 	215 	223 	241 	244 	232 	230 	238 	235 	220 	229 	218 	224 	220 	212,' 
#'200 	206 	235 	241 	229 	221 	239 	230 	232 	262 	230 	223 	226 	215 	215,' 
#'203 	208 	215 	227 	217 	221 	238 	230 	217 	229 	227 	223 	214 	215 	209,' 
#'202 	211 	208 	209 	215 	221 	209 	214 	215 	215 	214 	206 	211 	206 	211')


#############大规模案例2#############45【32 33 32 32 31 31 30】下界45
#cv0 = ('202 	213 	239 	252 	258 	235 258 	256 	237 	259 	276 	237 	236 	236 	235,' 
#'201 	234 	238 	254 	256 	258 	238 	250 	254 	256 	256 	233 	236 	234 	211,' 
#'202 	218 	233 	256 	259 	236 	239 	252 	238 	250 	251 	238 	230 	220 	230,' 
#'201 	214 	231 	275 	237 	235 	238 	234 	230 	235 	236 	234 	251 	236 	230,' 
#'201 	215 	230 	251 	253 	238 	235 	231 	233 	236 	251 	238 	235 	223 	213,' 
#'202 	210 	223 	235 	238 	236 	235 	231 	234 	236 	233 	220 	219	    220 	218,' 
#'202 	211 	202 	215 	218 	219 	223 	235 	223 	221 	219 	219 	219 	218 	215')

#############大规模案例3#############46[32 34 32 32 32 31 30]下界45
#cv0 = ('212 	215 	234 	281 	278 	264 	263 	257 	264 	257 	252 	239 	228 	239 	224,' 
#'213 	225 	237 	266 	254 	245 	267 	263 	266 	267 	254 	237 	234 	249 	231,' 
#'216 	218 	248 	260 	261 	240 	242 	257 	258 	258 	255 	252 	246 	230 	227,' 
#'213 	225 	233 	251 	254 	242 	240 	248 	245 	230 	239 	228 	234 	230 	222,' 
#'210 	216 	245 	251 	239 	231 	249 	240 	242 	272 	240 	233 	236 	225 	225,' 
#'208 	213 	220 	232 	222 	226 	243 	235 	222 	234 	232 	228 	219 	220 	214,' 
#'207 	216 	213 	214 	220 	226 	214 	219 	220 	220 	219 	211 	216 	211 	216')


#############大规模案例4#############48[35 35 34 34 34 33 33]下界48
#cv0 = ('227 	230 	249 	296 	293 	279 278 	272 	279 	272 	267 	254 	243 	254 	239,' 
#'228 	240 	252 	281 	269 	260 	282 	278 	281 	282 	269 	252 	249 	264 	246,' 
#'231 	233 	263 	275 	276 	255 	257 	272 	273 	273 	270 	267 	261 	245 	242,' 
#'228 	240 	248 	266 	269 	257 	255 	263 	260 	245 	254 	243 	249 	245 	237,' 
#'225 	231 	260 	266 	254 	246 	264 	255 	257 	287 	255 	248 	251 	240 	240,' 
#'228 	233 	240 	252 	242 	246 	263 	255 	242 	254 	252 	248 	239 	240 	234,' 
#'227 	236 	233 	234 	240 	246 	234 	239 	240 	240 	239 	231 	236 	231 	236')


#############大规模案例5#############48[34 34 34 33 33 33 32]下界47
cv0 = ('222 	225 	244 	291 	288 	274 273 	267 	274 	267 	262 	249 	238 	249 	234,' 
'223 	235 	247 	276 	264 	255 	277 	273 	276 	277 	264 	247 	244 	259 	241,' 
'226 	228 	258 	270 	271 	250 	252 	267 	268 	268 	265 	262 	256 	240 	237,' 
'223 	235 	243 	261 	265 	252 	250 	258 	255 	240 	249 	238 	244 	240 	232,' 
'220 	226 	255 	261 	249 	241 	259 	250 	252 	282 	250 	243 	246 	235 	235,' 
'223 	228 	235 	247 	237 	241 	258 	250 	237 	249 	247 	243 	234 	235 	229,' 
'222 	231 	228 	229 	235 	241 	229 	234 	235 	235 	234 	226 	231 	226 	231')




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

print("各天各时段在最低服务水平下所需要的最少员工列表",minstaffinglist)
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


while (time.time() - first_time <= 90 and nonoptiteration <= 100):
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






bestscheme00 = copy.deepcopy(bestscheme)
bestminstaffinglist000 = copy.deepcopy(bestminstaffinglist0)
beststaffinglist00 = copy.deepcopy(beststaffinglist)
bestsllist00 = copy.deepcopy(bestsllist)
bestglobalsl000 = copy.deepcopy(bestglobalsl0)  


bestscheme = copy.deepcopy(bestscheme00)
bestminstaffinglist0 = copy.deepcopy(bestminstaffinglist000)
beststaffinglist = copy.deepcopy(beststaffinglist00)
bestsllist = copy.deepcopy(bestsllist00)
bestglobalsl0 = copy.deepcopy(bestglobalsl000)


###########此处为添加员工阶段，若提供的员工数量多于所需的员工数量，则需要添加一定数量的员工#####
totalemployee = 61##################员工数量，可调
while totalemployee > len(bestscheme):
#    print("加上第%d名员工"%(len(bestscheme)))
    selectshift = np.random.randint(0,11) #随机生成一个大于等于0小于11的整数
#    print('选择的班次是:',selectshift)
    selectoffdays = selecttwodays() #随机生成两个不相等的[0,6]的整数列表
#    print('选择的两天休假列表是:',selectoffdays)
    bestminstaffinglist0 = updateminstaffinguncovered(selectshift,selectoffdays,bestminstaffinglist0)

    bestscheme.append([])
    for day in range(len(cv)):
        if day != selectoffdays[0] and day != selectoffdays[1]:
            bestscheme[len(bestscheme)-1].append(selectshift)
            
        if day == selectoffdays[0] or day == selectoffdays[1]:
            bestscheme[len(bestscheme)-1].append(-1) 
#    print('最优排班方案为:',bestscheme)


#print('最少人力需求覆盖情况列表变为:',bestminstaffinglist0)

beststaffinglist = schemezh(bestscheme) #排班方案scheme所对应的每天各个时段的人力供给
#print("每天各时段人力供给表为:",beststaffinglist)
           
bestsllist = sl(cv,beststaffinglist)
#print("各天各时段的服务水平为",bestsllist)
            
bestglobalsl0 = globalsl(bestsllist) #服务水平列表bestsllist0对应的全局服务水平
print("全局服务水平为",bestglobalsl0)

data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme周方案0.xls',bestscheme)
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段最少需求覆盖情况0.xls',bestminstaffinglist0)                
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的人力供给0.xls',beststaffinglist) 
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的服务水平0.xls',bestsllist) 


    
#bestscheme00 = copy.deepcopy(bestscheme)
#bestminstaffinglist000 = copy.deepcopy(bestminstaffinglist0)
#beststaffinglist00 = copy.deepcopy(beststaffinglist)
#bestsllist00 = copy.deepcopy(bestsllist)
#bestglobalsl000 = copy.deepcopy(bestglobalsl0)  
#
#
#bestscheme = copy.deepcopy(bestscheme00)
#bestminstaffinglist0 = copy.deepcopy(bestminstaffinglist000)
#beststaffinglist = copy.deepcopy(beststaffinglist00)
#bestsllist = copy.deepcopy(bestsllist00)
#bestglobalsl0 = copy.deepcopy(bestglobalsl000)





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


def empshift(x):######输入bestscheme0,输出各个员工当值的班次0,1表(行为员工编号，列为班次编号)
    a = []
    for i in range(len(x)):
        a.append([0 for i in range(len(cover))])
        for j in range(len(x[0])):
            if x[i][j] != -1:
                b = x[i][j]
                a[i][b] = 1
                break
    return a


def empwork(x): ####输入bestscheme0,输出各个员工当天是否上班的0,1表（行为员工编号，列为日期）
    a = []
    for i in range(len(x)):
        a.append([0 for i in range(len(x[0]))])
        for j in range(len(x[0])):
            if x[i][j] != -1:
                a[i][j] = 1
    return a

first_time = time.time()
iteration = 0 
nonoptiteration1 = 0
finalglobalsl = 0
globalslrec = []

timerec = []

while (time.time() - first_time <= 900 and nonoptiteration1 <= 300):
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
    
#    oper = 0
    oper = np.random.choice([3,4,5]) ###随机选择0-3中间的任意整数
    print("接下来选择第%d个邻域结构"%(oper))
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




####################################################第二种方式########################################################      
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
    

################################################第三种方式#############################################################
####相近的班次尝试进行周内转化#################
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


############################################第四种方式:随机选择毁坏重建一部分员工的排班方案###############################################
    if oper == 3:     
        selemployee = 3 ####选择重组员工排班方案的员工数量
        for employee in range(selemployee):       
            e0 = np.random.randint(0,len(bestscheme0))
#            print("删除第%d号员工"%(e0))
            s0 = shiftnum(bestscheme0,e0)
#            print("第%d号员工周内当值班次%d"%(e0,s0))
            for day in range(len(bestminstaffinglist00)):
                if bestscheme0[e0][day] != -1:
                    for interval in range(len(bestminstaffinglist00[0])):
                        if cover[s0][interval] == 1:
                            bestminstaffinglist00[day][interval] += 1             
#            print(bestminstaffinglist00)    
            del bestscheme0[e0]
#        print(bestscheme0)
#        print(bestminstaffinglist00)

        shift = [i for i in range(len(cover))] # 班次0-10        
        nbemployee = [i for i in range(0, 50)] #员工0-99（可调）                
        day = [i for i in range(len(bestminstaffinglist00))] #优化周期        
        interval = [i for i in range(len(cover[0]))] #时段集合        
        assign = [(i,j,k) for i in nbemployee for j in day for k in shift] #具体排班方案，是否某员工在某天当值某班次        
        assignds = [(i,j) for i in day for j in shift] # 某天当值某班次的员工数量               
        assigned = [(i,j) for i in nbemployee for j in day] # 某员工某天是否上班        
        supply = [(i,j) for i in day for j in interval] # 某天某时段的需求覆盖情况        
        mdl = Model('CC')
        xed = mdl.binary_var_dict(assigned,name='xed') # 0-1变量
        nds = mdl.continuous_var_dict(assignds,name='nds') # 连续变量
        xeds = mdl.binary_var_dict(assign,name='xeds') # 0-1变量
        xe = mdl.binary_var_dict(nbemployee,name='xe') # 0-1变量
        sup = mdl.continuous_var_dict(supply,name='sup') # 连续变量        
        mdl.minimize(mdl.sum(xe[i] for i in nbemployee))        
        mdl.add_constraints(mdl.sum(xeds[i,j,k]for k in shift) == xed[i,j]  for i,j in assigned) # 决策变量之间的关系
        mdl.add_constraints(mdl.sum(xeds[i,j,k]for i in nbemployee) == nds[j,k] for j,k in assignds) # 决策变量之间的关系
        mdl.add_constraints(mdl.sum(nds[i,j]*cover[j][k] for j in shift) == sup [i,k] for i,k in supply) # 决策变量之间的关系
        mdl.add_constraints(sup[i,j] >= bestminstaffinglist00[i][j] for i,j in supply) # 覆盖必须大于等于需求
        mdl.add_constraints(xe[i] >= xed[i,j] for i,j in assigned) # 覆盖必须大于等于需求
        mdl.add_constraints(mdl.sum(xeds[i,j,k] for j in day) >= mdl.sum(xed[i,j] for j in day) + (xeds[i,m,k] + xed[i,m] -2) * 10000 for i in nbemployee for m in day for k in shift) # 周内同班次
        mdl.add_constraints(mdl.sum(xed[i,j] for j in day) <= 5 for i in nbemployee) # 各员工周内上班小于5天        
        mdl.parameters.timelimit=120 # 运行时间不超过120秒
        solution=mdl.solve(log_output=True)
        mdl.get_solve_status()
#        print(solution.solve_status)
        obj = mdl.objective_value
#        print('此方案需要人数为',obj)                
    #    print(solution)      
    #    print(solution.solve_details)                     
        employday = [[i,j] for i,j in assigned if xed[i,j].solution_value > 0.9] # 各员工及其出席的日期的列表
        employdayshift =[[i,j,k] for i,j,k in assign if xeds[i,j,k].solution_value > 0.9] # 各员工出席的日期及班次的列表
        dayshift = [[nds[i,j].solution_value for j in shift] for i in day] #各天各班次出席的人数
        supply0 = [[sup[i,j].solution_value for j in interval] for i in day] # 各天各时段的需求覆盖情况
        employass = [i for i in nbemployee if xe[i].solution_value > 0.9] # 各员工及其出席的日期的列表                              
        if obj <= selemployee and obj != 0:
            bestscheme0.append([-1 for i in range(len(bestminstaffinglist00))])
            j = len(bestscheme0)
            n = employdayshift[0][1]
            bestscheme0[j-1][n] = employdayshift[0][2]
            for i in range(1,len(employdayshift)): 
                n = employdayshift[i][1]
                if employdayshift[i][0] == employdayshift[i-1][0]:
                    
                    bestscheme0[j-1][n] = employdayshift[i][2]
                if employdayshift[i][0] != employdayshift[i-1][0]:
                    bestscheme0.append([-1 for i in range(len(bestminstaffinglist00))])
                    j = len(bestscheme0)            
                    bestscheme0[j-1][n] = employdayshift[i][2]
#            print(bestscheme0)  
            for i in range(len(supply0)):
                for j in range(len(supply0[0])):
                    supply0[i][j] = round(supply0[i][j])
#            print('取整后的班次覆盖情况列表:',supply0)
  
            for day in range(len(bestminstaffinglist00)):
                for interval in range(len(bestminstaffinglist00[0])):
                    bestminstaffinglist00[day][interval] -= supply0[day][interval]                    
#            print(bestminstaffinglist00)
                    

            while totalemployee > len(bestscheme0):
            #    print("加上第%d名员工"%(len(bestscheme)))
                selectshift = np.random.randint(0,11) #随机生成一个大于等于0小于11的整数
            #    print('选择的班次是:',selectshift)
                selectoffdays = selecttwodays() #随机生成两个不相等的[0,6]的整数列表
            #    print('选择的两天休假列表是:',selectoffdays)
                bestminstaffinglist00 = updateminstaffinguncovered(selectshift,selectoffdays,bestminstaffinglist00)
            
                bestscheme0.append([])
                for day in range(len(cv)):
                    if day != selectoffdays[0] and day != selectoffdays[1]:
                        bestscheme0[len(bestscheme0)-1].append(selectshift)
                        
                    if day == selectoffdays[0] or day == selectoffdays[1]:
                        bestscheme0[len(bestscheme0)-1].append(-1) 
            #    print('最优排班方案为:',bestscheme)

            
            beststaffinglist0 = schemezh(bestscheme0)
#            print(beststaffinglist0)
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





###############第五个方式########
    if oper == 4:
        yes = empshift(bestscheme0) ####员工数*班次的0-1表，若员工周内当值该班次，则为1
#        print(yes)
        yed = empwork(bestscheme0) ####员工数*日期的0-1表，若员工周内上班，则为1
#        print(yed)
        
        selday = 3  ####选择删除的天数
        seldayset = []
        dayset = [1 for i in range(len(bestscheme0[0]))]
        for day in range(selday):
            day0 = np.random.randint(0,len(bestscheme0[0]))
            while dayset[day0] != 1:
                day0 = np.random.randint(0,len(bestscheme0[0]))
            dayset[day0] = 0
#            print("挑出来的第%d天"%(day0))
            seldayset.append(day0)
            for employee in range(len(yed)):
                if yed[employee][day0] != 0:
                    yed[employee][day0] = 0
                    updateminstaffing(day0,bestscheme0[employee][day0],bestminstaffinglist00)
                    bestscheme0[employee][day0] = -1
#        print(yed)
#        print(bestscheme0)
#        print(bestminstaffinglist00)
#        print(seldayset)  
        shift = [i for i in range(len(cover))] # 班次0-10       
        nbemployee = [i for i in range(0, len(bestscheme0))]
        day = [i for i in range(len(bestminstaffinglist00))] #优化周期      
        unseldayset = list(set(day) - (set(seldayset)))        
#        print(unseldayset)        
        employeeworkingdays = []
        for employee in range(len(bestscheme0)):           
            a = 0
            for day in unseldayset:
#                print("第%d号员工%d天"%(employee,day))
                if yed[employee][day] == 1:                    
                    a += 1
            employeeworkingdays.append(a)            
#        print(employeeworkingdays)
        interval = [i for i in range(len(cover[0]))] #时段集合
        assign = [(i,j,k) for i in nbemployee for j in seldayset for k in shift] #具体排班方案，是否某员工在某天当值某班次        
        assignds = [(i,j) for i in seldayset for j in shift] # 某天当值某班次的员工数量
        assigned = [(i,j) for i in nbemployee for j in seldayset] # 某员工某天是否上班        
        supply = [(i,j) for i in seldayset for j in interval] # 某天某时段的需求覆盖情况        
        mdl = Model('CC')
        xed = mdl.binary_var_dict(assigned,name='xed') # 0-1变量
        nds = mdl.continuous_var_dict(assignds,name='nds') # 连续变量
        xeds = mdl.binary_var_dict(assign,name='xeds') # 0-1变量
        xe = mdl.binary_var_dict(nbemployee,name='xe') # 0-1变量
        sup = mdl.continuous_var_dict(supply,name='sup') # 连续变量
        mdl.minimize(mdl.sum(xe[i] for i in nbemployee))           
        mdl.add_constraints(xeds[i,j,k] <= yes[i][k]  for i,j,k in assign) # 决策变量之间的关系
        mdl.add_constraints(mdl.sum(xeds[i,j,k]for i in nbemployee) == nds[j,k] for j,k in assignds) # 决策变量之间的关系
        mdl.add_constraints(mdl.sum(nds[i,j]*cover[j][k] for j in shift) == sup [i,k] for i,k in supply) # 决策变量之间的关系
        mdl.add_constraints(sup[i,j] >= bestminstaffinglist00[i][j] for i,j in supply) # 覆盖必须大于等于需求
        mdl.add_constraints(xe[i] >= xeds[i,j,k] for i,j,k in assign) # 覆盖必须大于等于需求        
        mdl.add_constraints(mdl.sum(xeds[i,j,k]for k in shift) == xed[i,j]  for i,j in assigned) # 决策变量之间的关系   
        mdl.add_constraints(mdl.sum(xed[i,j] for j in seldayset) +  employeeworkingdays[i] <= 5 for i in nbemployee) # 各员工周内上班小于5天        
        mdl.parameters.timelimit=120 # 运行时间不超过120秒
        solution=mdl.solve(log_output=True)
        mdl.get_solve_status()
#        print(solution.solve_status)
        obj = mdl.objective_value
#        print('此方案需要人数为',obj)       
#        print(solution)          
        employday = [[i,j] for i,j in assigned if xed[i,j].solution_value > 0.9] # 各员工及其出席的日期的列表
        employdayshift =[[i,j,k] for i,j,k in assign if xeds[i,j,k].solution_value > 0.9] # 各员工出席的日期及班次的列表
        dayshift = [[nds[i,j].solution_value for j in shift] for i in seldayset] #各天各班次出席的人数
        supply0 = [[sup[i,j].solution_value for j in interval] for i in seldayset] # 各天各时段的需求覆盖情况
        employass = [i for i in nbemployee if xe[i].solution_value > 0.9] # 各员工及其出席的日期的列表
        #
#        print('周内上班的各员工编号:',employass)
#        print('各员工编号+上班日期的列表:', employday)
#        print('各员工编号+上班日期及班次的列表:',employdayshift)
        #
#        for i in range(len(dayshift)):
#            for j in range(len(dayshift[0])):
#                dayshift[i][j] = round(dayshift[i][j])
#        print('取整后的各天各班次的个数列表:',dayshift)
#        
#        
#        for i in range(len(supply0)):
#            for j in range(len(supply0[0])):
#                supply0[i][j] = round(supply0[i][j])
#        print('取整后的班次覆盖情况列表:',supply0) 
        if obj <= len(bestscheme0):
            for i in range(len(employdayshift)):
                employee = employdayshift[i][0]
                day = employdayshift[i][1]
                shift = employdayshift[i][2]
                bestscheme0[employee][day] = shift
                updateminstaffing1(day,shift,bestminstaffinglist00)                                    
#            print(bestscheme0)
#            print(bestminstaffinglist00)        
            for employee in range(len(bestscheme0)):
                count = 0
                for day in range(len(bestscheme0[0])):
                    if bestscheme0[employee][day] != -1:
                        count += 1
                        
                if shiftnum(bestscheme0,employee) != -1:
                    s0 = shiftnum(bestscheme0,employee)
                    while count < 5:
                        selectday = np.random.randint(0,7)
                        while bestscheme0[employee][selectday] != -1:
                            selectday = np.random.randint(0,7)
                        bestscheme0[employee][selectday] = s0
                        updateminstaffing1(selectday,s0,bestminstaffinglist00)
                        count += 1
                        
                if shiftnum(bestscheme0,employee) == -1:
                    selectshift = np.random.randint(0,11) #随机生成一个大于等于0小于11的整数
            #    print('选择的班次是:',selectshift)
                    selectoffdays = selecttwodays() #随机生成两个不相等的[0,6]的整数列表
            #    print('选择的两天休假列表是:',selectoffdays)
                    bestminstaffinglist00 = updateminstaffinguncovered(selectshift,selectoffdays,bestminstaffinglist00)
            
                    for day in range(len(cv)):
                        if day != selectoffdays[0] and day != selectoffdays[1]:
                            bestscheme0[employee][day] = selectshift
                            
                        if day == selectoffdays[0] or day == selectoffdays[1]:
                            bestscheme0[employee][day] = -1                  
                  
            
            
            beststaffinglist0 = schemezh(bestscheme0)
#            print(beststaffinglist0)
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


########第六个操作算子#########
    if oper == 5:                   
        yes = empshift(bestscheme0) ####员工数*班次的0-1表，若员工周内当值该班次，则为1
#        print(yes)
        yed = empwork(bestscheme0) ####员工数*日期的0-1表，若员工天内上班，则为1
#        print(yed)       
        selemployee = 4 ####选择重组员工排班方案的员工数量
        employeeset = [1 for i in range(len(bestscheme0))]
        selemployeeset = []
        for employee in range(selemployee):
            employee0 = np.random.randint(0,len(bestscheme0))
            while employeeset[employee0] != 1:
                employee0 = np.random.randint(0,len(bestscheme0))
            employeeset[employee0] = 0
            selemployeeset.append(employee0)           
#        print(selemployeeset)
        selday = 3  ####选择删除的天数
        seldayset = []
        dayset = [1 for i in range(len(bestscheme0[0]))]
        for day in range(selday):
            day0 = np.random.randint(0,len(bestscheme0[0]))
            while dayset[day0] != 1:
                day0 = np.random.randint(0,len(bestscheme0[0]))
            dayset[day0] = 0
#            print("挑出来的第%d天"%(day0))
            seldayset.append(day0)
        for employee in selemployeeset: 
            for day in seldayset:
                if bestscheme0[employee][day] != -1:
                    yed[employee][day] = 0
                    updateminstaffing(day,bestscheme0[employee][day],bestminstaffinglist00)
                    bestscheme0[employee][day] = -1
#        print(yed)
#        print(bestscheme0)
#        print(bestminstaffinglist00)
#        print(seldayset)  
        shift = [i for i in range(len(cover))] # 班次0-10      
        nbemployee = selemployeeset
        day = [i for i in range(len(bestminstaffinglist00))] #优化周期
        unseldayset = list(set(day) - (set(seldayset)))        
#        print(unseldayset)
        employeeworkingdays = []
        for employee in range(len(bestscheme0)):           
            a = 0
            for day in unseldayset:
#                print("第%d号员工%d天"%(employee,day))
                if yed[employee][day] == 1:                    
                    a += 1
            employeeworkingdays.append(a)            
#        print(employeeworkingdays)
        interval = [i for i in range(len(cover[0]))] #时段集合        
        assign = [(i,j,k) for i in nbemployee for j in seldayset for k in shift] #具体排班方案，是否某员工在某天当值某班次        
        assignds = [(i,j) for i in seldayset for j in shift] # 某天当值某班次的员工数量
        assigned = [(i,j) for i in nbemployee for j in seldayset] # 某员工某天是否上班        
        supply = [(i,j) for i in seldayset for j in interval] # 某天某时段的需求覆盖情况        
        mdl = Model('CC')
        xed = mdl.binary_var_dict(assigned,name='xed') # 0-1变量
        nds = mdl.continuous_var_dict(assignds,name='nds') # 连续变量
        xeds = mdl.binary_var_dict(assign,name='xeds') # 0-1变量
        xe = mdl.binary_var_dict(nbemployee,name='xe') # 0-1变量
        sup = mdl.continuous_var_dict(supply,name='sup') # 连续变量       
        mdl.minimize(mdl.sum(xe[i] for i in nbemployee))        
        mdl.add_constraints(xeds[i,j,k] <= yes[i][k]  for i,j,k in assign) # 决策变量之间的关系
        mdl.add_constraints(mdl.sum(xeds[i,j,k]for i in nbemployee) == nds[j,k] for j,k in assignds) # 决策变量之间的关系
        mdl.add_constraints(mdl.sum(nds[i,j]*cover[j][k] for j in shift) == sup [i,k] for i,k in supply) # 决策变量之间的关系
        mdl.add_constraints(sup[i,j] >= bestminstaffinglist00[i][j] for i,j in supply) # 覆盖必须大于等于需求
        mdl.add_constraints(xe[i] >= xeds[i,j,k] for i,j,k in assign) # 覆盖必须大于等于需求        
        mdl.add_constraints(mdl.sum(xeds[i,j,k]for k in shift) == xed[i,j]  for i,j in assigned) # 决策变量之间的关系   
        mdl.add_constraints(mdl.sum(xed[i,j] for j in seldayset) +  employeeworkingdays[i] <= 5 for i in nbemployee) # 各员工周内上班小于5天        
        mdl.parameters.timelimit=120 # 运行时间不超过120秒
        solution=mdl.solve(log_output=True)
        mdl.get_solve_status()
#        print(solution.solve_status)
        obj = mdl.objective_value
#        print('此方案需要人数为',obj)
#        print(solution)          
        employday = [[i,j] for i,j in assigned if xed[i,j].solution_value > 0.9] # 各员工及其出席的日期的列表
        employdayshift =[[i,j,k] for i,j,k in assign if xeds[i,j,k].solution_value > 0.9] # 各员工出席的日期及班次的列表
        dayshift = [[nds[i,j].solution_value for j in shift] for i in seldayset] #各天各班次出席的人数
        supply0 = [[sup[i,j].solution_value for j in interval] for i in seldayset] # 各天各时段的需求覆盖情况
        employass = [i for i in nbemployee if xe[i].solution_value > 0.9] # 各员工及其出席的日期的列表
#        print('周内上班的各员工编号:',employass)
#        print('各员工编号+上班日期的列表:', employday)
#        print('各员工编号+上班日期及班次的列表:',employdayshift)
#        for i in range(len(dayshift)):
#            for j in range(len(dayshift[0])):
#                dayshift[i][j] = round(dayshift[i][j])
#        print('取整后的各天各班次的个数列表:',dayshift)
#        
#        
#        for i in range(len(supply0)):
#            for j in range(len(supply0[0])):
#                supply0[i][j] = round(supply0[i][j])
#        print('取整后的班次覆盖情况列表:',supply0) 
        if obj <= len(selemployeeset):
            for i in range(len(employdayshift)):
                employee = employdayshift[i][0]
                day = employdayshift[i][1]
                shift = employdayshift[i][2]
                bestscheme0[employee][day] = shift
                updateminstaffing1(day,shift,bestminstaffinglist00)
#            print(bestscheme0)
#            print(bestminstaffinglist00)        
            for employee in range(len(bestscheme0)):
                count = 0
                for day in range(len(bestscheme0[0])):
                    if bestscheme0[employee][day] != -1:
                        count += 1
                        
                if shiftnum(bestscheme0,employee) != -1:
                    s0 = shiftnum(bestscheme0,employee)
                    while count < 5:
                        selectday = np.random.randint(0,7)
                        while bestscheme0[employee][selectday] != -1:
                            selectday = np.random.randint(0,7)
                        bestscheme0[employee][selectday] = s0
                        updateminstaffing1(selectday,s0,bestminstaffinglist00)
                        count += 1
                        
                if shiftnum(bestscheme0,employee) == -1:
                    selectshift = np.random.randint(0,11) #随机生成一个大于等于0小于11的整数
            #    print('选择的班次是:',selectshift)
                    selectoffdays = selecttwodays() #随机生成两个不相等的[0,6]的整数列表
            #    print('选择的两天休假列表是:',selectoffdays)
                    bestminstaffinglist00 = updateminstaffinguncovered(selectshift,selectoffdays,bestminstaffinglist00)
            
                    for day in range(len(cv)):
                        if day != selectoffdays[0] and day != selectoffdays[1]:
                            bestscheme0[employee][day] = selectshift
                            
                        if day == selectoffdays[0] or day == selectoffdays[1]:
                            bestscheme0[employee][day] = -1             
            
             
            
            beststaffinglist0 = schemezh(bestscheme0)
#            print(beststaffinglist0)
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
    globalslrec.append(bestglobalsl0)
    
    if bestglobalsl0 > finalglobalsl:
        finalglobalsl = bestglobalsl0
        nonoptiteration1 = 0
    else:
        nonoptiteration1 += 1
        
        
   
    print("此时时间为",time.time()-first_time)
    timejiedian = time.time()-first_time
    timerec.append(timejiedian)
    print("截止此时服务水平为:",bestglobalsl0)   

    
    
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme周方案00.xls',bestscheme)
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段最少需求覆盖情况00.xls',bestminstaffinglist0)                
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的人力供给00.xls',beststaffinglist) 
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/最好的scheme对应的每天各时段的服务水平00.xls',bestsllist)    
    

timeglobalslrec = []    
for i in range(len(timerec)):
    timeglobalslrec.append([])
    timeglobalslrec[i].append(i+1)
    timeglobalslrec[i].append(timerec[i])
    timeglobalslrec[i].append(globalslrec[i])
    

    
data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/第二部分的收敛曲线.xls', timeglobalslrec)######毁灭三个员工的排班方案，修改1657行
#data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/第二部分的收敛曲线0.xls', timeglobalslrec)######毁灭一个员工的排班方案
#data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/第二部分的收敛曲线1.xls', timeglobalslrec)######毁灭五个员工的排班方案
#data_write('C:/Users/yue_xu/Desktop/已投论文/论文3/第二部分的收敛曲线2.xls', timeglobalslrec)######毁灭七个员工的排班方案      


        
    

