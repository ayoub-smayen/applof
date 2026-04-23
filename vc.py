# -*- coding: utf-8 -*-





import os

import re

import xlsxwriter

from statistics import *

import datetime







version = "V.0.2"

# C:\BRCM_43570\Wi-Fi et BT

#rep_log = "C:\Extraction"

#C:\BRCM_72180\Wi-Fi

#rep_log = "C:\Extraction\\BT"

rep_log = os.getcwd() + "\\logs"

# rep_log = "C://BRCM_72180Wi-Fi"

#rep_log = "C://BRCM_72180"

nom_log = ""

list_log_all = os.listdir(rep_log)

list_log2g = []

list_log5g = []

list_log6g = []

list_log1 = []

list_log2 = []

list_log3= []

for i in range(len(list_log_all)):        #Classification des logs selon leurs types

    ch = list_log_all[i]

    print(ch)

    c = "5G"

    c2 = "2G"

    c3 = "6G"

    if c2 in list_log_all[i]:

        list_log2g.append(ch)

    elif c in list_log_all[i]:

        list_log5g.append(ch)

    elif c3 in  list_log_all[i] :

        list_log6g.append(ch)

    else:

        with open(rep_log + "//" + list_log_all[i]) as log:

            log.seek(0, os.SEEK_END)

            if log.tell() > 31000:

                list_log1.append(list_log_all[i])

            else:

                list_log2.append(list_log_all[i])



#travail sur les logs 2G

step = ["Step"]

mes = ["Mesure"]

uni = ["Unité"]

min = ["Min"]

max = ["Max"]

it = ["IT"]

mesmin = ["Mesure min"]

moy = ["Moyenne"]

mesmax = ["Mesure max"]

eten = ["Etendue"]

ic = ["IC"]

cp = ["CP"]

cpk = ["CPK"]

res = ["Résultat"]

steps = ["","Step"]

mess = ["","Mesures"]

for i in range(len(list_log2g)):                     #Extractions des steps et mesures

    if list_log2g[i][-8] == "F":

        i += 1

    else:

        with open(rep_log + "//" + list_log2g[i]) as log:

            for line in log:

                z = re.findall("\_\_", line)

                mm = ''

                if z:

                    ch = line

                    st = ''

                    for i in range(len(ch)):

                        if ch[i] == '_' and ch[i + 1] == '_':

                            break

                        else:

                            st = st + ch[i]

                x = re.findall("\(\s", line)

                y = re.findall("\,\s\d", line)

                if x or y:

                    ch = line

                    t = len(ch) - 2

                    if ch[t] != '.':

                        mm = line

                        step.append(st)

                        m = mm.split()

                        mes.append(m[0])

                        uni.append(m[3])

                        if len(m) == 6:

                            mi = re.findall("\,\)", m[5])

                            if mi:

                                mini = ''

                                r = len(m[5])

                                for i in range(r - 2):

                                    strr = m[5]

                                    mini = mini + strr[i]

                                min.append(mini)

                                max.append('')

                            else:

                                min.append('')

                                maxi = ''

                                r = len(m[5])

                                for i in range(r - 1):

                                    strr = m[5]

                                    maxi = maxi + strr[i]

                                max.append(maxi)

                        else:

                            r = len(m[5])

                            mini = ''

                            for i in range(r - 1):

                                strr = m[5]

                                mini = mini + strr[i]

                            min.append(mini)

                            maxi = ''

                            r = len(m[6])

                            for i in range(r - 1):

                                strr = m[6]

                                maxi = maxi + strr[i]

                            max.append(maxi)

        break

i = 0

col = []

col.append(step)

col.append(mes)

for nom_log2g in list_log2g:                    #Extraction des valeurs, unités, minimum et maximum

    val = [nom_log2g[:11]]

    with open(rep_log + "//" + nom_log2g) as log:

        for line in log:

            x = re.findall("\(\s", line)

            y = re.findall("\,\s\d", line)

            if x or y:

                ch = line

                t = len(ch) - 2

                if ch[t] != '.':

                    mm = line

                    m = mm.split()

                    val.append(m[2])

    col.append(val)

col.append(uni)

col.append(min)

col.append(max)

for i in range(1, len(min)):

    if max[i] == "" or min[i] == "":

        it.append("infini")

    else:

        x = float(max[i]) - float(min[i])

        it.append(x)

col.append(it)

for i in range(2, len(col)-4):

   for j in range(1, len(col[i])):

       if len(mesmin) < j+1:

           mesmin.append(float(col[i][j]))

       else:

           if float(mesmin[j]) > float(col[i][j]):

               mesmin[j] = col[i][j]

col.append(mesmin)

for i in range(1, len(step)):

    moyy = 0

    coef = 0

    for j in range(2, len(col)-5):

        if len(col[j]) >= i+1:

            moyy = float(col[j][i]) + moyy

            coef += 1

    moyy = moyy / coef

    moy.append(round(moyy,2))

col.append(moy)

for i in range(2, len(col)-6):

   for j in range(1, len(col[i])):

       if len(mesmax) < j+1:

           mesmax.append(float(col[i][j]))

       else:

           if float(mesmax[j]) < float(col[i][j]):

               mesmax[j] = col[i][j]

col.append(mesmax)

for i in range(1,len(mesmax)):

    eten.append(round(float(mesmax[i])-float(mesmin[i]),2))

col.append(eten)

for i in range(1, len(moy)):

    lis = []

    for j in range(2, len(col)-8):

         if len(col[j]) >= i+1:

            lis.append(float(col[j][i]))

    ic.append(round(stdev(lis),2))

col.append(ic)

for i in range(1, len(it)):

    if it[i] == 'infini' or ic[i] == 0:

        cp.append("ERREUR")

    else:

        cp.append(round(float(it[i])/(6*ic[i]),2))

col.append(cp)

for i in range(1, len(min)):

    if ic[i] == 0:

        cpk.append("ERREUR")

    elif max[i] == '':

        cpk.append(round((float(moy[i])-float(min[i]))/(3*ic[i]),2))

    elif min[i] == "":

        cpk.append(round((float(max[i]) - float(moy[i])) / (3 * ic[i]), 2))

    else:

        x = (float(max[i]) - float(moy[i])) / (3 * ic[i])

        y = (float(moy[i]) - float(min[i])) / (3 * ic[i])

        if x < y:

            cpk.append(round(x,2))

        else:

            cpk.append(round(y,2))

col.append(cpk)

for i in range(1,len(cpk)):

    if cpk[i] == "ERREUR":

        res.append("ERREUR")

    else:

        if float(cpk[i]) < 1.33:

            res.append("INSUFFISANT")

        elif 1.33 < float(cpk[i]) < 1.67:

            res.append("ACCEPTABLE")

        elif 1.67 < float(cpk[i]) < 2:

            res.append("SATISFAISANT")

        else:

            res.append("EXCELLENT")

col.append(res)

if len(list_log2g) >= 1:                   #Création Excel des logs 2G

    x = datetime.datetime.now()

    date_time = x.strftime("%m_%d_%Y_%H_%M_%S")

    workbook = xlsxwriter.Workbook(date_time + '_Capabilité_2G_'+ version +'.xlsx')

    a = date_time + '_Capabilité_2G_'+ version

    worksheet = workbook.add_worksheet()

    vert = workbook.add_format({"bg_color": "#00ff00"})

    rouge = workbook.add_format({"bg_color": "#ff0000"})

    orange = workbook.add_format({"bg_color": "#ffa500"})

    jaune = workbook.add_format({"bg_color": "#ffff00"})

    row = 0

    ii = len(col)

    for i in range(0, 2):

        for j in col[i]:

            worksheet.write(row, i, j)

            row += 1

        row = 0

    for i in range(ii - 12, ii - 1):

        for j in col[i]:

            worksheet.write(row, i, j)

            row += 1

        row = 0



    for i in range(2, ii - 12):

        for j in range(0, 1):

            worksheet.write(j, i, col[i][j])

        for j in range(1, len(col[i])):

            if max[j] == "":

                if float(col[i][j]) < float(min[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

            elif min[j] == "":

                if float(col[i][j]) > float(max[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

            else:

                if float(col[i][j]) < float(min[j]) or float(col[i][j]) > float(max[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

    for j in range(0, 1):

        worksheet.write(j, ii - 1, res[j])

    for j in range(1, len(res)):

        if res[j] == "INSUFFISANT":

            worksheet.write(j, ii - 1, res[j], rouge)

        elif res[j] == "ACCEPTABLE":

            worksheet.write(j, ii - 1, res[j], orange)

        elif res[j] == "SATISFAISANT":

            worksheet.write(j, ii - 1, res[j], jaune)

        elif res[j] == "EXCELLENT":

            worksheet.write(j, ii - 1, res[j], vert)

        else:

            worksheet.write(j, ii - 1, res[j])

    workbook.close()

else:

    a = ""



#Temps 2G:

colt = []

steps = ["","Step"]

mess = ["","Mesures"]

for i in range(len(list_log2g)):              #Extraction des steps

    if list_log2g[i][-8] == "F":

        i += 1

    else:

        with open(rep_log + "//" + list_log2g[i]) as log:

            for line in log:

                z = re.findall("\_\_", line)

                mm = ''

                if z:

                    ch = line

                    st = ''

                    for i in range(len(ch)):

                        if ch[i] == '_' and ch[i + 1] == '_':

                            break

                        else:

                            st = st + ch[i]

                    steps.append(st)

                    mess.append("Time")

                    steps.append(st)

                    mess.append("Retry")

        break

steps.append("Flow Run Time")

colt.append(steps)

colt.append(mess)

for i in (list_log2g):                    #Extraction du FlowRunTime,temps et retry correspondants au steps

    colo =[i[:11]]

    if i[-8] == "F":

        colo.append("Failed")

    else:

        colo.append("Passed")

    with open(rep_log + "//" + i) as log:

        for line in log:

            z = re.findall("\_\_", line)

            if z:

                ret = ''

                time = ''

                ch = line

                st = ''

                for i in range(len(ch)):

                    if ch[i] == '_' and ch[i + 1] == '_':

                        break

                    else:

                        st = st + ch[i]

            x = re.findall("\-\-\>",line)

            if x:

                m = line.split()

                if len(m) < 6:

                    ret = m[4]

                else:

                    ret = m[5]

            if line.__contains__("Test Time"):

                m = line.split()

                time = m[3] + m[4]

                colo.append(time)

                colo.append((ret))

            if line.__contains__("Flow Run Time"):

                m = line.split()

                frt = m[3]+ m[4]

                colo.append(frt)

        colt.append(colo)

try:

    if len(colt[0]) > len(colt[2]):

        for i in range(0,4):

            del colt[0][32]

            del colt[1][32]

except:

    pass

x = datetime.datetime.now()

date_time = x.strftime("%m_%d_%Y_%H_%M_%S")

if len(list_log2g) >= 1:

    workbook = xlsxwriter.Workbook(date_time+'Temps_2G_'+version +'.xlsx')      #Création Excel Temps2G

    worksheet = workbook.add_worksheet()

    vert = workbook.add_format({"bg_color": "#00ff00"})

    rouge = workbook.add_format({"bg_color": "#ff0000"})

    gris = workbook.add_format({"bg_color": "#808080"})

    for i in range(0,2):

        for j in range(len(colt[i])):

            worksheet.write(j, i, colt[i][j])

    for i in range(2,len(colt)):

        for j in range(len(colt[i])):

            if j == 1:

                if colt[i][j] == "Failed":

                    worksheet.write(j, i, colt[i][j],rouge)

                else:

                    worksheet.write(j, i, colt[i][j], vert)

            elif colt[i][j] == "":

                worksheet.write(j, i, colt[i][j],gris)

            elif colt[i][j][0] == ":":

                worksheet.write(j, i, colt[i][j][1:len(colt[i][j])])

            else:

                worksheet.write(j, i, colt[i][j])



    workbook.close()

#travail sur les logs 5G

step = ["Step"]

mes = ["Mesure"]

uni = ["Unité"]

min = ["Min"]

max = ["Max"]

it = ["IT"]

mesmin = ["Mesure min"]

moy = ["Moyenne"]

mesmax = ["Mesure max"]

eten = ["Etendue"]

ic = ["IC"]

cp = ["CP"]

cpk = ["CPK"]

res = ["Résultat"]

for i in range(len(list_log5g)):

    if list_log5g[i][-8] == "F":

        i += 1

    else:

        with open(rep_log + "//" + list_log5g[i]) as log:

            for line in log:

                z = re.findall("\_\_", line)

                mm = ''

                if z:

                    ch = line

                    st = ''

                    for i in range(len(ch)):

                        if ch[i] == '_' and ch[i + 1] == '_':

                            break

                        else:

                            st = st + ch[i]

                x = re.findall("\(\s", line)

                y = re.findall("\,\s\d", line)

                if x or y:

                    ch = line

                    t = len(ch) - 2

                    if ch[t] != '.':

                        mm = line

                        step.append(st)

                        m = mm.split()

                        mes.append(m[0])

                        uni.append(m[3])

                        if len(m) == 6:

                            mi = re.findall("\,\)", m[5])

                            if mi:

                                mini = ''

                                r = len(m[5])

                                for i in range(r - 2):

                                    strr = m[5]

                                    mini = mini + strr[i]

                                min.append(mini)

                                max.append('')

                            else:

                                min.append('')

                                maxi = ''

                                r = len(m[5])

                                for i in range(r - 1):

                                    strr = m[5]

                                    maxi = maxi + strr[i]

                                max.append(maxi)

                        else:

                            r = len(m[5])

                            mini = ''

                            for i in range(r - 1):

                                strr = m[5]

                                mini = mini + strr[i]

                            min.append(mini)

                            maxi = ''

                            r = len(m[6])

                            for i in range(r - 1):

                                strr = m[6]

                                maxi = maxi + strr[i]

                            max.append(maxi)

        break

i = 0

col = []

col.append(step)

col.append(mes)

for nom_log5g in list_log5g:

    val = [nom_log5g[:11]]

    with open(rep_log + "//" + nom_log5g) as log:

        for line in log:

            z = re.findall("\_\_", line)

            if z:

                ret = ''

                time = ''

                ch = line

                st = ''

                for i in range(len(ch)):

                    if ch[i] == '_' and ch[i + 1] == '_':

                        break

                    else:

                        st = st + ch[i]

            x = re.findall("\(\s", line)

            y = re.findall("\,\s\d", line)

            if x or y:

                ch = line

                t = len(ch) - 2

                if ch[t] != '.':

                    mm = line

                    m = mm.split()

                    print(m[2])

                    val.append(m[2])



col.append(val)

print(val)

col.append(uni)

col.append(min)

col.append(max)

for i in range(1, len(min)):

    if max[i] == "" or min[i] == "":

        it.append("infini")

    else:

        x = float(max[i]) - float(min[i])

        it.append(x)

col.append(it)

for i in range(2, len(col)-4):

   for j in range(1, len(col[i])):

       if len(mesmin) < j+1:

           mesmin.append(float(col[i][j]))

       else:

           if float(mesmin[j]) > float(col[i][j]):

               mesmin[j] = col[i][j]

col.append(mesmin)

for i in range(1, len(step)):

    moyy = 0

    coef = 0

    for j in range(2, len(col)-5):

        if len(col[j]) >= i+1:

            moyy = float(col[j][i]) + moyy

            coef += 1

    moyy = moyy / coef

    moy.append(round(moyy,2))

col.append(moy)

for i in range(2, len(col)-6):

   for j in range(1, len(col[i])):

       if len(mesmax) < j+1:

           mesmax.append(float(col[i][j]))

       else:

           if float(mesmax[j]) < float(col[i][j]):

               mesmax[j] = col[i][j]

col.append(mesmax)

for i in range(1,len(mesmax)):

    eten.append(round(float(mesmax[i])-float(mesmin[i]),2))

col.append(eten)

for i in range(1, len(moy)):

    lis = []

    for j in range(2, len(col)-8):

         if len(col[j]) >= i+1:

            lis.append(float(col[j][i]))

           

    try :

        ic.append(round(stdev(lis),2))

    except:

        ic.append(0)

col.append(ic)

for i in range(1, len(it)):

    if it[i] == 'infini' or ic[i] == 0:

        cp.append("ERREUR")

    else:

        cp.append(round(float(it[i])/(6*ic[i]),2))

col.append(cp)

for i in range(1, len(min)):

    if ic[i] == 0:

        cpk.append("ERREUR")

    elif max[i] == '':

        cpk.append(round((float(moy[i])-float(min[i]))/(3*ic[i]),2))

    elif min[i] == "":

        cpk.append(round((float(max[i]) - float(moy[i])) / (3 * ic[i]), 2))

    else:

        x = (float(max[i]) - float(moy[i])) / (3 * ic[i])

        y = (float(moy[i]) - float(min[i])) / (3 * ic[i])

        if x < y:

            cpk.append(round(x,2))

        else:

            cpk.append(round(y,2))

col.append(cpk)

for i in range(1, len(cpk)):

    if cpk[i] == "ERREUR":

        res.append("ERREUR")

    else:

        if float(cpk[i]) < 1.33:

            res.append("INSUFFISANT")

        elif 1.33 < float(cpk[i]) < 1.67:

            res.append("ACCEPTABLE")

        elif 1.67 < float(cpk[i]) < 2:

            res.append("SATISFAISANT")

        else:

            res.append("EXCELLENT")

col.append(res)

if len(list_log5g) >= 1:

    x = datetime.datetime.now()

    date_time = x.strftime("%m_%d_%Y_%H_%M_%S")

    workbook = xlsxwriter.Workbook(date_time+ '_Capabilité_5G_'+version +'.xlsx')

    b = date_time + '_Capabilité_5G_'+version

    worksheet = workbook.add_worksheet()

    vert = workbook.add_format({"bg_color": "#00ff00"})

    rouge = workbook.add_format({"bg_color": "#ff0000"})

    orange = workbook.add_format({"bg_color": "#ffa500"})

    jaune = workbook.add_format({"bg_color": "#ffff00"})

    row = 0

    ii = len(col)

    for i in range(0, 2):

        for j in col[i]:

            worksheet.write(row, i, j)

            row += 1

        row = 0

    for i in range(ii - 12, ii - 1):

        for j in col[i]:

            worksheet.write(row, i, j)

            row += 1

        row = 0

    for i in range(2, ii - 12):

        for j in range(0, 1):

            worksheet.write(j, i, col[i][j])

        for j in range(1, len(col[i])):

            if max[j] == "":

                if float(col[i][j]) < float(min[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

            elif min[j] == "":

                if float(col[i][j]) > float(max[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

            else:

                if float(col[i][j]) < float(min[j]) or float(col[i][j]) > float(max[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)



    for j in range(0, 1):

        worksheet.write(j, ii - 1, res[j])

    for j in range(1, len(res)):

        if res[j] == "INSUFFISANT":

            worksheet.write(j, ii - 1, res[j], rouge)

        elif res[j] == "ACCEPTABLE":

            worksheet.write(j, ii - 1, res[j], orange)

        elif res[j] == "SATISFAISANT":

            worksheet.write(j, ii - 1, res[j], jaune)

        elif res[j] == "EXCELLENT":

            worksheet.write(j, ii - 1, res[j], vert)

        else:

            worksheet.write(j, ii - 1, res[j])

    workbook.close()

else:

    b = ""

#Temps 5G:

colt = []

steps = ["","Step"]

mess = ["","Mesures"]

for i in range(len(list_log5g)):

    if list_log5g[i][-8] == "F":

        i += 1

    else:

        with open(rep_log + "//" + list_log5g[i]) as log:

            for line in log:

                z = re.findall("\_\_", line)

                mm = ''

                if z:

                    ch = line

                    st = ''

                    for i in range(len(ch)):

                        if ch[i] == '_' and ch[i + 1] == '_':

                            break

                        else:

                            st = st + ch[i]

                    steps.append(st)

                    mess.append("Time")

                    steps.append(st)

                    mess.append("Retry")

        break

steps.append("Flow Run Time")

colt.append(steps)

colt.append(mess)

for i in (list_log5g):

    colo =[i[:11]]

    if i[-8] == "F":

        colo.append("Failed")

    else:

        colo.append("Passed")

    with open(rep_log + "//" + i) as log:

        for line in log:

            z = re.findall("\_\_", line)

            if z:

                ret = ''

                time = ''

                ch = line

                st = ''

                for i in range(len(ch)):

                    if ch[i] == '_' and ch[i + 1] == '_':

                        break

                    else:

                        st = st + ch[i]

            x = re.findall("\-\-\>",line)

            if x:

                m = line.split()

                if len(m) < 6:

                    ret = m[4]

                else:

                    ret = m[5]

            if line.__contains__("Test Time"):

                m = line.split()

                time = m[3] + m[4]

                colo.append(time)

                colo.append((ret))

            if line.__contains__("Flow Run Time"):

                m = line.split()

                frt = m[3]+ m[4]

                colo.append(frt)

        colt.append(colo)

try:

    if len(colt[0]) > len(colt[2]):

        for i in range(0,12):

            del colt[0][40]

            del colt[1][40]

except:

    pass

if len(list_log5g) >= 1:

    workbook = xlsxwriter.Workbook(date_time+'Temps_5G_'+version +'.xlsx')

    worksheet = workbook.add_worksheet()

    vert = workbook.add_format({"bg_color": "#00ff00"})

    rouge = workbook.add_format({"bg_color": "#ff0000"})

    gris = workbook.add_format({"bg_color": "#808080"})

    for i in range(0,2):

        for j in range(len(colt[i])):

            worksheet.write(j, i, colt[i][j])

    for i in range(2,len(colt)):

        for j in range(len(colt[i])):

            if j == 1:

                if colt[i][j] == "Failed":

                    worksheet.write(j, i, colt[i][j],rouge)

                else:

                    worksheet.write(j, i, colt[i][j], vert)

            elif colt[i][j] == "":

                worksheet.write(j, i, colt[i][j],gris)

            elif colt[i][j][0] == ":":

                worksheet.write(j, i, colt[i][j][1:len(colt[i][j])])

            else:

                worksheet.write(j, i, colt[i][j])



    workbook.close()





#6g log





step = ["Step"]

mes = ["Mesure"]

uni = ["Unité"]

min = ["Min"]

max = ["Max"]

it = ["IT"]

mesmin = ["Mesure min"]

moy = ["Moyenne"]

mesmax = ["Mesure max"]

eten = ["Etendue"]

ic = ["IC"]

cp = ["CP"]

cpk = ["CPK"]

res = ["Résultat"]

for i in range(len(list_log6g)):

    if list_log6g[i][-8] == "F":

        i += 1

    else:

        with open(rep_log + "//" + list_log6g[i]) as log:

            for line in log:

                z = re.findall("\_\_", line)

                mm = ''

                if z:

                    ch = line

                    st = ''

                    for i in range(len(ch)):

                        if ch[i] == '_' and ch[i + 1] == '_':

                            break

                        else:

                            st = st + ch[i]

                x = re.findall("\(\s", line)

                y = re.findall("\,\s\d", line)

                if x or y:

                    ch = line

                    t = len(ch) - 2

                    if ch[t] != '.':

                        mm = line

                        step.append(st)

                        m = mm.split()

                        mes.append(m[0])

                        uni.append(m[3])

                        if len(m) == 6:

                            mi = re.findall("\,\)", m[5])

                            if mi:

                                mini = ''

                                r = len(m[5])

                                for i in range(r - 2):

                                    strr = m[5]

                                    mini = mini + strr[i]

                                min.append(mini)

                                max.append('')

                            else:

                                min.append('')

                                maxi = ''

                                r = len(m[5])

                                for i in range(r - 1):

                                    strr = m[5]

                                    maxi = maxi + strr[i]

                                max.append(maxi)

                        else:

                            r = len(m[5])

                            mini = ''

                            for i in range(r - 1):

                                strr = m[5]

                                mini = mini + strr[i]

                            min.append(mini)

                            maxi = ''

                            r = len(m[6])

                            for i in range(r - 1):

                                strr = m[6]

                                maxi = maxi + strr[i]

                            max.append(maxi)

        break

i = 0

col = []

col.append(step)

col.append(mes)

for nom_log5g in list_log6g:

    val = [nom_log5g[:11]]

    with open(rep_log + "//" + nom_log5g) as log:

        for line in log:

            z = re.findall("\_\_", line)

            if z:

                ret = ''

                time = ''

                ch = line

                st = ''

                for i in range(len(ch)):

                    if ch[i] == '_' and ch[i + 1] == '_':

                        break

                    else:

                        st = st + ch[i]

            x = re.findall("\(\s", line)

            y = re.findall("\,\s\d", line)

            if x or y:

                ch = line

                t = len(ch) - 2

                if ch[t] != '.':

                    mm = line

                    m = mm.split()

                    print(m[2])

                    val.append(m[2])



col.append(val)

print(val)

col.append(uni)

col.append(min)

col.append(max)

for i in range(1, len(min)):

    if max[i] == "" or min[i] == "":

        it.append("infini")

    else:

        x = float(max[i]) - float(min[i])

        it.append(x)

col.append(it)

for i in range(2, len(col)-4):

   for j in range(1, len(col[i])):

       if len(mesmin) < j+1:

           mesmin.append(float(col[i][j]))

       else:

           if float(mesmin[j]) > float(col[i][j]):

               mesmin[j] = col[i][j]

col.append(mesmin)

for i in range(1, len(step)):

    moyy = 0

    coef = 0

    for j in range(2, len(col)-5):

        if len(col[j]) >= i+1:

            moyy = float(col[j][i]) + moyy

            coef += 1

    moyy = moyy / coef

    moy.append(round(moyy,2))

col.append(moy)

for i in range(2, len(col)-6):

   for j in range(1, len(col[i])):

       if len(mesmax) < j+1:

           mesmax.append(float(col[i][j]))

       else:

           if float(mesmax[j]) < float(col[i][j]):

               mesmax[j] = col[i][j]

col.append(mesmax)

for i in range(1,len(mesmax)):

    eten.append(round(float(mesmax[i])-float(mesmin[i]),2))

col.append(eten)

for i in range(1, len(moy)):

    lis = []

    for j in range(2, len(col)-8):

         if len(col[j]) >= i+1:

            lis.append(float(col[j][i]))

           

    try :

        ic.append(round(stdev(lis),2))

    except:

        ic.append(0)

col.append(ic)

for i in range(1, len(it)):

    if it[i] == 'infini' or ic[i] == 0:

        cp.append("ERREUR")

    else:

        cp.append(round(float(it[i])/(6*ic[i]),2))

col.append(cp)

for i in range(1, len(min)):

    if ic[i] == 0:

        cpk.append("ERREUR")

    elif max[i] == '':

        cpk.append(round((float(moy[i])-float(min[i]))/(3*ic[i]),2))

    elif min[i] == "":

        cpk.append(round((float(max[i]) - float(moy[i])) / (3 * ic[i]), 2))

    else:

        x = (float(max[i]) - float(moy[i])) / (3 * ic[i])

        y = (float(moy[i]) - float(min[i])) / (3 * ic[i])

        if x < y:

            cpk.append(round(x,2))

        else:

            cpk.append(round(y,2))

col.append(cpk)

for i in range(1, len(cpk)):

    if cpk[i] == "ERREUR":

        res.append("ERREUR")

    else:

        if float(cpk[i]) < 1.33:

            res.append("INSUFFISANT")

        elif 1.33 < float(cpk[i]) < 1.67:

            res.append("ACCEPTABLE")

        elif 1.67 < float(cpk[i]) < 2:

            res.append("SATISFAISANT")

        else:

            res.append("EXCELLENT")

col.append(res)

if len(list_log6g) >= 1:

    x = datetime.datetime.now()

    date_time = x.strftime("%m_%d_%Y_%H_%M_%S")

    workbook = xlsxwriter.Workbook(date_time+ '_Capabilité_6G_'+version +'.xlsx')

    b = date_time + '_Capabilité_6G_'+version

    worksheet = workbook.add_worksheet()

    vert = workbook.add_format({"bg_color": "#00ff00"})

    rouge = workbook.add_format({"bg_color": "#ff0000"})

    orange = workbook.add_format({"bg_color": "#ffa500"})

    jaune = workbook.add_format({"bg_color": "#ffff00"})

    row = 0

    ii = len(col)

    for i in range(0, 2):

        for j in col[i]:

            worksheet.write(row, i, j)

            row += 1

        row = 0

    for i in range(ii - 12, ii - 1):

        for j in col[i]:

            worksheet.write(row, i, j)

            row += 1

        row = 0

    for i in range(2, ii - 12):

        for j in range(0, 1):

            worksheet.write(j, i, col[i][j])

        for j in range(1, len(col[i])):

            if max[j] == "":

                if float(col[i][j]) < float(min[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

            elif min[j] == "":

                if float(col[i][j]) > float(max[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

            else:

                if float(col[i][j]) < float(min[j]) or float(col[i][j]) > float(max[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)



    for j in range(0, 1):

        worksheet.write(j, ii - 1, res[j])

    for j in range(1, len(res)):

        if res[j] == "INSUFFISANT":

            worksheet.write(j, ii - 1, res[j], rouge)

        elif res[j] == "ACCEPTABLE":

            worksheet.write(j, ii - 1, res[j], orange)

        elif res[j] == "SATISFAISANT":

            worksheet.write(j, ii - 1, res[j], jaune)

        elif res[j] == "EXCELLENT":

            worksheet.write(j, ii - 1, res[j], vert)

        else:

            worksheet.write(j, ii - 1, res[j])

    workbook.close()

else:

    b = ""

#Temps 5G:

colt = []

steps = ["","Step"]

mess = ["","Mesures"]

for i in range(len(list_log6g)):

    if list_log6g[i][-8] == "F":

        i += 1

    else:

        with open(rep_log + "//" + list_log6g[i]) as log:

            for line in log:

                z = re.findall("\_\_", line)

                mm = ''

                if z:

                    ch = line

                    st = ''

                    for i in range(len(ch)):

                        if ch[i] == '_' and ch[i + 1] == '_':

                            break

                        else:

                            st = st + ch[i]

                    steps.append(st)

                    mess.append("Time")

                    steps.append(st)

                    mess.append("Retry")

        break

steps.append("Flow Run Time")

colt.append(steps)

colt.append(mess)

for i in (list_log6g):

    colo =[i[:11]]

    if i[-8] == "F":

        colo.append("Failed")

    else:

        colo.append("Passed")

    with open(rep_log + "//" + i) as log:

        for line in log:

            z = re.findall("\_\_", line)

            if z:

                ret = ''

                time = ''

                ch = line

                st = ''

                for i in range(len(ch)):

                    if ch[i] == '_' and ch[i + 1] == '_':

                        break

                    else:

                        st = st + ch[i]

            x = re.findall("\-\-\>",line)

            if x:

                m = line.split()

                if len(m) < 6:

                    ret = m[4]

                else:

                    ret = m[5]

            if line.__contains__("Test Time"):

                m = line.split()

                time = m[3] + m[4]

                colo.append(time)

                colo.append((ret))

            if line.__contains__("Flow Run Time"):

                m = line.split()

                frt = m[3]+ m[4]

                colo.append(frt)

        colt.append(colo)

try:

    if len(colt[0]) > len(colt[2]):

        for i in range(0,12):

            del colt[0][40]

            del colt[1][40]

except:

    pass

if len(list_log6g) >= 1:

    workbook = xlsxwriter.Workbook(date_time+'Temps_6G_'+version +'.xlsx')

    worksheet = workbook.add_worksheet()

    vert = workbook.add_format({"bg_color": "#00ff00"})

    rouge = workbook.add_format({"bg_color": "#ff0000"})

    gris = workbook.add_format({"bg_color": "#808080"})

    for i in range(0,2):

        for j in range(len(colt[i])):

            worksheet.write(j, i, colt[i][j])

    for i in range(2,len(colt)):

        for j in range(len(colt[i])):

            if j == 1:

                if colt[i][j] == "Failed":

                    worksheet.write(j, i, colt[i][j],rouge)

                else:

                    worksheet.write(j, i, colt[i][j], vert)

            elif colt[i][j] == "":

                worksheet.write(j, i, colt[i][j],gris)

            elif colt[i][j][0] == ":":

                worksheet.write(j, i, colt[i][j][1:len(colt[i][j])])

            else:

                worksheet.write(j, i, colt[i][j])



    workbook.close()

#Travail sur WIFI:

step = ["Step"]

mes = ["Mesure"]

uni = ["Unité"]

min = ["Min"]

max = ["Max"]

it = ["IT"]

mesmin = ["Mesure min"]

moy = ["Moyenne"]

mesmax = ["Mesure max"]

eten = ["Etendue"]

ic = ["IC"]

cp = ["CP"]

cpk = ["CPK"]

res = ["Résultat"]

list_log3 = []

list_log = []

for i in range(len(list_log1)):

    with open(rep_log + "//" + list_log1[i]) as log:

        log.seek(0, os.SEEK_END)

        if log.tell() < 200000:

            list_log3.append(list_log1[i])

        else:

            list_log.append(list_log1[i])

list_log = list_log + list_log3

for i in range(len(list_log)):

    with open(rep_log + "//" + list_log[i]) as log:

        for line in log:

            z = re.findall("\_\_", line)

            mm = ''

            if z:

                ch = line

                st = ''

                for i in range(len(ch)):

                    if ch[i] == '_' and ch[i + 1] == '_':

                        break

                    else:

                        st = st + ch[i]

            x = re.findall("\(\s", line)

            y = re.findall("\,\s\d", line)

            if x or y:

                ch = line

                t = len(ch) - 2

                if ch[t] != '.' and st != "3.INITIALIZE_DUT  ":

                    mm = line

                    mmwithspace=mm.replace("(", "( ")

                    step.append(st)

                    m = mmwithspace.split()

                    mes.append(m[0])

                    uni.append(m[3])

                    # print(m)

                    if len(m) == 6:

                        mi = re.findall("\,\)", m[5])

                        if mi:

                            mini = ''

                            r = len(m[5])

                            for i in range(r - 2):

                                strr = m[5]

                                mini = mini + strr[i]

                            if mini != '(suppor':

                                min.append(float(mini))

                            max.append('')

                        else:

                            min.append('')

                            maxi = ''

                            r = len(m[5])

                            for i in range(r - 1):

                                strr = m[5]

                                maxi = maxi + strr[i]

                            max.append(float(maxi))

                    else:

                        r = len(m[5])

                        mini = ''

                        for i in range(r - 1):

                            strr = m[5]

                            mini = mini + strr[i]

                        if mini != '(suppor':

                            min.append(mini)

                        maxi = ''

                        r = len(m[6])

                        for i in range(r - 1):

                            strr = m[6]

                            maxi = maxi + strr[i]

                        max.append((maxi))

        break

i = 0

col = []

col.append(step)

col.append(mes)

for nom_log in list_log:

    val = [nom_log[:14]]

    with open(rep_log + "//" + nom_log) as log:

        for line in log:

            x = re.findall("\(\s", line)

            y = re.findall("\,\s\d", line)

            if x or y:

                ch = line

                t = len(ch) - 2

                if ch[t] != '.':

                    mm = line

                    m = mm.split()

                    if m[2] != 'wlm':

                        val.append(m[2])

    col.append(val)

col.append(uni)

col.append(min)

col.append(max)

for i in range(1, len(min)):

    if max[i] == "" or min[i] == "":

        it.append("infini")

    else:

        x = float(max[i]) - float(min[i])

        it.append(x)

col.append(it)

for i in range(2, len(col) - 4):

    for j in range(1, len(col[i])):

        if len(mesmin) < j + 1:

            mesmin.append(float(col[i][j]))

        else:

            if float(mesmin[j]) > float(col[i][j]):

                mesmin[j] = col[i][j]

col.append(mesmin)

for i in range(1, len(step)):

    moyy = 0

    coef = 0

    for j in range(2, len(col) - 5):

        if len(col[j]) >= i + 1 and col[j][i] != "":

            moyy = float(col[j][i]) + moyy

            coef += 1

    moyy = moyy / coef

    moy.append(round(moyy, 2))

col.append(moy)

for i in range(2, len(col) - 6):

    for j in range(1, len(col[i])):

        if len(mesmax) < j + 1:

            mesmax.append(float(col[i][j]))

        else:

            if float(mesmax[j]) < float(col[i][j]):

                mesmax[j] = col[i][j]

col.append(mesmax)

for i in range(1, len(mesmax)):

    eten.append(round(float(mesmax[i])-float(mesmin[i]),2))

col.append(eten)

for i in range(1, len(step)):

    lis = []

    for j in range(2, len(col) - 8):

        if len(col[j]) >= i + 1:

            lis.append(float(col[j][i]))

    if len(lis) >= 2:

        ic.append(round(stdev(lis), 2))

col.append(ic)

for i in range(1, len(it)):

    if it[i] == 'infini' or ic[i] == 0:

        cp.append("ERREUR")

    else:

        cp.append(round(float(it[i]) / (6 * ic[i]), 2))

col.append(cp)

for i in range(1, len(min)):

    if ic[i] == 0:

        cpk.append("ERREUR")

    elif max[i] == '':

        cpk.append(round((float(moy[i]) - float(min[i])) / (3 * ic[i]), 2))

    elif min[i] == '':

        cpk.append(round((float(max[i]) - float(moy[i])) / (3 * ic[i]), 2))

    else:

        x = (float(max[i]) - float(moy[i])) / (3 * ic[i])

        y = (float(moy[i]) - float(min[i])) / (3 * ic[i])

        if x < y:

            cpk.append(round(x, 2))

        else:

            cpk.append(round(y, 2))

col.append(cpk)

for i in range(1, len(cpk)):

    if cpk[i] == "ERREUR":

        res.append("ERREUR")

    else:

        if float(cpk[i]) < 1.33:

            res.append("INSUFFISANT")

        elif 1.33 < float(cpk[i]) < 1.67:

            res.append("ACCEPTABLE")

        elif 1.67 < float(cpk[i]) < 2:

            res.append("SATISFAISANT")

        else:

            res.append("EXCELLENT")

col.append(res)

if len(list_log) >= 1:

    x = datetime.datetime.now()

    date_time = x.strftime("%m_%d_%Y_%H_%M_%S")

    workbook = xlsxwriter.Workbook(date_time + '_Capabilité_WIFI_'+ version +'.xlsx')

    c = date_time + '_Capabilité_Extraction1_'+ version

    worksheet = workbook.add_worksheet()

    vert = workbook.add_format({"bg_color": "#00ff00"})

    rouge = workbook.add_format({"bg_color": "#ff0000"})

    orange = workbook.add_format({"bg_color": "#ffa500"})

    jaune = workbook.add_format({"bg_color": "#ffff00"})

    row = 0

    ii = len(col)

    for i in range(0, 2):

        for j in col[i]:

            worksheet.write(row, i, j)

            row += 1

        row = 0

    for i in range(ii - 12, ii - 1):

        for j in col[i]:

            worksheet.write(row, i, j)

            row += 1

        row = 0

    for i in range(2, ii - 12):

        for j in range(0, 1):

            worksheet.write(j, i, col[i][j])

        for j in range(1, len(col[i])):

            if max[j] == "":

                if float(col[i][j]) < float(min[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

            elif min[j] == "":

                if float(col[i][j]) > float(max[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

            else:

                if float(col[i][j]) < float(min[j]) or float(col[i][j]) > float(max[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

    for j in range(0, 1):

        worksheet.write(j, ii - 1, res[j])

    for j in range(1, len(res)):

        if res[j] == "INSUFFISANT":

            worksheet.write(j, ii - 1, res[j], rouge)

        elif res[j] == "ACCEPTABLE":

            worksheet.write(j, ii - 1, res[j], orange)

        elif res[j] == "SATISFAISANT":

            worksheet.write(j, ii - 1, res[j], jaune)

        elif res[j] == "EXCELLENT":

            worksheet.write(j, ii - 1, res[j], vert)

        else:

            worksheet.write(j, ii - 1, res[j])

    workbook.close()

else:

    c = ""



# Temps WIFI:

colt = []

steps = ["", "Step"]

mess = ["", "Mesures"]

for i in range(len(list_log1)):  # Extraction des steps

        with open(rep_log + "//" + list_log1[i]) as log:

            for line in log:

                z = re.findall("\_\_", line)

                mm = ''

                if z:

                    ch = line

                    st = ''

                    for i in range(len(ch)):

                        if ch[i] == '_' and ch[i + 1] == '_':

                            break

                        else:

                            st = st + ch[i]

                    steps.append(st)

                    mess.append("Time")

                    steps.append(st)

                    mess.append("Retry")

        break

steps.append("Flow Run Time")

colt.append(steps)

colt.append(mess)

for i in (list_log1):  # Extraction du FlowRunTime,temps et retry correspondants au steps

    colo = [i[:11]]

    if i[-8] == "F":

        colo.append("Failed")

    else:

        colo.append("Passed")

    with open(rep_log + "//" + i) as log:

        for line in log:

            z = re.findall("\_\_", line)

            if z:

                ret = ''

                time = ''

                ch = line

                st = ''

                for i in range(len(ch)):

                    if ch[i] == '_' and ch[i + 1] == '_':

                        break

                    else:

                        st = st + ch[i]

            x = re.findall("\-\-\>", line)

            if x:

                m = line.split()

                if len(m) < 6:

                    ret = m[4]

                else:

                    ret = m[5]

            if line.__contains__("Test Time"):

                m = line.split()

                time = m[3] + m[4]

                colo.append(time)

                colo.append((ret))

            if line.__contains__("Flow Run Time"):

                m = line.split()

                frt = m[3] + m[4]

                colo.append(frt)

        colt.append(colo)

try:

    if len(colt[0]) > len(colt[2]):

        for i in range(0, 4):

            del colt[0][32]

            del colt[1][32]

except:

    pass

if len(list_log1) >= 1:

    x = datetime.datetime.now()

    date_time = x.strftime("%m_%d_%Y_%H_%M_%S")

    workbook = xlsxwriter.Workbook(date_time + 'Temps_WIFI_' + version + '.xlsx')  # Création Excel Temps2G

    worksheet = workbook.add_worksheet()

    vert = workbook.add_format({"bg_color": "#00ff00"})

    rouge = workbook.add_format({"bg_color": "#ff0000"})

    gris = workbook.add_format({"bg_color": "#808080"})

    for i in range(0, 2):

        for j in range(len(colt[i])):

            worksheet.write(j, i, colt[i][j])

    for i in range(2, len(colt)):

        for j in range(len(colt[i])):

            if j == 1:

                if colt[i][j] == "Failed":

                    worksheet.write(j, i, colt[i][j], rouge)

                else:

                    worksheet.write(j, i, colt[i][j], vert)

            elif colt[i][j] == "":

                worksheet.write(j, i, colt[i][j], gris)

            elif colt[i][j][0] == ":":

                worksheet.write(j, i, colt[i][j][1:len(colt[i][j])])

            else:

                worksheet.write(j, i, colt[i][j])



    workbook.close()



#Travail sur Bluetooth:

step = ["Step"]

mes = ["Mesure"]

uni = ["Unité"]

min = ["Min"]

max = ["Max"]

it = ["IT"]

mesmin = ["Mesure min"]

moy = ["Moyenne"]

mesmax = ["Mesure max"]

eten = ["Etendue"]

ic = ["IC"]

cp = ["CP"]

cpk = ["CPK"]

res = ["Résultat"]

for i in range(len(list_log2)):

    with open(rep_log + "//" + list_log2[i]) as log:

        for line in log:

            z = re.findall("\_\_", line)

            mm = ''

            if z:

                ch = line

                st = ''

                for i in range(len(ch)):

                    if ch[i] == '_' and ch[i + 1] == '_':

                        break

                    else:

                        st = st + ch[i]

            x = re.findall("\(\s", line)

            y = re.findall("\,\s\d", line)

            if x or y:

                ch = line

                t = len(ch) - 2

                if ch[t] != '.':

                    mm = line

                    m = mm.split()

                    if len(m) != 5:

                        step.append(st)

                        mes.append(m[0])

                        uni.append(m[3])

                        if len(m) == 6:

                            mi = re.findall("\,\)", m[5])

                            if mi:

                                mini = ''

                                r = len(m[5])

                                for i in range(r - 2):

                                    strr = m[5]

                                    mini = mini + strr[i]

                                min.append(mini)

                                max.append('')

                            else:

                                min.append('')

                                maxi = ''

                                r = len(m[5])

                                for i in range(r - 1):

                                    strr = m[5]

                                    maxi = maxi + strr[i]

                                max.append(maxi)

                        else:

                            r = len(m[5])

                            mini = ''

                            for i in range(r - 1):

                                strr = m[5]

                                mini = mini + strr[i]

                            min.append(mini)

                            maxi = ''

                            r = len(m[6])

                            for i in range(r - 1):

                                strr = m[6]

                                maxi = maxi + strr[i]

                            max.append(maxi)

    break

i = 0

col = []

col.append(step)

col.append(mes)

for nom_log in list_log2:

    val = [nom_log[:14]]

    with open(rep_log + "//" + nom_log) as log:

        for line in log:

            x = re.findall("\(\s", line)

            y = re.findall("\,\s\d", line)

            if x or y:

                ch = line

                t = len(ch) - 2

                if ch[t] != '.':

                    mm = line

                    m = mm.split()

                    if len(m) != 5:

                       val.append(m[2])

    col.append(val)

col.append(uni)

col.append(min)

col.append(max)



for i in range(1, len(min)):

    if max[i] == "" or min[i] == "":

        it.append("infini")

    else:

        x = float(max[i]) - float(min[i])

        it.append(x)

col.append(it)

for i in range(2, len(col)-4):

   for j in range(1, len(col[i])):

       if len(mesmin) < j+1:

           mesmin.append(float(col[i][j]))

       else:

           if float(mesmin[j]) > float(col[i][j]):

               mesmin[j] = col[i][j]

col.append(mesmin)

for i in range(1, len(step)):

    moyy = 0

    coef = 0

    for j in range(2, len(col)-5):

        if len(col[j]) >= i+1:

            moyy = float(col[j][i]) + moyy

            coef += 1

    moyy = moyy / coef

    moy.append(round(moyy,2))

col.append(moy)

for i in range(2, len(col)-6):

   for j in range(1, len(col[i])):

       if len(mesmax) < j+1:

           mesmax.append(float(col[i][j]))

       else:

           if float(mesmax[j]) < float(col[i][j]):

               mesmax[j] = col[i][j]

col.append(mesmax)

for i in range(1,len(mesmax)):

    eten.append(round(float(mesmax[i])-float(mesmin[i]),2))

col.append(eten)

for i in range(1, len(moy)):

    lis = []

    for j in range(2, len(col)-8):

         if len(col[j]) >= i+1:

            lis.append(float(col[j][i]))

    ic.append(round(stdev(lis),2))

col.append(ic)

for i in range(1, len(it)):

    if it[i] == 'infini' or ic[i] == 0:

        cp.append("ERREUR")

    else:

        cp.append(round(float(it[i])/(6*ic[i]),2))

col.append(cp)

for i in range(1, len(min)):

    if ic[i] == 0:

        cpk.append("ERREUR")

    elif max[i] == '':

        cpk.append(round((float(moy[i])-float(min[i]))/(3*ic[i]),2))

    elif min[i] == '':

        cpk.append(round((float(max[i]) - float(moy[i])) / (3 * ic[i]), 2))

    else:

        x = (float(max[i]) - float(moy[i])) / (3 * ic[i])

        y = (float(moy[i]) - float(min[i])) / (3 * ic[i])

        if x < y:

            cpk.append(round(x,2))

        else:

            cpk.append(round(y,2))

col.append(cpk)

for i in range(1,len(cpk)):

    if cpk[i] == "ERREUR":

        res.append("ERREUR")

    else:

        if float(cpk[i]) < 1.33:

            res.append("INSUFFISANT")

        elif 1.33 < float(cpk[i]) < 1.67:

            res.append("ACCEPTABLE")

        elif 1.67 < float(cpk[i]) < 2:

            res.append("SATISFAISANT")

        else:

            res.append("EXCELLENT")

col.append(res)

if len(list_log2) >= 1:

    x = datetime.datetime.now()

    date_time = x.strftime("%m_%d_%Y_%H_%M_%S")

    workbook = xlsxwriter.Workbook(date_time + '_Capabilité_Bluetooth_'+ version +'.xlsx')

    d = date_time + '_Capabilité_Extraction2_'+ version

    worksheet = workbook.add_worksheet()

    vert = workbook.add_format({"bg_color": "#00ff00"})

    rouge = workbook.add_format({"bg_color": "#ff0000"})

    orange = workbook.add_format({"bg_color": "#ffa500"})

    jaune = workbook.add_format({"bg_color": "#ffff00"})

    row = 0

    ii = len(col)

    for i in range(0, 2):

        for j in col[i]:

            worksheet.write(row, i, j)

            row += 1

        row = 0

    for i in range(ii - 12, ii - 1):

        for j in col[i]:

            worksheet.write(row, i, j)

            row += 1

        row = 0



    for i in range(2, ii - 12):

        for j in range(0, 1):

            worksheet.write(j, i, col[i][j])

        for j in range(1, len(col[i])):

            if max[j] == "":

                if float(col[i][j]) < float(min[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

            elif min[j] == "":

                if float(col[i][j]) > float(max[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

            else:

                if float(col[i][j]) < float(min[j]) or float(col[i][j]) > float(max[j]):

                    worksheet.write(j, i, col[i][j], rouge)

                else:

                    worksheet.write(j, i, col[i][j], vert)

    for j in range(0, 1):

        worksheet.write(j, ii - 1, res[j])

    for j in range(1, len(res)):

        if res[j] == "INSUFFISANT":

            worksheet.write(j, ii - 1, res[j], rouge)

        elif res[j] == "ACCEPTABLE":

            worksheet.write(j, ii - 1, res[j], orange)

        elif res[j] == "SATISFAISANT":

            worksheet.write(j, ii - 1, res[j], jaune)

        elif res[j] == "EXCELLENT":

            worksheet.write(j, ii - 1, res[j], vert)

        else:

            worksheet.write(j, ii - 1, res[j])

    workbook.close()

else:

    d = ""



# Temps bluetooth:

colt = []

steps = ["", "Step"]

mess = ["", "Mesures"]

for i in range(len(list_log2)):  # Extraction des steps

        with open(rep_log + "//" + list_log2[i]) as log:

            for line in log:

                z = re.findall("\_\_", line)

                mm = ''

                if z:

                    ch = line

                    st = ''

                    for i in range(len(ch)):

                        if ch[i] == '_' and ch[i + 1] == '_':

                            break

                        else:

                            st = st + ch[i]

                    steps.append(st)

                    mess.append("Time")

                    steps.append(st)

                    mess.append("Retry")

        break

steps.append("Flow Run Time")

colt.append(steps)

colt.append(mess)

for i in (list_log2):  # Extraction du FlowRunTime,temps et retry correspondants au steps

    colo = [i[:11]]

    if i[-8] == "F":

        colo.append("Failed")

    else:

        colo.append("Passed")

    with open(rep_log + "//" + i) as log:

        for line in log:

            z = re.findall("\_\_", line)

            if z:

                ret = ''

                time = ''

                ch = line

                st = ''

                for i in range(len(ch)):

                    if ch[i] == '_' and ch[i + 1] == '_':

                        break

                    else:

                        st = st + ch[i]

            x = re.findall("\-\-\>", line)

            if x:

                m = line.split()

                if len(m) < 6:

                    ret = m[4]

                else:

                    ret = m[5]

            if line.__contains__("Test Time"):

                m = line.split()

                time = m[3] + m[4]

                colo.append(time)

                colo.append((ret))

            if line.__contains__("Flow Run Time"):

                m = line.split()

                frt = m[3] + m[4]

                colo.append(frt)

        colt.append(colo)

try:

    if len(colt[0]) > len(colt[2]):

        for i in range(0, 4):

            del colt[0][32]

            del colt[1][32]

except:

    pass

if len(list_log2) >= 1:

    x = datetime.datetime.now()

    date_time = x.strftime("%m_%d_%Y_%H_%M_%S")

    workbook = xlsxwriter.Workbook(date_time + 'Temps_BLU_' + version + '.xlsx')  # Création Excel Temps2G

    worksheet = workbook.add_worksheet()

    vert = workbook.add_format({"bg_color": "#00ff00"})

    rouge = workbook.add_format({"bg_color": "#ff0000"})

    gris = workbook.add_format({"bg_color": "#808080"})

    for i in range(0, 2):

        for j in range(len(colt[i])):

            worksheet.write(j, i, colt[i][j])

    for i in range(2, len(colt)):

        for j in range(len(colt[i])):

            if j == 1:

                if colt[i][j] == "Failed":

                    worksheet.write(j, i, colt[i][j], rouge)

                else:

                    worksheet.write(j, i, colt[i][j], vert)

            elif colt[i][j] == "":

                worksheet.write(j, i, colt[i][j], gris)

            elif colt[i][j][0] == ":":

                worksheet.write(j, i, colt[i][j][1:len(colt[i][j])])

            else:

                worksheet.write(j, i, colt[i][j])



    workbook.close()



print("Extraction réussie.Les fichiers Excel créer sont"+ a + " " + b + " " + c + " " + " " + d)

    