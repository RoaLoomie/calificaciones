
import csv
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4, landscape, portrait
from reportlab.lib.units import inch, mm
import os
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, PageBreak, Image
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.pagesizes import A4
from reportlab.lib.enums import TA_LEFT, TA_RIGHT, TA_CENTER, TA_JUSTIFY
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.graphics.shapes import Drawing, Rect, String, Group, Line, _DrawingEditorMixin
from reportlab.graphics.widgets.markers import makeMarker
import pprint
from reportlab.graphics.charts.barcharts import VerticalBarChart
from reportlab.graphics.charts.barcharts import VerticalBarChart3D
from reportlab.lib.colors import blue
from reportlab.graphics.charts.textlabels import Label
from reportlab.lib.utils import ImageReader

import openpyxl
from openpyxl.styles import Font, Alignment
import pandas as pd
from io import BytesIO
from PyPDF2 import PdfReader, PdfWriter

resultados1=[]
puntajessesion1=[]
resultados2=[]
puntajessesion2=[]
listaestudiantes=[]

#Apertura archivo de datos sesión 1
with open('resultadosprimerasesion.csv') as respuestaA:
    estudiante=csv.reader(respuestaA, delimiter=';')
    resultados1=list(estudiante)
    
#Apertura archivo respuestas sesión 1
with open('respypuntsesion1.csv') as puntaje:
    filaarchivo=csv.reader(puntaje, delimiter=';')
    puntajessesion1=list(filaarchivo)

#Apertura archivo de datos sesión 2
with open('resultadossegundasesion.csv') as respuestaB:
    estudianteB=csv.reader(respuestaB, delimiter=';')
    resultados2=list(estudianteB)

#Apertura archivo respuestas sesión 2
with open('respypuntsesion2.csv') as puntajeB:
    filaarchivoB=csv.reader(puntajeB, delimiter=';')
    puntajessesion2=list(filaarchivoB)

#Apertura archivo Base de datos estudiantes
with open('baseestudiantes.csv') as lstestud:
    filaarchivoC=csv.reader(lstestud, delimiter=';')
    listaestudiantes=list(filaarchivoC)

#PROCESAMIENTO DE DATOS DE LA SESIÓN 1
    
#Analisis de datos de respuesta de estudiante
#respecto del archivo de respuestas y asignación de puntuación para sesión 1
    
numpregses1 = len(puntajessesion1[0])
#print(numpregses1)
pregunta=[]

for linea in resultados1:
#    pregunta.append(list())
    for n in range(numpregses1):
        pregunta.append(list())
        if linea[n]==puntajessesion1[1][n]:
            pregunta[n].append(float(puntajessesion1[2][n]))
        else:
            pregunta[n].append(0)

#Análisis de puntuación para cada estudiante y suma total para obtener puntaje global

puntajeestudiantes1=[]
ne=len(pregunta[0])
#print('El número de estudiantes es:', ne - 1)
for i in range(ne):
    puntmaterxest =[]
    for j in range(numpregses1):
        puntmaterxest.append(float(pregunta[j][i]))
    
    puntest = sum(puntmaterxest)
    puntajeestudiantes1.append(puntest)
#    print('El puntaje del estudiante', i, ' es: ', puntest)

#Numero de aciertos para cada pregunta de la sesión 1

aciertospreguntass1=[]
for a in range(numpregses1):
    cont=0
    for b in range(ne):
        if pregunta[a][b] != 0:
            cont = cont+1
    aciertospreguntass1.append(cont)


porcentajeaciertoss1 = []
for c in range(numpregses1-1):
    porcentaje = aciertospreguntass1[c] * 100 / ne
    porcentajeaciertoss1.append(round(porcentaje))


#PROCESAMIENTO DE DATOS DE LA SESIÓN 2
    
#Analisis de datos de respuesta de estudiante
#respecto del archivo de respuestas y asignación de puntuación para sesión 2
    
preguntaB=[]
numpregses2 = len(puntajessesion2[0])

for lineaB in resultados2:
    for m in range(numpregses2):
        preguntaB.append(list())
        if lineaB[m]==puntajessesion2[1][m]:
            preguntaB[m].append(float(puntajessesion2[2][m]))
        else:
            preguntaB[m].append(0)

#Análisis de puntuación para cada estudiante y suma total para obtener puntaje global de la sesión 2

puntajeestudiantes2=[]
ne2=len(preguntaB[0])
#print('El número de estudiantes es:', ne - 1)
for k in range(ne2):
    puntmaterxestB =[]
    for l in range(numpregses2):
        puntmaterxestB.append(float(preguntaB[l][k]))
    
    puntestB = sum(puntmaterxestB)
    puntajeestudiantes2.append(puntestB)
#    print('El puntaje del estudiante', i, ' es: ', puntestB)

#Numero de aciertos para cada pregunta de la sesión 2

aciertospreguntass2=[]
for o in range(numpregses2):
    contB=0
    for p in range(ne):
        if preguntaB[o][p] != 0:
            contB = contB+1
    aciertospreguntass2.append(contB)


porcentajeaciertoss2 = []
for d in range(numpregses2):
    porcentajeB = aciertospreguntass2[d] * 100 / ne2
    porcentajeaciertoss2.append(round(porcentajeB))


#Calculo de puntajes totales por estudiante

punttotalest = []
for d in range(ne2):
    punttotal= puntajeestudiantes1[d]+puntajeestudiantes2[d]
    punttotalest.append(round(punttotal))
#    print('El puntaje del estudiante', d, ' es: ', round(punttotal))


                        
#análisis del area de Lectura Crítica
ranlectcrit =[]
for lcx in range(numpregses1):
    if puntajessesion1[3][lcx]=='LECTURA CRITICA':
        ranlectcrit.append(lcx)
        
puntlectcritest =[]
#ranlectcrit = range(25, 66)
for q in range(ne2):
    puntlcxest = []
    for r in ranlectcrit:
        valorlc = pregunta[r][q]
        puntlcxest.append(valorlc)
    puntlcest = sum(puntlcxest)
    puntlectcritest.append(round(puntlcest))
#    print('El puntaje de lectura crítica del estudiante ', q, ' es: ', round(puntlcest))


    
#análisis del area de Matemáticas

#determinar el rango del area de matemáticas sesión 1
ranmatem1 = []
for mx in range(numpregses1):
    if puntajessesion1[3][mx]=='MATEMATICAS' or puntajessesion1[3][mx]=='Razonamiento Cuantitativo':
        ranmatem1.append(mx)

#print(ranmats1)
ranmatem2 = []
for mx2 in range(numpregses2):
    if puntajessesion2[3][mx2]=='MATEMATICAS' or puntajessesion2[3][mx2]=='Razonamiento Cuantitativo':
        ranmatem2.append(mx2)

ransolomatem1 = []
for mix in range(numpregses1):
    if puntajessesion1[3][mix]=='MATEMATICAS':
        ransolomatem1.append(mix)


ransolomatem2 = []
for mx3 in range(numpregses2):
    if puntajessesion2[3][mx3]=='MATEMATICAS':
        ransolomatem2.append(mx3)

        
puntmatemest =[]
#ranmatem1 = range(1, 26)
#ranmatem2 = range(26, 51)
for s in range(ne2):
    puntmatxest = []
    for t in ranmatem1:
        valormt = pregunta[t][s]
        puntmatxest.append(valormt)
    for u in ranmatem2:
        valormtB = preguntaB[u][s]
        puntmatxest.append(valormtB)
    puntmatest = sum(puntmatxest)
    puntmatemest.append(round(puntmatest))
#    print('El puntaje de Matemáticas del estudiante ', s, ' es: ', round(puntmatest))
    
#análisis del area de Sociales y ciudadanas

puntsociest =[]
ransoci1 = []
for sc in range(numpregses1):
    if puntajessesion1[3][sc]=='SOCIALES' or puntajessesion1[3][sc]=='CIUDADANIA':
        ransoci1.append(sc)

ransoci2 = []
for scb in range(numpregses2):
    if puntajessesion2[3][scb]=='SOCIALES' or puntajessesion2[3][scb]=='CIUDADANIA':
        ransoci2.append(scb)

ransolosoci1 = []
for scc in range(numpregses1):
    if puntajessesion1[3][scc]=='SOCIALES':
        ransolosoci1.append(scc)

ransolosoci2 = []
for scd in range(numpregses2):
    if puntajessesion2[3][scd]=='SOCIALES':
        ransolosoci2.append(scd)
        
#ransoci1 = range(66, 91)
#ransoci2 = range(1, 26)
for v in range(ne2):
    puntsocixest = []
    for w in ransoci1:
        valorsoc = pregunta[w][v]
        puntsocixest.append(valorsoc)
    for x in ransoci2:
        valorsocB = preguntaB[x][v]
        puntsocixest.append(valorsocB)
    puntsocest = sum(puntsocixest)
    puntsociest.append(round(puntsocest))
#    print('El puntaje de Sociales del estudiante ', v, ' es: ', round(puntsocest))

#análisis del area de Ciencias Naturales

puntnatuest =[]
rannatu1 = []
for nt in range(numpregses1):
    if puntajessesion1[3][nt]=='QUIMICA' or puntajessesion1[3][nt]=='BIOLOGIA' or puntajessesion1[3][nt]=='FISICA' or puntajessesion1[3][nt]=='CIENCIA, TECNOLOGÍA Y SOCIEDAD':
        rannatu1.append(nt)

rannatu2 = []
for ntb in range(numpregses2):
    if puntajessesion2[3][ntb]=='QUIMICA' or puntajessesion2[3][ntb]=='BIOLOGIA' or puntajessesion2[3][ntb]=='FISICA' or puntajessesion2[3][ntb]=='CIENCIA, TECNOLOGÍA Y SOCIEDAD':
        rannatu2.append(ntb)
        
#rannatu1 = range(91, 120)
#rannatu2 = range(51, 79)
for y in range(ne2):
    puntnatuxest = []
    for z in rannatu1:
        valornat = pregunta[z][y]
        puntnatuxest.append(valornat)
    for aa in rannatu2:
        valornatB = preguntaB[aa][y]
        puntnatuxest.append(valornatB)
    puntnatest = sum(puntnatuxest)
    puntnatuest.append(round(puntnatest))
#    print('El puntaje de Ciencias Naturales del estudiante ', y, ' es: ', round(puntnatest))

#análisis del area de Inglés

puntinglest =[]
raningl = []
for ing in range(numpregses2):
    if puntajessesion2[3][ing]=='INGLES' :
        raningl.append(ing)
        
#raningl = range(80, 130)
for bb in range(ne2):
    puntinglxest = []
    for cc in raningl:
        valoring = preguntaB[cc][bb]
        puntinglxest.append(valoring)
    puntingest = sum(puntinglxest)
    puntinglest.append(round(puntingest))
#    print('El puntaje de Inglés del estudiante ', bb, ' es: ', round(puntingest))

#Cálculo de puesto y percentil general
puestoest = []
for ee in range(ne2):
    contapuesto = 0
    for ff in range(ne2):
        if punttotalest[ee]<punttotalest[ff]:
            contapuesto = contapuesto + 1
    puestoest.append(contapuesto + 1)
#    print("el puesto del estudiante ", ee, "es: ", contapuesto + 1)

percentil = []
for gg in range(ne2):
    percent = (ne2 - puestoest[gg])*100/(ne2 - 1)
    percentil.append(int(percent))
#    print("el percentil para el estudiante ", gg, " es: ", percent)

#Cálculo de puesto y percentil en Lectura Crítica
puestoestlc = []
for hh in range(ne2):
    contapuestolc = 0
    for ii in range(ne2):
        if puntlectcritest[hh]<puntlectcritest[ii]:
            contapuestolc = contapuestolc + 1
    puestoestlc.append(contapuestolc + 1)
#    print("el puesto del estudiante ", hh, "es: ", contapuestolc + 1)

percentillc = []
for jj in range(ne2):
    percentlc = (ne2 - puestoestlc[jj])*100/(ne2 - 1)
    percentillc.append(int(percentlc))
#    print("el percentil para el estudiante ", jj, " es: ", percentlc)

#Cálculo de puesto y percentil en Matemáticas
puestoestmt = []
for ww in range(ne2):
    contapuestomt = 0
    for xx in range(ne2):
        if puntmatemest[ww]<puntmatemest[xx]:
            contapuestomt = contapuestomt + 1
    puestoestmt.append(contapuestomt + 1)
#    print("el puesto del estudiante ", kk, "es: ", contapuestomt + 1)

percentilmt = []
for yy in range(ne2):
    percentmt = (ne2 - puestoestmt[yy])*100/(ne2 - 1)
    percentilmt.append(int(percentmt))
#    print("el percentil para el estudiante ", mm, " es: ", percentmt)

#Cálculo de puesto y percentil en ciencias sociales
puestoestsc = []
for nn in range(ne2):
    contapuestosc = 0
    for oo in range(ne2):
        if puntsociest[nn]<puntsociest[oo]:
            contapuestosc = contapuestosc + 1
    puestoestsc.append(contapuestosc + 1)
#    print("el puesto del estudiante ", nn, "es: ", contapuestosc + 1)

percentilsc = []
for pp in range(ne2):
    percentsc = (ne2 - puestoestsc[pp])*100/(ne2 - 1)
    percentilsc.append(int(percentsc))
#    print("el percentil para el estudiante ", pp, " es: ", percentsc)

#Cálculo de puesto y percentil en ciencias sociales
puestoestnt = []
for qq in range(ne2):
    contapuestont = 0
    for rr in range(ne2):
        if puntnatuest[qq]<puntnatuest[rr]:
            contapuestont = contapuestont + 1
    puestoestnt.append(contapuestont + 1)
#    print("el puesto del estudiante ", qq, "es: ", contapuestont + 1)

percentilnt = []
for ss in range(ne2):
    percentnt = (ne2 - puestoestnt[ss])*100/(ne2 - 1)
    percentilnt.append(int(percentnt))
#    print("el percentil para el estudiante ", ss, " es: ", percentnt)

#Cálculo de puesto y percentil en Ingles
puestoestin = []
for tt in range(ne2):
    contapuestoin = 0
    for uu in range(ne2):
        if puntinglest[tt]<puntinglest[uu]:
            contapuestoin = contapuestoin + 1
    puestoestin.append(contapuestoin + 1)
#    print("el puesto del estudiante ", tt, "es: ", contapuestoin + 1)

percentilin = []
for vv in range(ne2):
    percentin = (ne2 - puestoestin[vv])*100/(ne2 - 1)
    percentilin.append(int(percentin))
#    print("el percentil para el estudiante ", vv, " es: ", percentin)

#Cálculo de puntajes en Competencias ciudadanas, sociales, Matemáticas y razonamiento Cuantitativo

puntrazcuantest =[]

ranrazcuant1 = []
for rz in range(numpregses1):
    if puntajessesion1[3][rz]=='Razonamiento Cuantitativo':
        ranrazcuant1.append(rz)

ranrazcuant2 = []
for rzb in range(numpregses2):
    if puntajessesion2[3][rzb]=='Razonamiento Cuantitativo':
        ranrazcuant2.append(rzb)

#ranrazcuant1 = [1, 2, 3, 7, 8, 12, 16, 17, 21, 22, 23, 25]
#ranrazcuant2 = [31, 32, 33, 34, 49]
for ww in range(ne2):
    puntrazxest = []
    for xx in ranrazcuant1:
        valorrz = pregunta[xx][ww]
        puntrazxest.append(valorrz)
    for yy in ranrazcuant2:
        valorrzB = preguntaB[yy][ww]
        puntrazxest.append(valorrzB)
    puntrazest = sum(puntrazxest)
    puntrazcuantest.append(round(puntrazest))
#    print('El puntaje de razonamiento cuantitativo del estudiante ', ww, ' es: ', round(puntrazest))

puntsolomate = []
for ad in range(ne2):
    puntosolomat = puntmatemest[ad] - puntrazcuantest[ad]
    puntsolomate.append(puntosolomat)
#    print('El puntaje de solo matemáticas del estudiante ', ad, ' es: ', round(puntosolomat))

puntciudest =[]

ranciud1 = []
for cd in range(numpregses1):
    if puntajessesion1[3][cd]=='CIUDADANIA':
        ranciud1.append(cd)
        
ranciud2 = []
for cdb in range(numpregses2):
    if puntajessesion2[3][cdb]=='CIUDADANIA':
        ranciud2.append(cdb)

#ranciud1 = [70, 71, 73, 74, 79, 81, 82, 83, 84, 85, 86, 87, 88, 89, 90]
#ranciud2 = [1, 4, 6, 8, 9, 13, 14, 18, 20, 23, 24, 25]
for zz in range(ne2):
    puntciudxest = []
    for ab in ranciud1:
        valorciud = pregunta[ab][zz]
        puntciudxest.append(valorciud)
    for ac in ranciud2:
        valorciudB = preguntaB[ac][zz]
        puntciudxest.append(valorciudB)
    puntciuest = sum(puntciudxest)
    puntciudest.append(round(puntciuest))
#    print('El puntaje de Ciudadanas del estudiante ', zz, ' es: ', round(puntciuest))

puntsolosoci = []
for ae in range(ne2):
    puntosolosoc = puntsociest[ae] - puntciudest[ae]
    puntsolosoci.append(puntosolosoc)
#    print('El puntaje de solo sociales del estudiante ', ae, ' es: ', round(puntosolosoc))

prcrazoncuanta = []

for xcv in ranrazcuant1:
    prcrazoncuanta.append(float(puntajessesion1[2][xcv]))


for xcb in ranrazcuant2:
    prcrazoncuanta.append(float(puntajessesion2[2][xcb]))

prcrazoncuant=sum(prcrazoncuanta)

#prcrazoncuant=(len(ranrazcuant1)+len(ranrazcuant2))*float(puntajessesion1[2][ranrazcuant1[0]])
prcmata = []

for xcn in ransolomatem1:
    prcmata.append(float(puntajessesion1[2][xcn]))


for xcm in ransolomatem2:
    prcmata.append(float(puntajessesion2[2][xcm]))

prcmat=sum(prcmata)
#prcmat=(len(ransolomatem1)+len(ransolomatem2))*float(puntajessesion1[2][ransolomatem1[0]])
#prcciudad=(len(ranciud1)+len(ranciud2))*float(puntajessesion1[2][ranciud1[0]])
#prcsoci=(len(ransolosoci1)+len(ransolosoci2))*float(puntajessesion1[2][ransolosoci1[0]])

prcciudada = []

for xcx in ranciud1:
    prcciudada.append(float(puntajessesion1[2][xcx]))


for xcz in ranciud2:
    prcciudada.append(float(puntajessesion2[2][xcz]))

prcciudad=sum(prcciudada)


#prcciudad=(len(ranciud1)+len(ranciud2))*float((float(puntajessesion1[2][ranciud1[0]])+float(puntajessesion2[2][ranciud2[0]]))/2)



prcsocia = []

for xcc in ransolosoci1:
    prcsocia.append(float(puntajessesion1[2][xcc]))


for xcv in ransolosoci2:
    prcsocia.append(float(puntajessesion2[2][xcv]))

prcsoci=sum(prcsocia)



#Calculo puntaje total de cada estudiante con la fórmula indicada

punttotalestfinal = []
print("=== DEBUG ===")
for punf in range(ne2):
    punttotalestfinal.append(round((((puntlectcritest[punf]*3)+(puntmatemest[punf]*3)+(puntsociest[punf]*3)+(puntnatuest[punf]*3)+(puntinglest[punf]*1))/13)*5))
    print(f"Estudiante {punf}: Puntaje Total Previo: {punttotalestfinal[punf] if punf < len(punttotalestfinal) else 'N/A'}")
    print(f"  Lectura Crítica: {puntlectcritest[punf]}")
    print(f"  Matemáticas (total): {puntmatemest[punf]}")
    print(f"  Sociales (total): {puntsociest[punf]}")
    print(f"  Ciencias Naturales: {puntnatuest[punf]}")
    print(f"  Inglés: {puntinglest[punf]}")
    print(f"  Calculo fórmula: {round((((puntlectcritest[punf]*3)+(puntmatemest[punf]*3)+(puntsociest[punf]*3)+(puntnatuest[punf]*3)+(puntinglest[punf]*1))/13)*5)}")
    print(f"TOTAL SUMADO = {puntlectcritest[punf] + puntmatemest[punf] + puntsociest[punf] + puntnatuest[punf] + puntinglest[punf]}")
    print("----------------------------")

#Cálculo del puesto final del estudiante

puestofinest = []
for defin in range(ne2):
    contapuestofin = 0
    for ffdef in range(ne2):
        if punttotalestfinal[defin]<punttotalestfinal[ffdef]:
            contapuestofin = contapuestofin + 1
    puestofinest.append(contapuestofin + 1)
#    print("el puesto del estudiante ", ee, "es: ", contapuesto + 1)



#prcsoci=(len(ransolosoci1)+len(ransolosoci2))*float((float(puntajessesion1[2][ransolosoci1[0]])+float(puntajessesion2[2][ransolosoci2[0]]))/2)
# Impresión de los archivos PDF de salida como informe de cada estudiante


def obtener_nivel(puntaje):
    if 0 <= puntaje <= 35:
        return 1
    elif 36 <= puntaje <= 50:
        return 2
    elif 51 <= puntaje <= 65:
        return 3
    elif 66 <= puntaje <= 100:
        return 4
    return 0  # Si está fuera de rango

def dibujar_bloques_desempeno(c, x, y, puntaje, titulo):
    ancho_bloque = 20 * mm
    alto_bloque = 10 * mm
    espacio = 2 * mm
    nivel = obtener_nivel(puntaje)

    colores_niveles = {
        1: colors.red,
        2: colors.orange,
        3: colors.yellow,
        4: colors.green,
    }

    for i in range(1, 5):
        color = colores_niveles[i] if i == nivel else colors.lightgrey
        c.setFillColor(color)
        bloque_x = x + (i - 1) * (ancho_bloque + espacio)
        c.rect(bloque_x, y, ancho_bloque, alto_bloque, fill=True)

        # Texto del nivel debajo de cada bloque
        c.setFillColor(colors.black)
        c.setFont("Helvetica-Bold", 8)  # Más grande
        c.drawCentredString(
            bloque_x + ancho_bloque / 2,
            y - 6,  # Más abajo para no estar pegado
            f"Nivel {i}"
        )

    # Título de la materia encima del bloque
    c.setFont("Helvetica-Bold", 9)
    c.setFillColor(colors.black)
    c.drawString(x, y + alto_bloque + 6, titulo)

estud = 0
def imprimePDF(canvas, estud):
    plantilla_path = 'plantilla_definitiva.pdf'
    pdf_reader = PdfReader(plantilla_path)
    pdf_writer = PdfWriter()
    
    buffer = BytesIO()
    c = canvas.Canvas(buffer, pagesize=landscape(A4))
    c.setFont("Helvetica", 10)
    
    for i in range(len(pdf_reader.pages)):  # 📌 Iterar sobre las 4 páginas
        page = pdf_reader.pages[i]

        # 📌 DIBUJAR EN CADA PÁGINA SEGÚN SU CONTENIDO          
        if i == 1:  # 📄 Página 2
            c.setFont("Helvetica", 10)
            c.drawString(173.5 * mm, 175 * mm, str(listaestudiantes[estud][9]))  # Fecha Aplicación
            
            c.setFont("Helvetica", 10)
            c.drawString(221 * mm, 175 * mm, str(listaestudiantes[estud][10]))  # Fecha Publicación
            
            c.setFont("Helvetica", 10)
            c.drawString(100 * mm, 175 * mm, str(resultados1[estud][0]))  # Documento
            
            c.setFont("Helvetica", 10)
            c.drawString(18.5 * mm, 175 * mm, f"{listaestudiantes[estud][1]} {listaestudiantes[estud][2]} {listaestudiantes[estud][3]} {listaestudiantes[estud][4]}")  # Nombre
            
            c.setFont("Helvetica", 10)
            c.drawString(126.5 * mm, 163.5 * mm, str(listaestudiantes[estud][6]))  # Colegio
            
            c.setFont("Helvetica", 10)
            c.drawString(18.5 * mm, 163.5 * mm, str(listaestudiantes[estud][7]+" "+listaestudiantes[estud][8]))  # Municipio
            
            c.setFont("Helvetica-Bold", 18)
            c.drawString(84.5 * mm, 128 * mm, f"Puesto: {puestofinest[estud]}")  # Puesto
            
            from PIL import Image
            percentil_path = "percentil.png"
            imagen_percentil = Image.open(percentil_path)
            img_width, img_height = imagen_percentil.size
            
            nuevo_ancho_percentil = 100 * mm
            escala_percentil = nuevo_ancho_percentil / img_width
            nuevo_alto_percentil = img_height * escala_percentil
            
            c.drawImage(percentil_path, 83.5 * mm, 115 * mm, width=nuevo_ancho_percentil, height=nuevo_alto_percentil) #Indicador Percentil General
            c.drawImage("indicador.png", (87.5 + percentil[estud]*0.800)*mm, 114*mm, 7*mm, 4*mm)
            c.setFont("Helvetica-Bold", 12)
            c.drawString((88 + percentil[estud]*0.800)*mm, 110.2 * mm, str(percentil[estud]))
            
            c.setFont("Helvetica-Bold", 18)
            c.setFillColor("red")
            c.drawString(39 * mm, 117 * mm, str(punttotalestfinal[estud])) # Puntaje Total
            
            
            # -- LECTURA CRITICA -- #
            c.setFont("Helvetica-Bold", 16)
            c.setFillColor("blue")
            c.drawString(42 * mm, 71 * mm, str(puntlectcritest[estud]))
            
            img_width_materias, img_height_materias = imagen_percentil.size
            nuevo_ancho_percentil_materias = 85 * mm
            escala_percentil_materias = nuevo_ancho_percentil_materias / img_width_materias
            nuevo_alto_percentil_materias = img_height_materias * escala_percentil_materias
            
            c.drawImage(percentil_path, 13 * mm, 40 * mm, width=nuevo_ancho_percentil_materias, height=nuevo_alto_percentil_materias)
            c.drawImage("indicador.png", (17.5 + percentillc[estud]*0.675)*mm, 40.2*mm, 5.5*mm, 2.5*mm)
            c.setFont("Helvetica-Bold", 8)
            c.setFillColor("black")
            c.drawString((18 + percentillc[estud]*0.675)*mm, 46 * mm, str(percentillc[estud]))
            
            dibujar_bloques_desempeno(c, x=104.2*mm, y=64*mm, puntaje=puntlectcritest[estud], titulo="Lectura Critica")

        elif i == 2:  # 📄 Página 3
            # -- MATEMATICAS -- #
            c.setFont("Helvetica-Bold", 16)
            c.setFillColor("blue") 
            c.drawString(41.75 * mm, 160.5 * mm, str(puntmatemest[estud]))
            
            c.drawImage(percentil_path, 13 * mm, 130 * mm, width=nuevo_ancho_percentil_materias, height=nuevo_alto_percentil_materias)
            c.drawImage("indicador.png", (17.5 + percentilmt[estud]*0.675)*mm, 130.2*mm, 5.5*mm, 2.5*mm)
            c.setFont("Helvetica-Bold", 8)
            c.setFillColor("black")
            c.drawString((18 + percentilmt[estud]*0.675)*mm, 136.6 * mm, str(percentilmt[estud]))
            
            dibujar_bloques_desempeno(c, x=104.2*mm, y=156*mm, puntaje=puntmatemest[estud], titulo="Matematicas")
            
            # -- SOCIALES -- #
            c.setFont("Helvetica-Bold", 16)
            c.setFillColor("red")
            c.drawString(41.75 * mm, 70 * mm, str(puntsociest[estud]))  
            
            c.drawImage(percentil_path, 13 * mm, 40 * mm, width=nuevo_ancho_percentil_materias, height=nuevo_alto_percentil_materias)
            c.drawImage("indicador.png", (17.5 + percentilsc[estud]*0.675)*mm, 40.2*mm, 5.5*mm, 2.5*mm)
            c.setFont("Helvetica-Bold", 8)
            c.setFillColor("black")
            c.drawString((18 + percentilsc[estud]*0.675)*mm, 46 * mm, str(percentilsc[estud]))
            
            dibujar_bloques_desempeno(c, x=104.2*mm, y=64*mm, puntaje=puntsociest[estud], titulo="Ciencias Sociales")

        elif i == 3:  # 📄 Página 4 
            # -- CIENCIAS NATURALES -- #
            c.setFont("Helvetica-Bold", 16)
            c.setFillColor("blue") 
            c.drawString(42 * mm, 160.5 * mm, str(puntnatuest[estud]))
            
            c.drawImage(percentil_path, 13 * mm, 130 * mm, width=nuevo_ancho_percentil_materias, height=nuevo_alto_percentil_materias)
            c.drawImage("indicador.png", (17.5 + percentilnt[estud]*0.675)*mm, 130.2*mm, 5.5*mm, 2.5*mm)
            c.setFont("Helvetica-Bold", 8)
            c.setFillColor("black")
            c.drawString((18 + percentilnt[estud]*0.675)*mm, 136.6 * mm, str(percentilnt[estud]))
            
            dibujar_bloques_desempeno(c, x=104.2*mm, y=156*mm, puntaje=puntnatuest[estud], titulo="Ciencias Naturales")
            
            # -- INGLES -- # 
            c.setFont("Helvetica-Bold", 16)
            c.setFillColor("red")
            c.drawString(42 * mm, 70 * mm, str(puntinglest[estud]))
            
            c.drawImage(percentil_path, 13 * mm, 40 * mm, width=nuevo_ancho_percentil_materias, height=nuevo_alto_percentil_materias)
            c.drawImage("indicador.png", (17.5 + percentilin[estud]*0.675)*mm, 40.2*mm, 5.5*mm, 2.5*mm)
            c.setFont("Helvetica-Bold", 8)
            c.setFillColor("black")
            c.drawString((18 + percentilin[estud]*0.675)*mm, 46 * mm, str(percentilin[estud]))
            
            dibujar_bloques_desempeno(c, x=104.2*mm, y=64*mm, puntaje=puntinglest[estud], titulo="Ingles")

        c.showPage()  # 📌 Pasar a la siguiente página

    c.save()  # 📌 Guardar los cambios en el buffer
    buffer.seek(0)

    overlay_pdf_reader = PdfReader(buffer)  # Cargar PDF con nuevos datos

    for i in range(len(pdf_reader.pages)):  # 📌 Fusionar las páginas editadas
        original_page = pdf_reader.pages[i]
        overlay_page = overlay_pdf_reader.pages[i]
        original_page.merge_page(overlay_page)
        pdf_writer.add_page(original_page)
        
    nombre_pdf = str(resultados1[estud][0]) if resultados1[estud][0] else f"resultado_{estud}"
    pdf_path = f"{nombre_pdf}.pdf"

    with open(pdf_path, "wb") as output_pdf:  # 📌 Guardar el PDF final
        pdf_writer.write(output_pdf)

    print(f"✅ PDF generado: {pdf_path}")



# -- VERSION ANTERIOR -- #
# estud = 0
# def imprimePDF(canvas, estud):
#     canvas = canvas.Canvas(str(resultados1[estud][0])+".pdf", pagesize=landscape(A4))
#     canvas.setFont("Helvetica", 13)
    
#     canvas.drawImage("plantilla7.png", 0, 0, 297*mm, 210*mm)
    
#     # Indicador Percentil General
#     canvas.drawImage("indicador.png", (143 + percentil[estud]*0.982)*mm, 117.5*mm, 7*mm, 4*mm)
#     canvas.drawString((143.8 + percentil[estud]*0.982)*mm, 113.5 * mm, str(percentil[estud]))
    
#     # Email Fijo de la Empresa
#     canvas.drawString(146.8 * mm, 180 * mm, "Email: contactanosipe@gmail.com")
    
#     #FECHA DE APLICACION
#     canvas.drawString(50 * mm, 163.5 * mm, str(listaestudiantes[estud][9]))
    
#     #FECHA DE PUBLICACION
#     canvas.drawString(60 * mm, 149.5 * mm, str(listaestudiantes[estud][10]))
    
#     #NUMERO DE IDENTIFICACION
#     canvas.drawString(84 * mm, 128.6 * mm, str(resultados1[estud][0]))
    
#     #GRADO
#     canvas.drawString(43 * mm, 142.5 * mm, str(listaestudiantes[estud][5]))
    
#     #NOMBRE DE ESTUDIANTE
#     canvas.drawString(53 * mm, 135.5 * mm, str(listaestudiantes[estud][1]+" "+listaestudiantes[estud][2]+" "+listaestudiantes[estud][3]+" "+listaestudiantes[estud][4]))
    
#     #COLEGIO
#     canvas.setFont("Helvetica", 11)
#     canvas.drawString(87 * mm, 120.5 * mm, str(listaestudiantes[estud][6]))
    
#     #MUNICIPIO
#     canvas.setFont("Helvetica", 13)
#     canvas.drawString(53 * mm, 112.9 * mm, str(listaestudiantes[estud][7]+" "+listaestudiantes[estud][8]))
    
#     # PUNTAJE TOTAL Y PUESTO
#     canvas.setFont("Helvetica", 18)
#     canvas.drawString(165 * mm, 156 * mm, str(punttotalestfinal[estud]) + "       Puesto: "+str(puestofinest[estud]))
#     canvas.setFont("Helvetica", 13)
    
#     # LECTURA CRITICA
#     canvas.drawString(122 * mm, 82 * mm, str(puntlectcritest[estud]))
#     canvas.drawImage("indicador.png", (174 + percentillc[estud]*0.74)*mm, 78.8*mm, 5*mm, 3*mm)
#     canvas.drawString((173.8 + percentillc[estud]*0.74)*mm, 85 * mm, str(percentillc[estud]))
    
#     # MATEMÁTICAS (Total)
#     canvas.drawString(122 * mm, 67.5 * mm, str(puntmatemest[estud]))
#     canvas.drawImage("indicadorB.png", (174 + percentilmt[estud]*0.74)*mm, 64.1*mm, 5*mm, 3*mm)
#     canvas.drawString((173.8 + percentilmt[estud]*0.74)*mm, 70 * mm, str(percentilmt[estud]))
    
#     # SOCIALES (Total)
#     canvas.drawString(122 * mm, 53.7 * mm, str(puntsociest[estud]))
#     canvas.drawImage("indicador.png", (174 + percentilsc[estud]*0.74)*mm, 49.8*mm, 5*mm, 3*mm)
#     canvas.drawString((173.8 + percentilsc[estud]*0.74)*mm, 56 * mm, str(percentilsc[estud]))
    
#     # CIENCIAS NATURALES
#     canvas.drawString(122 * mm, 39.5 * mm, str(puntnatuest[estud]))
#     canvas.drawImage("indicadorB.png", (174 + percentilnt[estud]*0.74)*mm, 36.7*mm, 5*mm, 3*mm)
#     canvas.drawString((173.8 + percentilnt[estud]*0.74)*mm, 43 * mm, str(percentilnt[estud]))
    
#     # INGLES
#     canvas.drawString(122 * mm, 24.8 * mm, str(puntinglest[estud]))
#     canvas.drawImage("indicador.png", (174 + percentilin[estud]*0.74)*mm, 21.7*mm, 5*mm, 3*mm)
#     canvas.drawString((173.8 + percentilin[estud]*0.74)*mm, 28 * mm, str(percentilin[estud]))
    
#     canvas.save()

for dd in range(1, ne2):
    imprimePDF(canvas, dd)

informepuntajescsv = []

# informepuntajescsv.append(['Documento', 'Primer Apellido', 'Segundo Apellido', 'Primer Nombre', 'Segundo Nombre', 'Puntaje Total', 'Puesto', 'LECTURA CRÍTICA', 'MATEMÁTICAS', 'SOCIALES', 'CIENCIAS NATURALES', 'INGLÉS'])

informepuntajescsv.append([
    'Documento', 'Primer Apellido', 'Segundo Apellido', 'Primer Nombre', 'Segundo Nombre',
    'Puntaje Total', 'Puesto',
    'Lectura Crítica',
    'Matemáticas',
    'Sociales',
    'Ciencias Naturales',
    'Inglés'
])


# for abc in range(1, ne2):
#     infestudtotal = [resultados1[abc][0], listaestudiantes[abc][1], listaestudiantes[abc][2], listaestudiantes[abc][3], listaestudiantes[abc][4], punttotalestfinal[abc], puestofinest[abc], puntlectcritest[abc], puntmatemest[abc], puntsociest[abc], puntnatuest[abc], puntinglest[abc]]
#     informepuntajescsv.append(infestudtotal)

for abc in range(1, ne2):
    infestudtotal = [
        resultados1[abc][0],
        listaestudiantes[abc][1],
        listaestudiantes[abc][2],
        listaestudiantes[abc][3],
        listaestudiantes[abc][4],
        punttotalestfinal[abc],
        puestofinest[abc],
        puntlectcritest[abc],
        puntmatemest[abc],
        puntsociest[abc],
        puntnatuest[abc],
        puntinglest[abc]
    ]
    informepuntajescsv.append(infestudtotal)


with open('Informepuntajes.csv', 'w') as informepuntajes_file:
    informepuntajes_writer = csv.writer(informepuntajes_file, delimiter=';')
    informepuntajes_writer.writerows(informepuntajescsv)

"""
with open('Informepuntajes.csv', 'w') as informepuntajes_file:
    informepuntajes_writer = csv.writer(informepuntajes_file, delimiter=';')
    informepuntajes_writer.writerow(['Documento', 'Primer Apellido', 'Segundo Apellido', 'Primer Nombre', 'Segundo Nombre', 'Puntaje', 'Puesto', 'LECTURA CRÍTICA', 'MATEMÁTICAS', 'Razonamiento Cauntitativo', 'Componente Matemáticas', 'SOCIALES', 'Ciudadanía', 'Componente Sociales', 'CIENCIAS NATURALES', 'INGLÉS'] )
    for abc in range(1, ne2):
        informepuntajes_writer.writerow([resultados1[abc][0], resultados1[abc][122], resultados1[abc][123], resultados1[abc][124], resultados1[abc][125], punttotalest[abc], puestoest[abc], puntlectcritest[abc], puntmatemest[abc], round(puntrazcuantest[abc]*100/10), round(puntsolomate[abc]*100/90), puntsociest[abc], round(puntciudest[abc]*100/36), round(puntsolosoci[abc]*100/64), puntnatuest[abc], puntinglest[abc]] )

"""
   
#Impresion de informes de resultados GENERALES DE RESPUESTAS para los docentes
doc = SimpleDocTemplate('INFORME RESULTADOS.pdf', pagesize=A4, leftMargin=22*mm, rightMargin=22*mm,
            topMargin=15*mm,bottomMargin=25*mm)
story = []
styles = getSampleStyleSheet()
styles.add(ParagraphStyle(name='Center', alignment=TA_CENTER))
#canvas.setFont("Helvetica", 13)
#canvas.drawString(87 * mm, 174 * mm, "GRAFICO ESTADÍSTICO DE PRUEBA")
logo = "Logo2a.png"
image = Image(logo, 160*mm, 20*mm)
image.hAlign = 'LEFT'
story.append(image)
#story.append(Spacer(20, 10))
story.append(Paragraph('INFORME DE RESULTADOS PARA DOCENTES', styles['Center']))

#Grafico estadístico de aciertos de Matemáticas y Razonamiento Cuantitativo
story.append(Spacer(20, 15))
story.append(Paragraph('REPORTE DE MATEMÁTICAS (número de respuestas correctas para cada pregunta):'))
story.append(Spacer(20, 20))
dat = Drawing(400, 200)
#aciertospregmat1 = (aciertospreguntass1[0:26])
#aciertospregmat2 = (aciertospreguntass2[26:51])
aciertospregmat1 = (aciertospreguntass1[ranmatem1[0]:(ranmatem1[-1]+1)])
aciertospregmat2 = (aciertospreguntass2[ranmatem2[0]:(ranmatem2[-1]+1)])
aciertospregmat1+=aciertospregmat2
data = [
       (aciertospregmat1),
       ] 
names = ["P %s" % ag for ag in range(1, len(data[0])+2)]
bc = VerticalBarChart()
bc.x = (len(ranmatem1)+len(ranmatem2))
bc.y = 50
bc.height = 150
bc.width = 400
bc.data = data
bc.strokeColor = colors.black
bc.bars[0].fillColor = colors.blue
#bc.bars[(0, 0)].fillColor = colors.red
#bc.bars[(0, 1)].fillColor = colors.red
#bc.bars[(0, 2)].fillColor = colors.red
#bc.bars[(0, 6)].fillColor = colors.red
#bc.bars[(0, 7)].fillColor = colors.red
#bc.bars[(0, 11)].fillColor = colors.red
#bc.bars[(0, 15)].fillColor = colors.red
#bc.bars[(0, 16)].fillColor = colors.red
#bc.bars[(0, 20)].fillColor = colors.red
#bc.bars[(0, 21)].fillColor = colors.red
#bc.bars[(0, 22)].fillColor = colors.red
#bc.bars[(0, 24)].fillColor = colors.red
#bc.bars[(0, 25)].fillColor = colors.red
#bc.bars[(0, 30)].fillColor = colors.red
#bc.bars[(0, 31)].fillColor = colors.red
#bc.bars[(0, 32)].fillColor = colors.red
#bc.bars[(0, 33)].fillColor = colors.red
for asd in ranrazcuant1:
    bc.bars[(0, asd-1)].fillColor = colors.red
for asdf in ranrazcuant2:
    bc.bars[(0, asdf-1)].fillColor = colors.red
bc.valueAxis.valueMin = 0
bc.valueAxis.valueMax = ne2
bc.valueAxis.valueStep = 5  #paso de distancia entre punto y punto
bc.categoryAxis.labels.boxAnchor = 'ne'
bc.categoryAxis.labels.dx = -5
bc.categoryAxis.labels.dy = -2
bc.categoryAxis.labels.angle = 90
bc.categoryAxis.labels.fontName = 'Helvetica'
bc.categoryAxis.labels.fontSize = 7
bc.categoryAxis.categoryNames = names
bc.groupSpacing = 4
bc.barSpacing = 2
#bc.categoryAxis.style = 'stacked'  # Una variación del gráfico
dat.add(bc)
#pprint.pprint(bc.getProperties())
story.append(dat)
story.append(Paragraph('Las barras de color rojo corresponden a Razonamiento Cuantitativo y las de color azul a Matemáticas', styles['Center']))
story.append(Spacer(20, 20))

#Grafico estadístico de aciertos de Lectura Crítica
story.append(Spacer(20, 10))
story.append(Paragraph('REPORTE DE LECTURA CRÍTICA (número de respuestas correctas para cada pregunta):'))
story.append(Spacer(20, 20))
datlc = Drawing(400, 200)
aciertospreglc = (aciertospreguntass1[ranlectcrit[0]:(ranlectcrit[-1]+1)])
#aciertospregmat2 = (aciertospreguntass2[21:41])
#aciertospregmat1+=aciertospregmat2
datalc = [
       (aciertospreglc),
       ] 
#names = ["P %s" % ag for ag in range(26, len(datalc[0])+22)]
names = ["P %s" % ag for ag in ranlectcrit]
bclc = VerticalBarChart()
bclc.x = 50
bclc.y = 50
bclc.height = 150
bclc.width = 400
bclc.data = datalc
bclc.strokeColor = colors.black
bclc.bars[0].fillColor = colors.blue
bclc.valueAxis.valueMin = 0
bclc.valueAxis.valueMax = ne2
bclc.valueAxis.valueStep = 5  #paso de distancia entre punto y punto
bclc.categoryAxis.labels.boxAnchor = 'ne'
bclc.categoryAxis.labels.dx = -5
bclc.categoryAxis.labels.dy = -2
bclc.categoryAxis.labels.angle = 90
bclc.categoryAxis.labels.fontName = 'Helvetica'
bclc.categoryAxis.labels.fontSize = 7
bclc.categoryAxis.categoryNames = names
bclc.groupSpacing = 4
bclc.barSpacing = 2
#bc.categoryAxis.style = 'stacked'  # Una variación del gráfico
datlc.add(bclc)
#pprint.pprint(bc.getProperties())
story.append(datlc)
#story.append(Paragraph('Las barras de color rojo corresponden a Razonamiento Cuantitativo y las de color azul a Matemáticas', styles['Center']))
story.append(Spacer(20, 65))

#Grafico estadístico de aciertos de Sociales y Competencias ciudadanas
story.append(Spacer(20, 50))
story.append(Paragraph('REPORTE DE SOCIALES (número de respuestas correctas para cada pregunta):'))
story.append(Spacer(20, 10))
datsc = Drawing(400, 200)
aciertospregsc1 = (aciertospreguntass1[ransoci1[0]:(ransoci1[-1]+1)])
aciertospregsc2 = (aciertospreguntass2[ransoci2[0]:(ransoci2[-1]+1)])
aciertospregsc1+=aciertospregsc2
datasc = [
       (aciertospregsc1),
       ] 
names = ["P %s" % ag for ag in range(1, len(datasc[0])+2)]
bcsc = VerticalBarChart()
bcsc.x = 50
bcsc.y = 50
bcsc.height = 150
bcsc.width = 400
bcsc.data = datasc
bcsc.strokeColor = colors.black
bcsc.bars[0].fillColor = colors.blue
#bcsc.bars[(0, 3)].fillColor = colors.red
#bcsc.bars[(0, 4)].fillColor = colors.red
#bcsc.bars[(0, 6)].fillColor = colors.red
#bcsc.bars[(0, 7)].fillColor = colors.red
#bcsc.bars[(0, 12)].fillColor = colors.red
#bcsc.bars[(0, 14)].fillColor = colors.red
#bcsc.bars[(0, 15)].fillColor = colors.red
#bcsc.bars[(0, 16)].fillColor = colors.red
#bcsc.bars[(0, 17)].fillColor = colors.red
#bcsc.bars[(0, 18)].fillColor = colors.red
#bcsc.bars[(0, 19)].fillColor = colors.red
#bcsc.bars[(0, 20)].fillColor = colors.red
#bcsc.bars[(0, 21)].fillColor = colors.red
#bcsc.bars[(0, 22)].fillColor = colors.red
#bcsc.bars[(0, 23)].fillColor = colors.red
#bcsc.bars[(0, 24)].fillColor = colors.red
#bcsc.bars[(0, 25)].fillColor = colors.red
#bcsc.bars[(0, 28)].fillColor = colors.red
#bcsc.bars[(0, 30)].fillColor = colors.red
#bcsc.bars[(0, 32)].fillColor = colors.red
#bcsc.bars[(0, 33)].fillColor = colors.red
#bcsc.bars[(0, 37)].fillColor = colors.red
#bcsc.bars[(0, 38)].fillColor = colors.red
#bcsc.bars[(0, 42)].fillColor = colors.red
#bcsc.bars[(0, 44)].fillColor = colors.red
#bcsc.bars[(0, 47)].fillColor = colors.red
#bcsc.bars[(0, 48)].fillColor = colors.red
#bcsc.bars[(0, 49)].fillColor = colors.red

rancolorsoci1 = []
for xsoc in ransolosoci1:
    rancolorsoci1.append(xsoc - ransoci1[0])

rancolorsoci2 = []
for xsoc2 in ransolosoci2:
    rancolorsoci1.append(xsoc2 - ransoci2[0] + len(ransoci1))

for asdr in rancolorsoci1:
   # bc.bars[(0, asdr-1)].fillColor = colors.red
    bcsc.bars[(0, asdr)].fillColor = colors.red
for asdrf in rancolorsoci2:
    bcsc.bars[(0, asdrf-1)].fillColor = colors.red
bcsc.valueAxis.valueMin = 0
bcsc.valueAxis.valueMax = ne2 #NUMERO MÁXIMO DE DATOS O ESTUDIANTES
bcsc.valueAxis.valueStep = 5  #paso de distancia entre punto y punto
bcsc.categoryAxis.labels.boxAnchor = 'ne'
bcsc.categoryAxis.labels.dx = -5
bcsc.categoryAxis.labels.dy = -2
bcsc.categoryAxis.labels.angle = 90
bcsc.categoryAxis.labels.fontName = 'Helvetica'
bcsc.categoryAxis.labels.fontSize = 7
bcsc.categoryAxis.categoryNames = names
bcsc.groupSpacing = 4
bcsc.barSpacing = 2
#bc.categoryAxis.style = 'stacked'  # Una variación del gráfico
datsc.add(bcsc)
#pprint.pprint(bc.getProperties())
story.append(datsc)
story.append(Paragraph('Las barras de color rojo corresponden a Sociales y las de color azul a Competencias Ciudadanas', styles['Center']))
story.append(Spacer(20, 10))

#Grafico estadístico de aciertos de Ciencias Naturales Sesión 1
story.append(Paragraph('REPORTE DE CIENCIAS NATURALES - SESIÓN 1 (número de respuestas correctas para cada pregunta):'))
story.append(Spacer(20, 10))
datnt1 = Drawing(400, 200)
aciertospregnt1 = (aciertospreguntass1[rannatu1[0]:(rannatu1[-1]+1)])
#aciertospregmat2 = (aciertospreguntass2[21:41])
#aciertospregnt1+=aciertospregnt2
datant1 = [
       (aciertospregnt1),
       ] 
names = ["P %s" % ag for ag in rannatu1]
bcnt1 = VerticalBarChart()
bcnt1.x = len(rannatu1)
bcnt1.y = 50
bcnt1.height = 150
bcnt1.width = 400
bcnt1.data = datant1
bcnt1.strokeColor = colors.black
bcnt1.bars[0].fillColor = colors.blue
bcnt1.valueAxis.valueMin = 0
bcnt1.valueAxis.valueMax = ne2
bcnt1.valueAxis.valueStep = 5  #paso de distancia entre punto y punto
bcnt1.categoryAxis.labels.boxAnchor = 'ne'
bcnt1.categoryAxis.labels.dx = -5
bcnt1.categoryAxis.labels.dy = -2
bcnt1.categoryAxis.labels.angle = 90
bcnt1.categoryAxis.labels.fontName = 'Helvetica'
bcnt1.categoryAxis.labels.fontSize = 7
bcnt1.categoryAxis.categoryNames = names
bcnt1.groupSpacing = 4
bcnt1.barSpacing = 2
#bc.categoryAxis.style = 'stacked'  # Una variación del gráfico
datnt1.add(bcnt1)
#pprint.pprint(bc.getProperties())
story.append(datnt1)
#story.append(Paragraph('Las barras de color rojo corresponden a Razonamiento Cuantitativo y las de color azul a Matemáticas', styles['Center']))
#story.append(Spacer(20, 10))

#Grafico estadístico de aciertos de Ciencias Naturales Sesión 2
story.append(Paragraph('REPORTE DE CIENCIAS NATURALES - SESIÓN 2 (número de respuestas correctas para cada pregunta):'))
story.append(Spacer(20, 10))
datnt2 = Drawing(400, 200)
aciertospregnt2 = (aciertospreguntass2[rannatu2[0]:(rannatu2[-1]+1)])
#aciertospregmat2 = (aciertospreguntass2[21:41])
#aciertospregmat1+=aciertospregmat2
datant2 = [
       (aciertospregnt2),
       ] 
names = ["P %s" % ag for ag in rannatu2]
bcnt2 = VerticalBarChart()
bcnt2.x = len(rannatu2)
bcnt2.y = 50
bcnt2.height = 150
bcnt2.width = 400
bcnt2.data = datant2
bcnt2.strokeColor = colors.black
bcnt2.bars[0].fillColor = colors.blue
bcnt2.valueAxis.valueMin = 0
bcnt2.valueAxis.valueMax = ne2
bcnt2.valueAxis.valueStep = 5  #paso de distancia entre punto y punto
bcnt2.categoryAxis.labels.boxAnchor = 'ne'
bcnt2.categoryAxis.labels.dx = -5
bcnt2.categoryAxis.labels.dy = -2
bcnt2.categoryAxis.labels.angle = 90
bcnt2.categoryAxis.labels.fontName = 'Helvetica'
bcnt2.categoryAxis.labels.fontSize = 7
bcnt2.categoryAxis.categoryNames = names
bcnt2.groupSpacing = 4
bcnt2.barSpacing = 2
#bc.categoryAxis.style = 'stacked'  # Una variación del gráfico
datnt2.add(bcnt2)
#pprint.pprint(bc.getProperties())
story.append(datnt2)
#story.append(Paragraph('Las barras de color rojo corresponden a Razonamiento Cuantitativo y las de color azul a Matemáticas', styles['Center']))
story.append(Spacer(20, 10))

#Grafico estadístico de aciertos de INGLÉS
story.append(Paragraph('REPORTE DE INGLÉS (número de respuestas correctas para cada pregunta):'))
story.append(Spacer(20, 10))
dating = Drawing(400, 200)
aciertospreging = (aciertospreguntass2[raningl[0]:(raningl[-1]+1)])
#aciertospregmat2 = (aciertospreguntass2[21:41])
#aciertospregmat1+=aciertospregmat2
dataing = [
       (aciertospreging),
       ] 
names = ["P %s" % ag for ag in raningl]
bcing = VerticalBarChart()
bcing.x = 50
bcing.y = 50
bcing.height = 150
bcing.width = 400
bcing.data = dataing
bcing.strokeColor = colors.black
bcing.bars[0].fillColor = colors.blue
bcing.valueAxis.valueMin = 0
bcing.valueAxis.valueMax = ne2
bcing.valueAxis.valueStep = 5  #paso de distancia entre punto y punto
bcing.categoryAxis.labels.boxAnchor = 'ne'
bcing.categoryAxis.labels.dx = -5
bcing.categoryAxis.labels.dy = -2
bcing.categoryAxis.labels.angle = 90
bcing.categoryAxis.labels.fontName = 'Helvetica'
bcing.categoryAxis.labels.fontSize = 7
bcing.categoryAxis.categoryNames = names
bcing.groupSpacing = 4
bcing.barSpacing = 2
#bc.categoryAxis.style = 'stacked'  # Una variación del gráfico
dating.add(bcing)
#pprint.pprint(bc.getProperties())
story.append(dating)
#story.append(Paragraph('Las barras de color rojo corresponden a Razonamiento Cuantitativo y las de color azul a Matemáticas', styles['Center']))
story.append(Spacer(20, 10))

story.append(Paragraph('INFORME DE RESULTADOS POR COMPETENCIAS Y COMPONENTES', styles['Center']))
story.append(Spacer(20, 10))
story.append(Paragraph('A continuación se presenta para cada una de las areas el detalle de promedio de aciertos por cada componente así como el porcentaje que corresponde a dicho numero de aciertos. De la misma manera, se presentan tanto el promedio del número de aciertos como el porcentaje al que corresponde dicho promedio para cada competencia del área.'))
story.append(Spacer(20, 20))
story.append(Paragraph('RESULTADO POR COMPONENTES Y COMPETENCIAS DE MATEMÁTICAS:'))
story.append(Spacer(20, 10))
##ANÁLISIS DE COMPETENCIAS Y COMPONENTES DEL AREA DE MATEMÁTICAS

##CREACIÓN DE CADA UNA DE LAS MATRICES QUE CONTIENEN LAS COMPETENCIAS Y COMPONENTES
rangmatem1 = []
rangmatem1.append([])
rangmatem1.append([])
rangmatem1.append([])
rangmatem1.append([])
rangmatem1a = []
rangmatem1a.append([])
rangmatem1a.append([])
rangmatem1a.append([])
rangmatem1a.append([])
for rmat in ranmatem1:
    rangmatem1[0].append(rmat)
    rangmatem1[1].append(puntajessesion1[4][rmat])
    rangmatem1[2].append(puntajessesion1[5][rmat])
    rangmatem1[3].append(aciertospregmat1[rmat-1])
    rangmatem1a[0].append(rmat)
    rangmatem1a[1].append(puntajessesion1[4][rmat])
    rangmatem1a[2].append(puntajessesion1[5][rmat])
    rangmatem1a[3].append(aciertospregmat1[rmat-1])


for rmat2 in ranmatem2:
    rangmatem1[0].append(rangmatem1[0][-1]+1)
    rangmatem1[1].append(puntajessesion2[4][rmat2])
    rangmatem1[2].append(puntajessesion2[5][rmat2])
    rangmatem1[3].append(aciertospregmat2[rmat2-ranmatem2[0]])
    rangmatem1a[0].append(rmat2)
    rangmatem1a[1].append(puntajessesion2[4][rmat2])
    rangmatem1a[2].append(puntajessesion2[5][rmat2])
    rangmatem1a[3].append(aciertospregmat2[rmat2-ranmatem2[0]])

##COMPARACIÓN Y  ANALISIS DE LAS COMPETENCIAS

while len(rangmatem1[0])!=0:
    compmat1 = []
    compmat1.append([])
    compmat1.append([])
    compmat1.append([])
    for at in range(len(rangmatem1[0])):
        if rangmatem1[1][at]==rangmatem1[1][0]:
            compmat1[0].append(rangmatem1[0][at])
            compmat1[1].append(rangmatem1[1][at])
            compmat1[2].append(rangmatem1[3][at])
    #print(compmat1[1][0])
    story.append(Paragraph('Competencia de '+compmat1[1][0]+':   Promedio: '+str(round(sum(compmat1[2])/len(compmat1[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compmat1[2])/len(compmat1[2]))*100/ne2, ndigits=2))+'%'))
    #print('Competencia de '+compmat1[1][0]+':   Promedio: '+str(round(sum(compmat1[2])/len(compmat1[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compmat1[2])/len(compmat1[2]))*100/ne2, ndigits=2))+'%')

    for nsd in compmat1[0]:
        datocomp = rangmatem1[0].index(nsd)
        rangmatem1[0].pop(datocomp)
        rangmatem1[1].pop(datocomp)
        rangmatem1[2].pop(datocomp)
        rangmatem1[3].pop(datocomp)
 
story.append(Spacer(20, 10))
## Análisis de COMPONENTES por area de matemáticas
while len(rangmatem1a[0])!=0:
    compmat1a = []
    compmat1a.append([])
    compmat1a.append([])
    compmat1a.append([])
    for atd in range(len(rangmatem1a[0])):
        if rangmatem1a[2][atd]==rangmatem1a[2][0]:
            compmat1a[0].append(rangmatem1a[0][atd])
            compmat1a[1].append(rangmatem1a[2][atd])
            compmat1a[2].append(rangmatem1a[3][atd])
    story.append(Paragraph('Componente de '+compmat1a[1][0]+':   Promedio: '+str(round(sum(compmat1a[2])/len(compmat1a[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compmat1a[2])/len(compmat1a[2]))*100/ne2, ndigits=2))+'%'))
    #print('Componente de '+compmat1a[1][0]+':   Promedio: '+str(round(sum(compmat1a[2])/len(compmat1a[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compmat1a[2])/len(compmat1a[2]))*100/ne2, ndigits=2))+'%')
    #print(compmat1a[1][0])
    #print(sum(compmat1a[2]))

    for nsdd in compmat1a[0]:
        datocompd = rangmatem1a[0].index(nsdd)
        rangmatem1a[0].pop(datocompd)
        rangmatem1a[1].pop(datocompd)
        rangmatem1a[2].pop(datocompd)
        rangmatem1a[3].pop(datocompd)



story.append(Spacer(20, 20))
story.append(Paragraph('RESULTADO POR COMPONENTES Y COMPETENCIAS DE LECTURA CRÍTICA:'))
story.append(Spacer(20, 10))
##ANÁLISIS DE COMPETENCIAS Y COMPONENTES DEL AREA DE LECTURA CRÍTICA

##CREACIÓN DE CADA UNA DE LAS MATRICES QUE CONTIENEN LAS COMPETENCIAS Y COMPONENTES
ranglect1 = []
ranglect1.append([])
ranglect1.append([])
ranglect1.append([])
ranglect1.append([])
ranglect1a = []
ranglect1a.append([])
ranglect1a.append([])
ranglect1a.append([])
ranglect1a.append([])
for rlect in ranlectcrit:
    ranglect1[0].append(rlect)
    ranglect1[1].append(puntajessesion1[4][rlect])
    ranglect1[2].append(puntajessesion1[5][rlect])
    ranglect1[3].append(aciertospreglc[rlect-ranlectcrit[0]])
    ranglect1a[0].append(rlect)
    ranglect1a[1].append(puntajessesion1[4][rlect])
    ranglect1a[2].append(puntajessesion1[5][rlect])
    ranglect1a[3].append(aciertospreglc[rlect-ranlectcrit[0]])


#for rmat2 in ranlectcrit:
#    ranglect1[0].append(rangmatem1[0][-1]+1)
#    ranglect1[1].append(puntajessesion2[4][rmat2])
#    ranglect1[2].append(puntajessesion2[5][rmat2])
#    ranglect1[3].append(aciertospregmat2[rmat2-ranmatem2[0]])
#    ranglect1a[0].append(rmat2)
#    ranglect1a[1].append(puntajessesion2[4][rmat2])
#    ranglect1a[2].append(puntajessesion2[5][rmat2])
#    ranglect1a[3].append(aciertospregmat2[rmat2-ranmatem2[0]])

##COMPARACIÓN Y  ANALISIS DE LAS COMPETENCIAS

while len(ranglect1[0])!=0:
    complect1 = []
    complect1.append([])
    complect1.append([])
    complect1.append([])
    for atlc in range(len(ranglect1[0])):
        if ranglect1[1][atlc]==ranglect1[1][0]:
            complect1[0].append(ranglect1[0][atlc])
            complect1[1].append(ranglect1[1][atlc])
            complect1[2].append(ranglect1[3][atlc])
    #print(compmat1[1][0])
    story.append(Paragraph('Competencia de '+complect1[1][0]+':   Promedio: '+str(round(sum(complect1[2])/len(complect1[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(complect1[2])/len(complect1[2]))*100/ne2, ndigits=2))+'%'))
    #print('Competencia de '+complect1[1][0]+':   Promedio: '+str(round(sum(complect1[2])/len(complect1[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(complect1[2])/len(complect1[2]))*100/ne2, ndigits=2))+'%')

    for nsdlc in complect1[0]:
        datocomp = ranglect1[0].index(nsdlc)
        ranglect1[0].pop(datocomp)
        ranglect1[1].pop(datocomp)
        ranglect1[2].pop(datocomp)
        ranglect1[3].pop(datocomp)

story.append(Spacer(20, 10))
## Análisis de COMPONENTES por area de LECTURA CRITICA
while len(ranglect1a[0])!=0:
    complect1a = []
    complect1a.append([])
    complect1a.append([])
    complect1a.append([])
    for atdlc in range(len(ranglect1a[0])):
        if ranglect1a[2][atdlc]==ranglect1a[2][0]:
            complect1a[0].append(ranglect1a[0][atdlc])
            complect1a[1].append(ranglect1a[2][atdlc])
            complect1a[2].append(ranglect1a[3][atdlc])
    story.append(Paragraph('Componente de '+complect1a[1][0]+':   Promedio: '+str(round(sum(complect1a[2])/len(complect1a[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(complect1a[2])/len(complect1a[2]))*100/ne2, ndigits=2))+'%'))
    #print('Componente de '+complect1a[1][0]+':   Promedio: '+str(round(sum(complect1a[2])/len(complect1a[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(complect1a[2])/len(complect1a[2]))*100/ne2, ndigits=2))+'%')
    #print(complect1a[1][0])
    #print(sum(complect1a[2]))

    for nsddlc in complect1a[0]:
        datocompdlc = ranglect1a[0].index(nsddlc)
        ranglect1a[0].pop(datocompdlc)
        ranglect1a[1].pop(datocompdlc)
        ranglect1a[2].pop(datocompdlc)
        ranglect1a[3].pop(datocompdlc)


story.append(Spacer(20, 20))

story.append(Paragraph('RESULTADO POR COMPONENTES Y COMPETENCIAS DE CIENCIAS SOCIALES:'))
story.append(Spacer(20, 10))

##ANÁLISIS DE COMPETENCIAS Y COMPONENTES DEL AREA DE SOCIALES

##CREACIÓN DE CADA UNA DE LAS MATRICES QUE CONTIENEN LAS COMPETENCIAS Y COMPONENTES
rangsoci1 = []
rangsoci1.append([])
rangsoci1.append([])
rangsoci1.append([])
rangsoci1.append([])
rangsoci1a = []
rangsoci1a.append([])
rangsoci1a.append([])
rangsoci1a.append([])
rangsoci1a.append([])
for rsoci in ransoci1:
    rangsoci1[0].append(rsoci)
    rangsoci1[1].append(puntajessesion1[4][rsoci])
    rangsoci1[2].append(puntajessesion1[5][rsoci])
    rangsoci1[3].append(aciertospregsc1[rsoci-ransoci1[0]])
    rangsoci1a[0].append(rsoci)
    rangsoci1a[1].append(puntajessesion1[4][rsoci])
    rangsoci1a[2].append(puntajessesion1[5][rsoci])
    rangsoci1a[3].append(aciertospregsc1[rsoci-ransoci1[0]])


for rsoci2 in ransoci2:
    rangsoci1[0].append(rangsoci1[0][-1]+1)
    rangsoci1[1].append(puntajessesion2[4][rsoci2])
    rangsoci1[2].append(puntajessesion2[5][rsoci2])
    rangsoci1[3].append(aciertospregsc2[rsoci2-ransoci2[0]])
    rangsoci1a[0].append(rsoci2)
    rangsoci1a[1].append(puntajessesion2[4][rsoci2])
    rangsoci1a[2].append(puntajessesion2[5][rsoci2])
    rangsoci1a[3].append(aciertospregsc2[rsoci2-ransoci2[0]])

##COMPARACIÓN Y  ANALISIS DE LAS COMPETENCIAS

while len(rangsoci1[0])!=0:
    compsoci1 = []
    compsoci1.append([])
    compsoci1.append([])
    compsoci1.append([])
    for atsc in range(len(rangsoci1[0])):
        if rangsoci1[1][atsc]==rangsoci1[1][0]:
            compsoci1[0].append(rangsoci1[0][atsc])
            compsoci1[1].append(rangsoci1[1][atsc])
            compsoci1[2].append(rangsoci1[3][atsc])
    #print(compmat1[1][0])
    story.append(Paragraph('Competencia de '+compsoci1[1][0]+':   Promedio: '+str(round(sum(compsoci1[2])/len(compsoci1[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compsoci1[2])/len(compsoci1[2]))*100/ne2, ndigits=2))+'%'))
    #print('Competencia de '+compsoci1[1][0]+':   Promedio: '+str(round(sum(compsoci1[2])/len(compsoci1[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compsoci1[2])/len(compsoci1[2]))*100/ne2, ndigits=2))+'%')

    for nsdsc in compsoci1[0]:
        datocompsc = rangsoci1[0].index(nsdsc)
        rangsoci1[0].pop(datocompsc)
        rangsoci1[1].pop(datocompsc)
        rangsoci1[2].pop(datocompsc)
        rangsoci1[3].pop(datocompsc)

    
story.append(Spacer(20, 10))

## Análisis de COMPONENTES por area de SOCIALES
while len(rangsoci1a[0])!=0:
    compsoci1a = []
    compsoci1a.append([])
    compsoci1a.append([])
    compsoci1a.append([])
    for atdsc in range(len(rangsoci1a[0])):
        if rangsoci1a[2][atdsc]==rangsoci1a[2][0]:
            compsoci1a[0].append(rangsoci1a[0][atdsc])
            compsoci1a[1].append(rangsoci1a[2][atdsc])
            compsoci1a[2].append(rangsoci1a[3][atdsc])
    story.append(Paragraph('Componente de '+compsoci1a[1][0]+':   Promedio: '+str(round(sum(compsoci1a[2])/len(compsoci1a[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compsoci1a[2])/len(compsoci1a[2]))*100/ne2, ndigits=2))+'%'))
    #print('Componente de '+compsoci1a[1][0]+':   Promedio: '+str(round(sum(compsoci1a[2])/len(compsoci1a[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compsoci1a[2])/len(compsoci1a[2]))*100/ne2, ndigits=2))+'%')
    #print(compmat1a[1][0])
    #print(sum(compmat1a[2]))

    for nsddsc in compsoci1a[0]:
        datocompdsc = rangsoci1a[0].index(nsddsc)
        rangsoci1a[0].pop(datocompdsc)
        rangsoci1a[1].pop(datocompdsc)
        rangsoci1a[2].pop(datocompdsc)
        rangsoci1a[3].pop(datocompdsc)

story.append(Spacer(20, 20))
story.append(Paragraph('RESULTADO POR COMPONENTES Y COMPETENCIAS DE CIENCIAS NATURALES:'))
story.append(Spacer(20, 10))
##ANÁLISIS DE COMPETENCIAS Y COMPONENTES DEL AREA DE CIENCIAS NATURALES

##CREACIÓN DE CADA UNA DE LAS MATRICES QUE CONTIENEN LAS COMPETENCIAS Y COMPONENTES
rangnatu1 = []
rangnatu1.append([])
rangnatu1.append([])
rangnatu1.append([])
rangnatu1.append([])
rangnatu1a = []
rangnatu1a.append([])
rangnatu1a.append([])
rangnatu1a.append([])
rangnatu1a.append([])
for rnatu in rannatu1:
    rangnatu1[0].append(rnatu)
    rangnatu1[1].append(puntajessesion1[4][rnatu])
    rangnatu1[2].append(puntajessesion1[5][rnatu])
    rangnatu1[3].append(aciertospregnt1[rnatu-rannatu1[0]])
    rangnatu1a[0].append(rnatu)
    rangnatu1a[1].append(puntajessesion1[4][rnatu])
    rangnatu1a[2].append(puntajessesion1[5][rnatu])
    rangnatu1a[3].append(aciertospregnt1[rnatu-rannatu1[0]])


for rnatu2 in rannatu2:
    rangnatu1[0].append(rangnatu1[0][-1]+1)
    rangnatu1[1].append(puntajessesion2[4][rnatu2])
    rangnatu1[2].append(puntajessesion2[5][rnatu2])
    rangnatu1[3].append(aciertospregnt2[rnatu2-rannatu2[0]])
    rangnatu1a[0].append(rnatu2)
    rangnatu1a[1].append(puntajessesion2[4][rnatu2])
    rangnatu1a[2].append(puntajessesion2[5][rnatu2])
    rangnatu1a[3].append(aciertospregnt2[rnatu2-rannatu2[0]])

##COMPARACIÓN Y  ANALISIS DE LAS COMPETENCIAS

while len(rangnatu1[0])!=0:
    compnatu1 = []
    compnatu1.append([])
    compnatu1.append([])
    compnatu1.append([])
    for atnt in range(len(rangnatu1[0])):
        if rangnatu1[1][atnt]==rangnatu1[1][0]:
            compnatu1[0].append(rangnatu1[0][atnt])
            compnatu1[1].append(rangnatu1[1][atnt])
            compnatu1[2].append(rangnatu1[3][atnt])
    #print(compmat1[1][0])
    story.append(Paragraph('Competencia de '+compnatu1[1][0]+':   Promedio: '+str(round(sum(compnatu1[2])/len(compnatu1[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compnatu1[2])/len(compnatu1[2]))*100/ne2, ndigits=2))+'%'))
    #print('Competencia de '+compnatu1[1][0]+':   Promedio: '+str(round(sum(compnatu1[2])/len(compnatu1[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compnatu1[2])/len(compsoci1[2]))*100/ne2, ndigits=2))+'%')

    for nsdnt in compnatu1[0]:
        datocompnt = rangnatu1[0].index(nsdnt)
        rangnatu1[0].pop(datocompnt)
        rangnatu1[1].pop(datocompnt)
        rangnatu1[2].pop(datocompnt)
        rangnatu1[3].pop(datocompnt)

    
story.append(Spacer(20, 10))

## Análisis de COMPONENTES por area de CIENCIAS NATURALES
while len(rangnatu1a[0])!=0:
    compnatu1a = []
    compnatu1a.append([])
    compnatu1a.append([])
    compnatu1a.append([])
    for atdnt in range(len(rangnatu1a[0])):
        if rangnatu1a[2][atdnt]==rangnatu1a[2][0]:
            compnatu1a[0].append(rangnatu1a[0][atdnt])
            compnatu1a[1].append(rangnatu1a[2][atdnt])
            compnatu1a[2].append(rangnatu1a[3][atdnt])
    story.append(Paragraph('Componente de '+compnatu1a[1][0]+':   Promedio: '+str(round(sum(compnatu1a[2])/len(compnatu1a[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compnatu1a[2])/len(compnatu1a[2]))*100/ne2, ndigits=2))+'%'))
    #print('Componente de '+compnatu1a[1][0]+':   Promedio: '+str(round(sum(compnatu1a[2])/len(compnatu1a[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compnatu1a[2])/len(compnatu1a[2]))*100/ne2, ndigits=2))+'%')
    #print(compmat1a[1][0])
    #print(sum(compmat1a[2]))

    for nsddnt in compnatu1a[0]:
        datocompdnt = rangnatu1a[0].index(nsddnt)
        rangnatu1a[0].pop(datocompdnt)
        rangnatu1a[1].pop(datocompdnt)
        rangnatu1a[2].pop(datocompdnt)
        rangnatu1a[3].pop(datocompdnt)


story.append(Spacer(20, 20))

story.append(Paragraph('RESULTADO POR COMPONENTES Y COMPETENCIAS DE INGLÉS:'))
story.append(Spacer(20, 10))

##ANÁLISIS DE COMPETENCIAS Y COMPONENTES DEL AREA DE LECTURA INGLÉS

##CREACIÓN DE CADA UNA DE LAS MATRICES QUE CONTIENEN LAS COMPETENCIAS Y COMPONENTES

#print(raningl)
#print(len(raningl))
#print(aciertospreging)
#print(len(aciertospreging))
rangingl1 = []
rangingl1.append([])
rangingl1.append([])
rangingl1.append([])
rangingl1.append([])
rangingl1a = []
rangingl1a.append([])
rangingl1a.append([])
rangingl1a.append([])
rangingl1a.append([])
for ringl in raningl:
    rangingl1[0].append(ringl)
    rangingl1[1].append(puntajessesion2[4][ringl])
    rangingl1[2].append(puntajessesion2[5][ringl])
    rangingl1[3].append(aciertospreging[ringl-raningl[0]])
    rangingl1a[0].append(ringl)
    rangingl1a[1].append(puntajessesion2[4][ringl])
    rangingl1a[2].append(puntajessesion2[5][ringl])
    rangingl1a[3].append(aciertospreging[ringl-raningl[0]])


#for rmat2 in ranlectcrit:
#    ranglect1[0].append(rangmatem1[0][-1]+1)
#    ranglect1[1].append(puntajessesion2[4][rmat2])
#    ranglect1[2].append(puntajessesion2[5][rmat2])
#    ranglect1[3].append(aciertospregmat2[rmat2-ranmatem2[0]])
#    ranglect1a[0].append(rmat2)
#    ranglect1a[1].append(puntajessesion2[4][rmat2])
#    ranglect1a[2].append(puntajessesion2[5][rmat2])
#    ranglect1a[3].append(aciertospregmat2[rmat2-ranmatem2[0]])

##COMPARACIÓN Y  ANALISIS DE LAS COMPETENCIAS

while len(rangingl1[0])!=0:
    compingl1 = []
    compingl1.append([])
    compingl1.append([])
    compingl1.append([])
    for atin in range(len(rangingl1[0])):
        if rangingl1[1][atin]==rangingl1[1][0]:
            compingl1[0].append(rangingl1[0][atin])
            compingl1[1].append(rangingl1[1][atin])
            compingl1[2].append(rangingl1[3][atin])
    #print(compmat1[1][0])
    story.append(Paragraph('Competencia de '+compingl1[1][0]+':   Promedio: '+str(round(sum(compingl1[2])/len(compingl1[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compingl1[2])/len(compingl1[2]))*100/ne2, ndigits=2))+'%'))
    #print('Competencia de '+compingl1[1][0]+':   Promedio: '+str(round(sum(compingl1[2])/len(compingl1[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compingl1[2])/len(compingl1[2]))*100/ne2, ndigits=2))+'%')

    for nsdin in compingl1[0]:
        datocompin = rangingl1[0].index(nsdin)
        rangingl1[0].pop(datocompin)
        rangingl1[1].pop(datocompin)
        rangingl1[2].pop(datocompin)
        #rangingl1[3].pop(datocompin)

story.append(Spacer(20, 10))
## Análisis de COMPONENTES por area de INGLÉS
while len(rangingl1a[0])!=0:
    compingl1a = []
    compingl1a.append([])
    compingl1a.append([])
    compingl1a.append([])
    for atdin in range(len(rangingl1a[0])):
        if rangingl1a[2][atdin]==rangingl1a[2][0]:
            compingl1a[0].append(rangingl1a[0][atdin])
            compingl1a[1].append(rangingl1a[2][atdin])
            compingl1a[2].append(rangingl1a[3][atdin])
    story.append(Paragraph('Componente de '+compingl1a[1][0]+':   Promedio: '+str(round(sum(compingl1a[2])/len(compingl1a[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compingl1a[2])/len(compingl1a[2]))*100/ne2, ndigits=2))+'%'))
    #print('Componente de '+compingl1a[1][0]+':   Promedio: '+str(round(sum(compingl1a[2])/len(compingl1a[2]), ndigits=2))+'  Porcentaje: '+str(round((sum(compingl1a[2])/len(compingl1a[2]))*100/ne2, ndigits=2))+'%')
    #print(complect1a[1][0])
    #print(sum(complect1a[2]))

    for nsddin in compingl1a[0]:
        datocompdin = rangingl1a[0].index(nsddin)
        rangingl1a[0].pop(datocompdin)
        rangingl1a[1].pop(datocompdin)
        rangingl1a[2].pop(datocompdin)
        rangingl1a[3].pop(datocompdin)


doc.build(story)
os.system('INFORME RESULTADOS.pdf')

#Impresion de informes de resultados GENERALES DE RESPUESTAS para los docentes
#doc = SimpleDocTemplate('INFORME DOCENTES.pdf', pagesize=A4, leftMargin=0*mm, rightMargin=0*mm,
#            topMargin=5*mm,bottomMargin=5*mm)
#story = []
#styles = getSampleStyleSheet()
#styles.add(ParagraphStyle(name='Center', alignment=TA_CENTER))
#canvas.setFont("Helvetica", 13)
#canvas.drawString(87 * mm, 174 * mm, "GRAFICO ESTADÍSTICO DE PRUEBA")
#logo = "logoinf.png"
#image = Image(logo, 100*mm, 25*mm)
#image.hAlign = 'CENTER'
#story.append(image)

#logo1 = "bordever.png"
#image = Image(logo1, 20*mm, 260*mm)
#image.hAlign = 'LEFT'
#story.append(image)
#story.append(Spacer(20, 10))
#story.append(Paragraph('INFORME DE RESULTADOS PARA DOCENTES', styles['Center']))

#Grafico estadístico de aciertos de Matemáticas y Razonamiento Cuantitativo
#story.append(Spacer(20, 15))
#story.append(Paragraph('REPORTE DE MATEMÁTICAS (número de respuestas correctas para cada pregunta):'))
#story.append(Spacer(20, 20))
#dat = Drawing(400, 200)

#doc.build(story)
#os.system('INFORME DOCENTES.pdf')
prompuntaje = []
for est in range(1, ne2):
    prompuntaje.append(punttotalest[est])

promediopuntajes = sum(prompuntaje)/ne2
#print(promediopuntajes)

promediospuntajes = []

prompuntajelect = []
for estlect in range(1, ne2):
    prompuntajelect.append(puntlectcritest[estlect])
promediospuntajes.append(round(sum(prompuntajelect)/ne2, 1))

prompuntajemat = []
for estmat in range(1, ne2):
    prompuntajemat.append(puntmatemest[estmat])
promediospuntajes.append(round(sum(prompuntajemat)/ne2, 1))

prompuntajeraz = []
for estraz in range(1, ne2):
    prompuntajeraz.append(round(puntrazcuantest[estraz]*100/prcrazoncuant))
promediospuntajes.append(round(sum(prompuntajeraz)/ne2, 1))

prompuntajecompmat = []
for estcompmat in range(1, ne2):
    prompuntajecompmat.append(round(puntsolomate[estcompmat]*100/prcmat))
promediospuntajes.append(round(sum(prompuntajecompmat)/ne2, 1))

prompuntajesoc = []
for estsoc in range(1, ne2):
    prompuntajesoc.append(puntsociest[estsoc])
promediospuntajes.append(round(sum(prompuntajesoc)/ne2, 1))

prompuntajeciu = []
for estciu in range(1, ne2):
    prompuntajeciu.append(round(puntciudest[estciu]*100/prcciudad))
promediospuntajes.append(round(sum(prompuntajeciu)/ne2, 1 ))

prompuntajecompsoc = []
for estcompsoc in range(1, ne2):
    prompuntajecompsoc.append(round(puntsolosoci[estcompsoc]*100/prcsoci))
promediospuntajes.append(round(sum(prompuntajecompsoc)/ne2, 1))

prompuntajenat = []
for estnat in range(1, ne2):
    prompuntajenat.append(puntnatuest[estnat])
promediospuntajes.append(round(sum(prompuntajenat)/ne2, 1))

prompuntajeing = []
for esting in range(1, ne2):
    prompuntajeing.append(puntinglest[esting])
promediospuntajes.append(round(sum(prompuntajeing)/ne2, 1))

print(promediospuntajes)

def imprimePDF1(canvas):
    canvas = canvas.Canvas("INFORME DOCENTES "+listaestudiantes[1][6]+".pdf", pagesize=portrait(A4))
    canvas.setFont("Helvetica", 11)
    canvas.drawImage("bordever.png", 0, 0, 25*mm, 297*mm)
    canvas.drawImage("logoinf.png", 50*mm, 262*mm, 110*mm, 25*mm)#posición x entre (148 y 245.5)
    canvas.drawCentredString(107 * mm, 250 * mm, "Informe General a Colegios")
    canvas.drawCentredString(107 * mm, 243 * mm, listaestudiantes[1][6])
    canvas.setFont("Helvetica-Bold", 11)
    canvas.drawCentredString(107 * mm, 236 * mm, "INFORME DE SIMULACRO BÁSICO APLICADO EL "+listaestudiantes[1][9])
    canvas.setFont("Helvetica", 11)
    canvas.drawString(35 * mm, 222 * mm, "Consideraciones generales:")
    canvas.setFont("Helvetica", 10)
    canvas.drawString(30 * mm, 216 * mm, "1. El presente informe no puede ser analizado como un diagnóstico de la totalidad de la población")
    canvas.drawString(34 * mm, 210 * mm, "de su institución, pero si debe ser entendida como una muestra significativa ("+str(ne2)+" estudiantes).")
    canvas.drawString(30 * mm, 204 * mm, "2. En el primer simulacro del año suelen obtener resultados regularmente bajos debido a las ")
    canvas.drawString(34 * mm, 198 * mm, "siguientes razones:")
    text0 = canvas.beginText(34 * mm, 192 * mm)
    text0.setFont("Helvetica", 9)
    text0.textLines("-Una parte de los estudiantes nunca o muy pocas veces habían presentado una prueba de esta extensión.\n-Muchos estudiantes aún no conseguían un ritmo de estudio, atención y concentración, debido sobre todo a que \n  aún no cuentan con las estrategias necesarias para incrementar niveles de rendimiento en este tipo de actividad.\n-El simulacro básico evalúa conceptos y competencias de grado noveno en general, en tanto la presente\n generación tuvo la mitad de grado noveno o casi todo virtual (año 2021).\n-Las pruebas elaboradas por SIPE tienen niveles de exigencia mayor al promedio, con el fin de hacer más leve \n  la experiencia de la prueba real.")
    canvas.drawText(text0)
    canvas.setFont("Helvetica-Bold", 11)
    canvas.drawCentredString(107 * mm, 160 * mm, "Resultados Generales")
    text0 = canvas.beginText(30 * mm, 153 * mm)
    text0.setFont("Helvetica", 11)
    text0.textLines("Inicialmente es importante señalar el comparativo de puntaje global entre su institución educativa\n ("+str(round(promediopuntajes, 1))+") y el promedio de otras instituciones educativas distritales de Bogotá en las que se \n desarrolló las misma prueba (197,3). Este indicador debe entenderse bajo las condiciones, en \n ocasiones extremas, de heterogeneidad de los procesos académicos de los estudiantes en los \n colegios distritales. Así mismo, la siguiente tabla dará información importante de los comparativos.")
    canvas.drawText(text0)
    
    canvas.save()



imprimePDF1(canvas)


