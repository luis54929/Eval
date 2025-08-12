# Evaluación Integral de Excel Médico - Módulos 1-4
**Estudiante:** Jerónimo | **Duración:** 60 minutos | **Puntuación Total:** 100 puntos

---

## **📋 CONTEXTO DE LA EVALUACIÓN**

Jerónimo, has completado exitosamente los ejercicios fundamentales de Excel médico. Esta evaluación pondrá a prueba tu dominio de:
- **Módulo 1:** Navegación e interfaz
- **Módulo 2:** Manejo de datos médicos
- **Módulo 3:** Fórmulas para cálculos médicos (VLOOKUP, estadísticas, YEARFRAC)
- **Módulo 4:** Formato condicional y gráficos médicos

**Archivo de entrega:** "Evaluacion_Integral_Jeronimo.xlsx"

---

## **🏥 ESCENARIO MÉDICO**

Eres un estudiante de medicina practicando en una clínica rural. El médico titular te ha pedido crear un sistema completo para monitorear 12 nuevos pacientes con diferentes patologías. Debes demostrar todas las habilidades aprendidas.

---

## **📝 TAREAS A REALIZAR**

### **TAREA 1: Configuración y datos básicos (15 minutos - 20 puntos)**

**1.1 Estructura inicial:**
- Crea un libro con 4 hojas: "Pacientes_Nuevos", "Signos_Vitales_Rural", "Medicamentos_Rural", "Dashboard_Clínica"
- Formatea todos los encabezados con: fondo azul marino, texto blanco, centrado, negrita

**1.2 Ingresa estos pacientes en "Pacientes_Nuevos":**
```
ID | Nombre_Completo | Edad | Género | Fecha_Nacimiento | Diagnóstico | Teléfono
R001 | Sofia Ramírez Castro | 28 | F | 15/05/1995 | Diabetes_tipo_1 | +57 320 111 2233
R002 | Carlos Vega Moreno | 52 | M | 22/03/1971 | Hipertensión_arterial | +57 321 222 3344
R003 | Ana Lucia Torres | 19 | F | 10/08/2004 | Anemia_ferropénica | +57 322 333 4455
R004 | Miguel Santos | 45 | M | 05/12/1978 | Gastritis_crónica | +57 323 444 5566
R005 | Patricia Jiménez | 67 | F | 18/09/1956 | Artritis_reumatoide | +57 324 555 6677
R006 | Roberto Herrera | 33 | M | 25/01/1990 | Asma_bronquial | +57 325 666 7788
R007 | Carmen Delgado | 41 | F | 14/07/1982 | Migraña_crónica | +57 326 777 8899
R008 | Luis Mendoza | 29 | M | 30/11/1994 | Depresión_moderada | +57 327 888 9900
R009 | Mariana Flores | 35 | F | 08/02/1988 | Hipotiroidismo | +57 328 999 0011
R010 | José Ramos | 58 | M | 12/06/1965 | Obesidad_mórbida | +57 329 000 1122
R011 | Elena Vargas | 23 | F | 27/04/2000 | Rinitis_alérgica | +57 330 111 2233
R012 | Fernando Cruz | 48 | M | 16/10/1975 | Lumbalgia_crónica | +57 331 222 3344
```

### **TAREA 2: Cálculos médicos avanzados (20 minutos - 30 puntos)**

**2.1 En "Signos_Vitales_Rural" crea y completa:**
```
ID | Presión_Sistólica | Presión_Diastólica | Frecuencia_Cardíaca | Temperatura | Peso_kg | Altura_cm
R001 | 118 | 78 | 88 | 36.8 | 62.3 | 165
R002 | 158 | 95 | 82 | 37.2 | 85.7 | 172
R003 | 105 | 70 | 95 | 36.5 | 48.9 | 158
R004 | 135 | 88 | 76 | 36.9 | 78.4 | 168
R005 | 142 | 90 | 68 | 36.7 | 71.2 | 160
R006 | 128 | 82 | 98 | 36.6 | 69.8 | 175
R007 | 125 | 80 | 74 | 37.1 | 58.4 | 162
R008 | 122 | 79 | 85 | 36.8 | 66.7 | 170
R009 | 130 | 85 | 72 | 36.9 | 73.5 | 163
R010 | 165 | 105 | 92 | 37.0 | 105.8 | 168
R011 | 115 | 75 | 78 | 36.7 | 55.2 | 161
R012 | 145 | 92 | 80 | 37.3 | 82.1 | 174
```

**2.2 Agrega estas columnas calculadas:**
- **IMC:** Usar fórmula =ROUND((F2/((G2/100)^2)),1)
- **Clasificación_IMC:** Usar IF anidados (Normal, Sobrepeso, Obesidad, etc.)
- **Edad_Exacta:** Usar YEARFRAC con base 1 y redondear a 2 decimales
- **Grupo_Etario:** Clasificar en Joven(<30), Adulto(30-59), Mayor(≥60)

**2.3 En "Medicamentos_Rural":**
```
ID | Medicamento | Dosis_mg | Peso_Paciente | Dosis_Calculada_mg_kg
R001 | Insulina | 24 | =VLOOKUP(A2,Signos_Vitales_Rural.A:G,6,FALSE) | =B2/C2
R002 | Enalapril | 10 | =VLOOKUP(A3,Signos_Vitales_Rural.A:G,6,FALSE) | =B3/C3
R003 | Sulfato_Ferroso | 200 | =VLOOKUP(A4,Signos_Vitales_Rural.A:G,6,FALSE) | =B4/C4
R010 | Metformina | 850 | =VLOOKUP(A5,Signos_Vitales_Rural.A:G,6,FALSE) | =B5/C5
```

### **TAREA 3: Análisis estadístico médico (10 minutos - 20 puntos)**

**3.1 En área libre de "Signos_Vitales_Rural", crear tabla estadística:**
```
Parámetro | Promedio | Mediana | Desv_Estándar | Min | Max | Pacientes_Anormales
Presión_Sistólica | =AVERAGE(B:B) | =MEDIAN(B:B) | =STDEV.S(B:B) | =MIN(B:B) | =MAX(B:B) | =COUNTIF(B:B,">140")
IMC | =AVERAGE(H:H) | =MEDIAN(H:H) | =STDEV.S(H:H) | =MIN(H:H) | =MAX(H:H) | =COUNTIF(H:H,">=30")
Edad | =AVERAGE(J:J) | =MEDIAN(J:J) | =STDEV.S(J:J) | =MIN(J:J) | =MAX(J:J) | =COUNTIF(J:J,">=60")
```

**3.2 Calcular correlación:**
- **Correlación IMC-Presión:** =CORREL(H:H,B:B)
- **Interpretación:** =IF(ABS(correlación)>0.7,"Fuerte",IF(ABS(correlación)>0.3,"Moderada","Débil"))

### **TAREA 4: Formato condicional médico (10 minutos - 15 puntos)**

**4.1 Aplicar a Presión Sistólica (columna B):**
- **≥160:** Fondo rojo, texto blanco (Crisis hipertensiva)
- **140-159:** Fondo naranja (Hipertensión moderada)
- **<100:** Fondo azul claro (Hipotensión)

**4.2 Aplicar a IMC (columna H):**
- **≥30:** Fondo rojo (Obesidad)
- **25-29.9:** Fondo naranja (Sobrepeso)
- **<18.5:** Fondo azul claro (Bajo peso)

**4.3 Aplicar a Temperatura (columna E):**
- **>37.5:** Fondo amarillo (Fiebre)
- **<36:** Fondo azul claro (Hipotermia)

### **TAREA 5: Dashboard médico visual (5 minutos - 15 puntos)**

**5.1 En "Dashboard_Clínica" crear:**

**Gráfico 1 - Distribución por diagnóstico:**
- Contar pacientes por tipo de diagnóstico
- Crear gráfico circular
- Título: "Prevalencia de Patologías - Clínica Rural"

**Gráfico 2 - IMC por grupo etario:**
- Crear gráfico de barras agrupadas
- X: Grupos etarios (Joven, Adulto, Mayor)
- Y: Promedio de IMC por grupo

**KPIs médicos:**
```
Total Pacientes: =COUNTA(Pacientes_Nuevos.A:A)-1
Edad Promedio: =ROUND(AVERAGE(Signos_Vitales_Rural.J:J),1)&" años"
% Hipertensión: =ROUND(COUNTIF(Signos_Vitales_Rural.B:B,">140")/12*100,1)&"%"
% Obesidad: =ROUND(COUNTIF(Signos_Vitales_Rural.H:H,">=30")/12*100,1)&"%"
```

---

## **📊 CRITERIOS DE EVALUACIÓN**

| **Aspecto** | **Puntos** | **Criterios de éxito** |
|-------------|------------|-------------------------|
| **Estructura y navegación** | 20 pts | Hojas correctas, formato profesional, datos completos |
| **Fórmulas médicas** | 30 pts | VLOOKUP, YEARFRAC, IF anidados, cálculos precisos |
| **Análisis estadístico** | 20 pts | AVERAGE, MEDIAN, STDEV, CORREL correctos |
| **Formato condicional** | 15 pts | Reglas médicas apropiadas, colores estándar |
| **Dashboard visual** | 15 pts | Gráficos informativos, KPIs relevantes |

---

## **⏰ GESTIÓN DEL TIEMPO**

- **Minutos 0-15:** Tarea 1 (Estructura y datos)
- **Minutos 15-35:** Tarea 2 (Cálculos médicos)
- **Minutos 35-45:** Tarea 3 (Estadísticas)
- **Minutos 45-55:** Tarea 4 (Formato condicional)
- **Minutos 55-60:** Tarea 5 (Dashboard) + Revisión final

---

## **💡 CONSEJOS PARA JERÓNIMO**

1. **Guarda frecuentemente** (Ctrl+S cada 5 minutos)
2. **Verifica fórmulas** copiando y pegando correctamente
3. **Usa referencias absolutas** cuando sea necesario ($B$2)
4. **Mantén consistencia** en formatos médicos
5. **Revisa rangos** en todas las fórmulas estadísticas

---

## **🎯 RESULTADO ESPERADO**

Al completar esta evaluación, Jerónimo habrá demostrado:
- ✅ Dominio de navegación y estructura en Excel
- ✅ Capacidad de realizar cálculos médicos complejos
- ✅ Habilidades de análisis estadístico
- ✅ Aplicación correcta de formato condicional médico
- ✅ Creación de dashboards médicos profesionales

**¡Tiempo restante para demostrar todo tu conocimiento, Jerónimo! Este es tu momento de brillar como futuro médico con dominio tecnológico.** 🩺💻📊

**ARCHIVO FINAL:** "Evaluacion_Integral_Jeronimo.xlsx"
