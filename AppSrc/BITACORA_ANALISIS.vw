//*****************************************************************************
// BITACORA_ANALISIS.vw
// Comportamiento de la carga de trabajo: ¨cu ndo hay m s y menos trabajo?
//
//   Encabezado : rango de fechas, indicadores y conclusiones autom ticas
//   Pesta¤a 1  : horas por d¡a del mes (1..31), 1¦ vs 2¦ quincena, semanas
//                dentro de cada quincena y d¡a de la semana por quincena
//   Pesta¤a 2  : mes a mes y clientes que cargan el fin de quincena
//   Pesta¤a 3  : d¡as m s flojos, d¡as pico y d¡as h biles sin registro
//
// Horas = DIA.TOTAL_HHMM + DIA.TOTAL_HHGG de los d¡as registrados.
// Los promedios son por d¡a registrado (un d¡a sin registro no cuenta).
//*****************************************************************************

Use Windows.pkg
Use DFClient.pkg
Use DFEntry.pkg
Use dfTabDlg.pkg
Use cCJGrid.pkg
Use cCJGridColumn.pkg
Use MonthCalendarPrompt.dg
Use DIA.dd

Define C_ANA_TARIFA_MM  for 75
Define C_ANA_TARIFA_GG  for 50
Define C_ANA_META_MES   for 10000   // 2 per¡odos de 5,000 Q
Define C_ANA_BARRA      for 60      // largo m ximo de la barra

Define C_ANA_FONDO      for 16772313
Define C_ANA_FILA_ALT   for 16578290
Define C_ANA_FILA_SEL   for 16245964
Define C_ANA_ALTO       for 13434828   // verde suave  (m s trabajo)
Define C_ANA_BAJO       for 13421823   // rojo suave   (menos trabajo)
Define C_ANA_TXT_VERDE  for 3962880
Define C_ANA_TXT_ROJO   for 190
Define C_ANA_TXT_NARAN  for 28360
Define C_ANA_AZUL_TXT   for 7949855
Define C_ANA_AQUA       for 16776960
Define C_ANA_NARANJA    for 4227327
Define C_ANA_VERDE      for 8454016
Define C_ANA_SALMON     for 8421631

//-----------------------------------------------------------------------------
// Clases (prefijo "Ana" para no chocar con otras vistas)
//-----------------------------------------------------------------------------
Class cAnaKpi is a Form
    Procedure Construct_Object
        Forward Send Construct_Object
        Set Size to 13 64
        Set Label_Col_Offset to 0
        Set Label_Justification_Mode to JMode_Top
        Set Focus_Mode to NonFocusable
        Set Form_Justification_Mode to Form_DisplayRight
        Set Color to clWhite
    End_Procedure

    Procedure Mostrar Number nValor Integer iDecimales
        Set Numeric_Mask item 0 to 8 iDecimales ',*'
        Set Value item 0 to nValor
    End_Procedure
End_Class

Class cAnaGrid is a cCJGrid
    Procedure Construct_Object
        Forward Send Construct_Object
        Set pbReadOnly to True
        Set pbUseAlternateRowBackgroundColor to True
        Set piAlternateRowBackgroundColor to C_ANA_FILA_ALT
        Set piHighlightBackColor to C_ANA_FILA_SEL
        Set piHighlightForeColor to clBlack
    End_Procedure

    Procedure OnCreate
        Forward Send OnCreate
        Send CargarDatos
    End_Procedure

    Procedure CargarDatos
    End_Procedure

    Procedure RefrescarSiVisible
        Boolean bCreado
        Get IsComObjectCreated to bCreado
        If (bCreado) Send CargarDatos
    End_Procedure
End_Class

Class cAnaColNum is a cCJGridColumn
    Procedure Construct_Object
        Forward Send Construct_Object
        Set piWidth to 70
        Set peDataType to Mask_Numeric_Window
        Set psMask to "#,###,##0.00"
    End_Procedure
End_Class

// Promedio con "mapa de calor": verde si est  10% sobre el promedio general,
// rojo si est  10% bajo el promedio general
Class cAnaColCalor is a cAnaColNum
    Procedure OnSetDisplayMetrics Handle hoGridItemMetrics Integer iRow String ByRef sValue
        Number nValor nRef
        Forward Send OnSetDisplayMetrics hoGridItemMetrics iRow (&sValue)
        Get pnPromGeneral to nRef
        Move (Trim(Replaces(",", sValue, ""))) to sValue
        If (sValue = "") Procedure_Return
        Move sValue to nValor
        If (nRef <= 0) Procedure_Return
        If (nValor >= (nRef * 1.1)) Set ComBackColor of hoGridItemMetrics to C_ANA_ALTO
        If (nValor <= (nRef * 0.9)) Set ComBackColor of hoGridItemMetrics to C_ANA_BAJO
    End_Procedure
End_Class

// Porcentaje con signo: rojo si negativo, verde si positivo
Class cAnaColPct is a cCJGridColumn
    Procedure Construct_Object
        Forward Send Construct_Object
        Set piWidth to 75
        Set peDataType to Mask_Numeric_Window
        Set psMask to "#,##0.0"
    End_Procedure

    Procedure OnSetDisplayMetrics Handle hoGridItemMetrics Integer iRow String ByRef sValue
        Forward Send OnSetDisplayMetrics hoGridItemMetrics iRow (&sValue)
        If (Left(Trim(sValue), 1) = "-") Set ComForeColor of hoGridItemMetrics to C_ANA_TXT_ROJO
        Else Set ComForeColor of hoGridItemMetrics to C_ANA_TXT_VERDE
    End_Procedure
End_Class


//=============================================================================
Deferred_View Activate_BITACORA_ANALISIS for ;
Object BITACORA_ANALISIS is a dbView

    Register_Procedure Analizar

    Property String psDesde       ""      // 'yyyymmdd' con comillas
    Property String psHasta       ""
    Property Number pnPromGeneral 0       // referencia del mapa de calor

    Set Size to 330 795
    Set Location to 2 2
    Set Label to "Bit cora - Comportamiento de la carga de trabajo"
    Set Color to C_ANA_FONDO

    Object oDIA_DD is a DIA_DataDictionary
    End_Object
    Set Main_DD to oDIA_DD
    Set Server  to oDIA_DD

    //-------------------------------------------------------------------------
    // Apoyo
    //-------------------------------------------------------------------------
    Function fYMD Date dFecha Returns String
        DateTime dtFecha
        Integer  iJuliano iYMD
        Move dFecha to iJuliano
        If (iJuliano = 0) Function_Return ""
        Move dFecha to dtFecha
        Move ((DateGetYear(dtFecha) * 10000) + (DateGetMonth(dtFecha) * 100) + DateGetDay(dtFecha)) to iYMD
        Function_Return ("'" + String(iYMD) + "'")
    End_Function

    Function fSQLMatriz String sQ Integer iCols Returns String[][]
        Handle     hdbc hstmt
        String[][] aRes
        String     sVal
        Integer    iFila iCol
        SQLFileConnect DIA to hdbc
        SQLOpen hdbc to hstmt
        SQLExecDirect hstmt sQ
        Move 0 to iFila
        Repeat
            SQLFetch hstmt
            If (SQLResult) Begin
                For iCol from 1 to iCols
                    Get SQLColumnValue of hstmt iCol to sVal
                    Move (Trim(sVal)) to aRes[iFila][iCol - 1]
                Loop
                Increment iFila
            End
        Until (not(SQLResult))
        SQLClose hstmt
        SQLDisconnect hdbc
        Function_Return aRes
    End_Function

    // Base de todos los an lisis: un rengl¢n por d¡a registrado
    //   FECHA, DM (d¡a del mes), DS (0=lunes..6=domingo), HRS, Q
    Function fSQLBase Returns String
        String sRes sIni sFin
        Get psDesde to sIni
        Get psHasta to sFin
        Move ";WITH B AS (SELECT D.FECHA, D.NOMBRE, DAY(D.FECHA) AS DM, " to sRes
        Append sRes "DATEDIFF(DAY, '19000101', D.FECHA) % 7 AS DS, "
        Append sRes "(D.TOTAL_HHMM + D.TOTAL_HHGG) AS HRS, "
        Append sRes "(D.TOTAL_HHMM * " C_ANA_TARIFA_MM " + D.TOTAL_HHGG * " C_ANA_TARIFA_GG ") AS Q "
        Append sRes "FROM DIA D WHERE D.FECHA > '17530101'"
        If (sIni <> "") Append sRes " AND D.FECHA >= " sIni
        If (sFin <> "") Append sRes " AND D.FECHA < DATEADD(DAY, 1, " sFin ")"
        Append sRes ") "
        Function_Return sRes
    End_Function

    Function fNombreDia Integer iDia Returns String
        If (iDia = 0) Function_Return "LUNES"
        If (iDia = 1) Function_Return "MARTES"
        If (iDia = 2) Function_Return "MIERCOLES"
        If (iDia = 3) Function_Return "JUEVES"
        If (iDia = 4) Function_Return "VIERNES"
        If (iDia = 5) Function_Return "SABADO"
        If (iDia = 6) Function_Return "DOMINGO"
        Function_Return ""
    End_Function

    Function fNombreMes Integer iMes Returns String
        String[] aMes
        Move "ENE" to aMes[1]
        Move "FEB" to aMes[2]
        Move "MAR" to aMes[3]
        Move "ABR" to aMes[4]
        Move "MAY" to aMes[5]
        Move "JUN" to aMes[6]
        Move "JUL" to aMes[7]
        Move "AGO" to aMes[8]
        Move "SEP" to aMes[9]
        Move "OCT" to aMes[10]
        Move "NOV" to aMes[11]
        Move "DIC" to aMes[12]
        If ((iMes < 1) or (iMes > 12)) Function_Return ""
        Function_Return aMes[iMes]
    End_Function

    // Variaci¢n porcentual de b respecto a a
    Function fVariacion Number nA Number nB Returns Number
        If (nA = 0) Function_Return 0
        Function_Return (((nB - nA) / nA) * 100)
    End_Function

    // Frase "X% m s" / "X% menos"
    Function fFrasePct Number nPct Returns String
        Integer iPct
        If (nPct < 0) Begin
            Move (0 - nPct) to iPct
            Function_Return (String(iPct) + "% menos")
        End
        Move nPct to iPct
        Function_Return (String(iPct) + "% m s")
    End_Function

    //-------------------------------------------------------------------------
    // Al abrir: £ltimos 6 meses
    //-------------------------------------------------------------------------
    Procedure Activate
        Date dHoy
        Sysdate dHoy
        Send PonerFechas of oTop (dHoy - 182) dHoy
        Send Analizar
        Forward Send Activate
    End_Procedure


    //=========================================================================
    // ENCABEZADO: rango, indicadores y conclusiones
    //=========================================================================
    Object oTop is a dbContainer3d
        Set Size to 62 787
        Set Location to 2 4
        Set Color to clWhite

        Object oDesde is a Form
            Set Size to 13 55
            Set Location to 5 32
            Set Label to "Desde:"
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
            Set Prompt_Button_Mode to True
            Set Prompt_Object to oMonthCalendarPrompt
        End_Object

        Object oHasta is a Form
            Set Size to 13 55
            Set Location to 5 118
            Set Label to "Hasta:"
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
            Set Prompt_Button_Mode to True
            Set Prompt_Object to oMonthCalendarPrompt
        End_Object

        Object oBtn3m is a Button
            Set Size to 14 42
            Set Location to 4 182
            Set Label to "3 meses"
            Procedure OnClick
                Date dHoy
                Sysdate dHoy
                Send PonerFechas (dHoy - 91) dHoy
                Send Analizar
            End_Procedure
        End_Object

        Object oBtn6m is a Button
            Set Size to 14 42
            Set Location to 4 227
            Set Label to "6 meses"
            Procedure OnClick
                Date dHoy
                Sysdate dHoy
                Send PonerFechas (dHoy - 182) dHoy
                Send Analizar
            End_Procedure
        End_Object

        Object oBtnAnio is a Button
            Set Size to 14 42
            Set Location to 4 272
            Set Label to "Este a¤o"
            Procedure OnClick
                Date     dHoy
                DateTime dtHoy
                Sysdate dHoy
                Move dHoy to dtHoy
                Set Value of oDesde to ("01/01/" + String(DateGetYear(dtHoy)))
                Set Value of oHasta to dHoy
                Send Analizar
            End_Procedure
        End_Object

        Object oBtnTodo is a Button
            Set Size to 14 42
            Set Location to 4 317
            Set Label to "Todo"
            Procedure OnClick
                String[][] aRes
                Date dHoy
                Sysdate dHoy
                Get fSQLMatriz "SELECT CONVERT(VARCHAR(10), MIN(FECHA), 103) FROM DIA WHERE FECHA > '17530101'" 1 to aRes
                If (SizeOfArray(aRes) > 0) Set Value of oDesde to aRes[0][0]
                Set Value of oHasta to dHoy
                Send Analizar
            End_Procedure
        End_Object

        Object oBtnAnalizar is a Button
            Set Size to 14 60
            Set Location to 4 365
            Set Label to "Analizar"
            Set Default_State to True
            Procedure OnClick
                Send Analizar
            End_Procedure
        End_Object

        Object oLblNota is a TextBox
            Set Location to 7 432
            Set Label to "Horas = HH MM + HH GG.  Promedios por d¡a registrado."
            Set TextColor to clGray
        End_Object

        Object oKpiProm is a cAnaKpi
            Set Location to 34 4
            Set Label to "Prom. hrs / d¡a"
        End_Object
        Object oKpiQ1 is a cAnaKpi
            Set Location to 34 74
            Set Label to "Prom. 1¦ quinc."
            Set Color to C_ANA_AQUA
        End_Object
        Object oKpiQ2 is a cAnaKpi
            Set Location to 34 144
            Set Label to "Prom. 2¦ quinc."
            Set Color to C_ANA_NARANJA
        End_Object
        Object oKpiDif is a cAnaKpi
            Set Location to 34 214
            Set Label to "2¦ vs 1¦ (%)"
        End_Object
        Object oKpiFlojo is a cAnaKpi
            Set Location to 34 284
            Set Label to "D¡a m s flojo"
            Set Color to C_ANA_SALMON
        End_Object
        Object oKpiPico is a cAnaKpi
            Set Location to 34 354
            Set Label to "D¡a m s cargado"
            Set Color to C_ANA_VERDE
        End_Object

        Object oConc0 is a TextBox
            Set Location to 22 432
            Set Label to "Conclusiones del rango:"
            Set FontWeight to fw_Bold
            Set TextColor to C_ANA_AZUL_TXT
        End_Object
        Object oConc1 is a TextBox
            Set Auto_Size_State to False
            Set Size to 9 352
            Set Location to 31 432
            Set Label to ""
        End_Object
        Object oConc2 is a TextBox
            Set Auto_Size_State to False
            Set Size to 9 352
            Set Location to 40 432
            Set Label to ""
        End_Object
        Object oConc3 is a TextBox
            Set Auto_Size_State to False
            Set Size to 9 352
            Set Location to 49 432
            Set Label to ""
        End_Object

        Procedure PonerFechas Date dIni Date dFin
            Set Value of oDesde to dIni
            Set Value of oHasta to dFin
        End_Procedure

        Procedure LeerFechas
            Date   dIni dFin
            String sIni sFin
            Get Value of oDesde to dIni
            Get Value of oHasta to dFin
            Get fYMD dIni to sIni
            Get fYMD dFin to sFin
            Set psDesde to sIni
            Set psHasta to sFin
        End_Procedure

        // Indicadores + conclusiones en texto
        Procedure CargarResumen
            String[][] aSeg aDM
            String     sQ sBase sTxt
            Integer    i iMax iSeg iDias iDM iFlojo iPico
            Integer    iF1 iF2 iF3 iP1 iP2 iP3
            Number     nHrs nTotHrs nProm
            Number     nH1 nD1 nH2 nD2 nH3 nD3 nH4 nD4
            Number     nQ1 nQ2 nS1 nS2 nS3 nS4 nVal
            Number     nMin1 nMin2 nMin3 nMax1 nMax2 nMax3

            Get fSQLBase to sBase

            // Por tramo: 1 = d¡as 1-7, 2 = 8-15, 3 = 16-22, 4 = 23-fin
            Move (sBase + "SELECT CASE WHEN DM <= 7 THEN 1 WHEN DM <= 15 THEN 2 WHEN DM <= 22 THEN 3 ELSE 4 END, COUNT(*), SUM(HRS) FROM B ") to sQ
            Append sQ "GROUP BY CASE WHEN DM <= 7 THEN 1 WHEN DM <= 15 THEN 2 WHEN DM <= 22 THEN 3 ELSE 4 END"
            Get fSQLMatriz sQ 3 to aSeg

            Move 0 to nH1
            Move 0 to nD1
            Move 0 to nH2
            Move 0 to nD2
            Move 0 to nH3
            Move 0 to nD3
            Move 0 to nH4
            Move 0 to nD4
            Move (SizeOfArray(aSeg) - 1) to iMax
            For i from 0 to iMax
                Move aSeg[i][0] to iSeg
                Move aSeg[i][1] to iDias
                Move aSeg[i][2] to nHrs
                If (iSeg = 1) Begin
                    Move nHrs to nH1
                    Move iDias to nD1
                End
                If (iSeg = 2) Begin
                    Move nHrs to nH2
                    Move iDias to nD2
                End
                If (iSeg = 3) Begin
                    Move nHrs to nH3
                    Move iDias to nD3
                End
                If (iSeg = 4) Begin
                    Move nHrs to nH4
                    Move iDias to nD4
                End
            Loop

            Move (nH1 + nH2 + nH3 + nH4) to nTotHrs
            Move 0 to nProm
            If ((nD1 + nD2 + nD3 + nD4) > 0) Move (nTotHrs / (nD1 + nD2 + nD3 + nD4)) to nProm
            Set pnPromGeneral to nProm

            Move 0 to nQ1
            Move 0 to nQ2
            If ((nD1 + nD2) > 0) Move ((nH1 + nH2) / (nD1 + nD2)) to nQ1
            If ((nD3 + nD4) > 0) Move ((nH3 + nH4) / (nD3 + nD4)) to nQ2
            Move 0 to nS1
            Move 0 to nS2
            Move 0 to nS3
            Move 0 to nS4
            If (nD1 > 0) Move (nH1 / nD1) to nS1
            If (nD2 > 0) Move (nH2 / nD2) to nS2
            If (nD3 > 0) Move (nH3 / nD3) to nS3
            If (nD4 > 0) Move (nH4 / nD4) to nS4

            // D¡as del mes m s flojos y m s cargados (por promedio)
            Move (sBase + "SELECT DM, AVG(HRS) FROM B GROUP BY DM ORDER BY DM") to sQ
            Get fSQLMatriz sQ 2 to aDM
            Move 0 to iF1
            Move 0 to iF2
            Move 0 to iF3
            Move 0 to iP1
            Move 0 to iP2
            Move 0 to iP3
            Move 9999 to nMin1
            Move 9999 to nMin2
            Move 9999 to nMin3
            Move -1 to nMax1
            Move -1 to nMax2
            Move -1 to nMax3
            Move (SizeOfArray(aDM) - 1) to iMax
            For i from 0 to iMax
                Move aDM[i][0] to iDM
                Move aDM[i][1] to nVal
                // 3 menores
                If (nVal < nMin1) Begin
                    Move nMin2 to nMin3
                    Move iF2 to iF3
                    Move nMin1 to nMin2
                    Move iF1 to iF2
                    Move nVal to nMin1
                    Move iDM to iF1
                End
                Else If (nVal < nMin2) Begin
                    Move nMin2 to nMin3
                    Move iF2 to iF3
                    Move nVal to nMin2
                    Move iDM to iF2
                End
                Else If (nVal < nMin3) Begin
                    Move nVal to nMin3
                    Move iDM to iF3
                End
                // 3 mayores
                If (nVal > nMax1) Begin
                    Move nMax2 to nMax3
                    Move iP2 to iP3
                    Move nMax1 to nMax2
                    Move iP1 to iP2
                    Move nVal to nMax1
                    Move iDM to iP1
                End
                Else If (nVal > nMax2) Begin
                    Move nMax2 to nMax3
                    Move iP2 to iP3
                    Move nVal to nMax2
                    Move iDM to iP2
                End
                Else If (nVal > nMax3) Begin
                    Move nVal to nMax3
                    Move iDM to iP3
                End
            Loop

            Send Mostrar of oKpiProm  nProm 2
            Send Mostrar of oKpiQ1    nQ1   2
            Send Mostrar of oKpiQ2    nQ2   2
            Send Mostrar of oKpiDif   (fVariacion(Self, nQ1, nQ2)) 1
            Send Mostrar of oKpiFlojo iF1   0
            Send Mostrar of oKpiPico  iP1   0

            // Conclusiones
            If ((nD1 + nD2 + nD3 + nD4) = 0) Begin
                Set Label of oConc1 to "No hay d¡as registrados en el rango."
                Set Label of oConc2 to ""
                Set Label of oConc3 to ""
                Procedure_Return
            End

            Move ("La 2¦ quincena tiene " + fFrasePct(Self, fVariacion(Self, nQ1, nQ2)) + " horas por d¡a que la 1¦.") to sTxt
            Set Label of oConc1 to sTxt
            If (nQ2 > nQ1) Set TextColor of oConc1 to C_ANA_TXT_NARAN
            Else           Set TextColor of oConc1 to C_ANA_TXT_VERDE

            Move ("1¦ quinc.: d¡as 8-15 vs 1-7 = " + fFrasePct(Self, fVariacion(Self, nS1, nS2)) + ".   2¦ quinc.: d¡as 23-fin vs 16-22 = " + fFrasePct(Self, fVariacion(Self, nS3, nS4)) + ".") to sTxt
            Set Label of oConc2 to sTxt

            Move ("D¡as del mes m s flojos: " + String(iF1)) to sTxt
            If (iF2 > 0) Append sTxt ", " iF2
            If (iF3 > 0) Append sTxt ", " iF3
            Append sTxt ".   M s cargados: " iP1
            If (iP2 > 0) Append sTxt ", " iP2
            If (iP3 > 0) Append sTxt ", " iP3
            Append sTxt "."
            Set Label of oConc3 to sTxt
        End_Procedure
    End_Object


    //=========================================================================
    Object oTabs is a dbTabDialog
        Set Size to 260 787
        Set Location to 66 4

        //=====================================================================
        // PESTA¥A 1: DÖAS DEL MES Y QUINCENAS
        //=====================================================================
        Object oTabDias is a dbTabView
            Set Label to "D¡as del mes y quincenas"

            Object oLblDM is a TextBox
                Set Location to 2 4
                Set Label to "Horas por d¡a del mes (verde = sobre el promedio, rojo = bajo el promedio)"
                Set FontWeight to fw_Bold
            End_Object

            Object oGridDM is a cAnaGrid
                Set Size to 226 420
                Set Location to 12 4

                Object oColDMDia is a cCJGridColumn
                    Set piWidth to 40
                    Set psCaption to "D¡a"
                End_Object
                Object oColDMReg is a cCJGridColumn
                    Set piWidth to 55
                    Set psCaption to "Veces"
                End_Object
                Object oColDMHoras is a cAnaColNum
                    Set psCaption to "Horas total"
                End_Object
                Object oColDMProm is a cAnaColCalor
                    Set psCaption to "Promedio"
                End_Object
                Object oColDMMax is a cAnaColNum
                    Set piWidth to 55
                    Set psCaption to "M x."
                End_Object
                Object oColDMMin is a cAnaColNum
                    Set piWidth to 55
                    Set psCaption to "M¡n."
                End_Object
                Object oColDMBarra is a cCJGridColumn
                    Set piWidth to 450
                    Set psCaption to "Promedio de horas"
                    Procedure OnSetDisplayMetrics Handle hoGridItemMetrics Integer iRow String ByRef sValue
                        Forward Send OnSetDisplayMetrics hoGridItemMetrics iRow (&sValue)
                        Set ComForeColor of hoGridItemMetrics to C_ANA_AZUL_TXT
                    End_Procedure
                End_Object

                Procedure CargarDatos
                    tDataSourceRow[] aData
                    String[][] aRes
                    String     sQ sBase
                    Integer    i iMax iLargo cDia cReg cHoras cProm cMax cMin cBarra
                    Number     nProm nMaxProm

                    Get piColumnId of oColDMDia   to cDia
                    Get piColumnId of oColDMReg   to cReg
                    Get piColumnId of oColDMHoras to cHoras
                    Get piColumnId of oColDMProm  to cProm
                    Get piColumnId of oColDMMax   to cMax
                    Get piColumnId of oColDMMin   to cMin
                    Get piColumnId of oColDMBarra to cBarra

                    Get fSQLBase to sBase
                    Move (sBase + "SELECT DM, COUNT(*), SUM(HRS), AVG(HRS), MAX(HRS), MIN(HRS) FROM B GROUP BY DM ORDER BY DM") to sQ
                    Get fSQLMatriz sQ 6 to aRes

                    Move 0 to nMaxProm
                    Move (SizeOfArray(aRes) - 1) to iMax
                    For i from 0 to iMax
                        Move aRes[i][3] to nProm
                        If (nProm > nMaxProm) Move nProm to nMaxProm
                    Loop

                    For i from 0 to iMax
                        Move aRes[i][3] to nProm
                        Move 0 to iLargo
                        If (nMaxProm > 0) Move ((nProm / nMaxProm) * C_ANA_BARRA) to iLargo
                        Move aRes[i][0] to aData[i].sValue[cDia]
                        Move aRes[i][1] to aData[i].sValue[cReg]
                        Move aRes[i][2] to aData[i].sValue[cHoras]
                        Move nProm      to aData[i].sValue[cProm]
                        Move aRes[i][4] to aData[i].sValue[cMax]
                        Move aRes[i][5] to aData[i].sValue[cMin]
                        Move (Repeat("|", iLargo)) to aData[i].sValue[cBarra]
                    Loop
                    Send ReInitializeData aData False
                End_Procedure
            End_Object

            //--- 1¦ vs 2¦ quincena ---------------------------------------
            Object oLblQ is a TextBox
                Set Location to 2 430
                Set Label to "1¦ vs 2¦ quincena"
                Set FontWeight to fw_Bold
            End_Object

            Object oGridQ is a cAnaGrid
                Set Size to 42 345
                Set Location to 12 430

                Object oColQNom is a cCJGridColumn
                    Set piWidth to 150
                    Set psCaption to "Quincena"
                End_Object
                Object oColQDias is a cCJGridColumn
                    Set piWidth to 60
                    Set psCaption to "D¡as"
                End_Object
                Object oColQHoras is a cAnaColNum
                    Set piWidth to 80
                    Set psCaption to "Horas"
                End_Object
                Object oColQProm is a cAnaColCalor
                    Set piWidth to 80
                    Set psCaption to "Prom. / d¡a"
                End_Object
                Object oColQQ is a cAnaColNum
                    Set piWidth to 90
                    Set psCaption to "Q prom. / d¡a"
                End_Object
                Object oColQPct is a cAnaColNum
                    Set piWidth to 80
                    Set psCaption to "% de horas"
                End_Object

                Procedure CargarDatos
                    tDataSourceRow[] aData
                    String[][] aRes
                    String     sQ sBase
                    Integer    i iMax cNom cDias cHoras cProm cQ cPct
                    Number     nHoras nTot

                    Get piColumnId of oColQNom   to cNom
                    Get piColumnId of oColQDias  to cDias
                    Get piColumnId of oColQHoras to cHoras
                    Get piColumnId of oColQProm  to cProm
                    Get piColumnId of oColQQ     to cQ
                    Get piColumnId of oColQPct   to cPct

                    Get fSQLBase to sBase
                    Move (sBase + "SELECT CASE WHEN DM <= 15 THEN 1 ELSE 2 END, COUNT(*), SUM(HRS), AVG(HRS), AVG(Q) FROM B GROUP BY CASE WHEN DM <= 15 THEN 1 ELSE 2 END ORDER BY 1") to sQ
                    Get fSQLMatriz sQ 5 to aRes

                    Move 0 to nTot
                    Move (SizeOfArray(aRes) - 1) to iMax
                    For i from 0 to iMax
                        Move aRes[i][2] to nHoras
                        Add nHoras to nTot
                    Loop
                    For i from 0 to iMax
                        Move aRes[i][2] to nHoras
                        If (aRes[i][0] = "1") Move "1¦ quincena (1-15)"   to aData[i].sValue[cNom]
                        Else                  Move "2¦ quincena (16-fin)" to aData[i].sValue[cNom]
                        Move aRes[i][1] to aData[i].sValue[cDias]
                        Move nHoras     to aData[i].sValue[cHoras]
                        Move aRes[i][3] to aData[i].sValue[cProm]
                        Move aRes[i][4] to aData[i].sValue[cQ]
                        If (nTot > 0) Move ((nHoras / nTot) * 100) to aData[i].sValue[cPct]
                        Else          Move 0 to aData[i].sValue[cPct]
                    Loop
                    Send ReInitializeData aData False
                End_Procedure
            End_Object

            //--- Semanas dentro de cada quincena -------------------------
            Object oLblSeg is a TextBox
                Set Location to 58 430
                Set Label to "Semanas dentro de cada quincena"
                Set FontWeight to fw_Bold
            End_Object

            Object oGridSeg is a cAnaGrid
                Set Size to 66 345
                Set Location to 68 430

                Object oColSNom is a cCJGridColumn
                    Set piWidth to 190
                    Set psCaption to "Tramo del mes"
                End_Object
                Object oColSDias is a cCJGridColumn
                    Set piWidth to 60
                    Set psCaption to "D¡as"
                End_Object
                Object oColSHoras is a cAnaColNum
                    Set piWidth to 80
                    Set psCaption to "Horas"
                End_Object
                Object oColSProm is a cAnaColCalor
                    Set piWidth to 80
                    Set psCaption to "Prom. / d¡a"
                End_Object
                Object oColSVar is a cAnaColPct
                    Set piWidth to 120
                    Set psCaption to "vs semana anterior %"
                End_Object

                Procedure CargarDatos
                    tDataSourceRow[] aData
                    String[][] aRes
                    String     sQ sBase
                    Integer    i iMax iSeg cNom cDias cHoras cProm cVar
                    Number     nProm nAnt

                    Get piColumnId of oColSNom   to cNom
                    Get piColumnId of oColSDias  to cDias
                    Get piColumnId of oColSHoras to cHoras
                    Get piColumnId of oColSProm  to cProm
                    Get piColumnId of oColSVar   to cVar

                    Get fSQLBase to sBase
                    Move (sBase + "SELECT CASE WHEN DM <= 7 THEN 1 WHEN DM <= 15 THEN 2 WHEN DM <= 22 THEN 3 ELSE 4 END AS T, COUNT(*), SUM(HRS), AVG(HRS) FROM B ") to sQ
                    Append sQ "GROUP BY CASE WHEN DM <= 7 THEN 1 WHEN DM <= 15 THEN 2 WHEN DM <= 22 THEN 3 ELSE 4 END ORDER BY 1"
                    Get fSQLMatriz sQ 4 to aRes

                    Move 0 to nAnt
                    Move (SizeOfArray(aRes) - 1) to iMax
                    For i from 0 to iMax
                        Move aRes[i][0] to iSeg
                        Move aRes[i][3] to nProm
                        If (iSeg = 1) Move "1¦ quinc. - 1¦ semana (1-7)"    to aData[i].sValue[cNom]
                        If (iSeg = 2) Move "1¦ quinc. - 2¦ semana (8-15)"   to aData[i].sValue[cNom]
                        If (iSeg = 3) Move "2¦ quinc. - 1¦ semana (16-22)"  to aData[i].sValue[cNom]
                        If (iSeg = 4) Move "2¦ quinc. - 2¦ semana (23-fin)" to aData[i].sValue[cNom]
                        Move aRes[i][1] to aData[i].sValue[cDias]
                        Move aRes[i][2] to aData[i].sValue[cHoras]
                        Move nProm      to aData[i].sValue[cProm]
                        If ((i > 0) and (nAnt > 0)) Move (fVariacion(Self, nAnt, nProm)) to aData[i].sValue[cVar]
                        Else                        Move "" to aData[i].sValue[cVar]
                        Move nProm to nAnt
                    Loop
                    Send ReInitializeData aData False
                End_Procedure
            End_Object

            //--- D¡a de la semana en cada quincena -----------------------
            Object oLblDSQ is a TextBox
                Set Location to 138 430
                Set Label to "D¡a de la semana en cada quincena (promedio de horas)"
                Set FontWeight to fw_Bold
            End_Object

            Object oGridDSQ is a cAnaGrid
                Set Size to 90 345
                Set Location to 148 430

                Object oColWDia is a cCJGridColumn
                    Set piWidth to 110
                    Set psCaption to "D¡a"
                End_Object
                Object oColWQ1 is a cAnaColCalor
                    Set piWidth to 95
                    Set psCaption to "1¦ quincena"
                End_Object
                Object oColWQ2 is a cAnaColCalor
                    Set piWidth to 95
                    Set psCaption to "2¦ quincena"
                End_Object
                Object oColWDif is a cAnaColPct
                    Set piWidth to 90
                    Set psCaption to "2¦ vs 1¦ %"
                End_Object
                Object oColWN is a cCJGridColumn
                    Set piWidth to 120
                    Set psCaption to "D¡as (1¦ / 2¦)"
                End_Object

                Procedure CargarDatos
                    tDataSourceRow[] aData
                    String[][] aRes
                    String     sQ sBase
                    Integer    i iMax cDia cQ1 cQ2 cDif cN
                    Number     nQ1 nQ2

                    Get piColumnId of oColWDia to cDia
                    Get piColumnId of oColWQ1  to cQ1
                    Get piColumnId of oColWQ2  to cQ2
                    Get piColumnId of oColWDif to cDif
                    Get piColumnId of oColWN   to cN

                    Get fSQLBase to sBase
                    Move (sBase + "SELECT DS, ISNULL(AVG(CASE WHEN DM <= 15 THEN HRS END), 0), ISNULL(AVG(CASE WHEN DM > 15 THEN HRS END), 0), ") to sQ
                    Append sQ "COUNT(CASE WHEN DM <= 15 THEN 1 END), COUNT(CASE WHEN DM > 15 THEN 1 END) FROM B GROUP BY DS ORDER BY DS"
                    Get fSQLMatriz sQ 5 to aRes

                    Move (SizeOfArray(aRes) - 1) to iMax
                    For i from 0 to iMax
                        Move aRes[i][1] to nQ1
                        Move aRes[i][2] to nQ2
                        Move (fNombreDia(Self, aRes[i][0])) to aData[i].sValue[cDia]
                        Move nQ1 to aData[i].sValue[cQ1]
                        Move nQ2 to aData[i].sValue[cQ2]
                        Move (fVariacion(Self, nQ1, nQ2)) to aData[i].sValue[cDif]
                        Move (aRes[i][3] + " / " + aRes[i][4]) to aData[i].sValue[cN]
                    Loop
                    Send ReInitializeData aData False
                End_Procedure
            End_Object
        End_Object


        //=====================================================================
        // PESTA¥A 2: MES A MES Y CLIENTES
        //=====================================================================
        Object oTabMes is a dbTabView
            Set Label to "Mes a mes y clientes"

            Object oLblMes is a TextBox
                Set Location to 2 4
                Set Label to "Mes a mes: ¨se repite el patr¢n de quincenas?"
                Set FontWeight to fw_Bold
            End_Object

            Object oGridMes is a cAnaGrid
                Set Size to 226 470
                Set Location to 12 4

                Object oColMMes is a cCJGridColumn
                    Set piWidth to 80
                    Set psCaption to "Mes"
                End_Object
                Object oColMDias is a cCJGridColumn
                    Set piWidth to 45
                    Set psCaption to "D¡as"
                End_Object
                Object oColMHoras is a cAnaColNum
                    Set psCaption to "Horas"
                End_Object
                Object oColMProm is a cAnaColCalor
                    Set psCaption to "Prom. / d¡a"
                End_Object
                Object oColMQ is a cAnaColNum
                    Set piWidth to 85
                    Set psCaption to "Valor Q"
                End_Object
                Object oColMP1 is a cAnaColCalor
                    Set piWidth to 75
                    Set psCaption to "Prom. 1¦ Q"
                End_Object
                Object oColMP2 is a cAnaColCalor
                    Set piWidth to 75
                    Set psCaption to "Prom. 2¦ Q"
                End_Object
                Object oColMDif is a cAnaColPct
                    Set piWidth to 80
                    Set psCaption to "2¦ vs 1¦ %"
                End_Object
                Object oColMMeta is a cAnaColNum
                    Set piWidth to 75
                    Set psCaption to "% meta mes"
                End_Object

                Procedure CargarDatos
                    tDataSourceRow[] aData
                    String[][] aRes
                    String     sQ sBase
                    Integer    i iMax iMes cMes cDias cHoras cProm cQ cP1 cP2 cDif cMeta
                    Number     nP1 nP2 nQ

                    Get piColumnId of oColMMes   to cMes
                    Get piColumnId of oColMDias  to cDias
                    Get piColumnId of oColMHoras to cHoras
                    Get piColumnId of oColMProm  to cProm
                    Get piColumnId of oColMQ     to cQ
                    Get piColumnId of oColMP1    to cP1
                    Get piColumnId of oColMP2    to cP2
                    Get piColumnId of oColMDif   to cDif
                    Get piColumnId of oColMMeta  to cMeta

                    Get fSQLBase to sBase
                    Move (sBase + "SELECT YEAR(FECHA), MONTH(FECHA), COUNT(*), SUM(HRS), AVG(HRS), SUM(Q), ") to sQ
                    Append sQ "ISNULL(AVG(CASE WHEN DM <= 15 THEN HRS END), 0), ISNULL(AVG(CASE WHEN DM > 15 THEN HRS END), 0) "
                    Append sQ "FROM B GROUP BY YEAR(FECHA), MONTH(FECHA) ORDER BY 1, 2"
                    Get fSQLMatriz sQ 8 to aRes

                    Move (SizeOfArray(aRes) - 1) to iMax
                    For i from 0 to iMax
                        Move aRes[i][1] to iMes
                        Move aRes[i][5] to nQ
                        Move aRes[i][6] to nP1
                        Move aRes[i][7] to nP2
                        Move (fNombreMes(Self, iMes) + " " + aRes[i][0]) to aData[i].sValue[cMes]
                        Move aRes[i][2] to aData[i].sValue[cDias]
                        Move aRes[i][3] to aData[i].sValue[cHoras]
                        Move aRes[i][4] to aData[i].sValue[cProm]
                        Move nQ         to aData[i].sValue[cQ]
                        Move nP1        to aData[i].sValue[cP1]
                        Move nP2        to aData[i].sValue[cP2]
                        Move (fVariacion(Self, nP1, nP2)) to aData[i].sValue[cDif]
                        Move ((nQ / C_ANA_META_MES) * 100) to aData[i].sValue[cMeta]
                    Loop
                    Send ReInitializeData aData False
                End_Procedure
            End_Object

            Object oLblCli is a TextBox
                Set Location to 2 480
                Set Label to "Clientes: ¨qui‚n carga el fin de quincena?"
                Set FontWeight to fw_Bold
            End_Object

            Object oGridCli is a cAnaGrid
                Set Size to 226 295
                Set Location to 12 480

                Object oColCCli is a cCJGridColumn
                    Set piWidth to 120
                    Set psCaption to "Cliente"
                End_Object
                Object oColCH1 is a cAnaColNum
                    Set piWidth to 80
                    Set psCaption to "Hrs 1¦ Q"
                End_Object
                Object oColCH2 is a cAnaColNum
                    Set piWidth to 80
                    Set psCaption to "Hrs 2¦ Q"
                End_Object
                Object oColCTot is a cAnaColNum
                    Set piWidth to 80
                    Set psCaption to "Total"
                End_Object
                Object oColCPct2 is a cAnaColNum
                    Set piWidth to 80
                    Set psCaption to "% en 2¦ Q"
                    Procedure OnSetDisplayMetrics Handle hoGridItemMetrics Integer iRow String ByRef sValue
                        Number nPct
                        Forward Send OnSetDisplayMetrics hoGridItemMetrics iRow (&sValue)
                        Move (Trim(Replaces(",", sValue, ""))) to sValue
                        If (sValue = "") Procedure_Return
                        Move sValue to nPct
                        If (nPct >= 65) Set ComBackColor of hoGridItemMetrics to C_ANA_BAJO
                        If (nPct <= 35) Set ComBackColor of hoGridItemMetrics to C_ANA_ALTO
                    End_Procedure
                End_Object

                Procedure CargarDatos
                    tDataSourceRow[] aData
                    String[][] aRes
                    String     sQ sIni sFin
                    Integer    i iMax cCli cH1 cH2 cTot cPct
                    Number     nH2 nTot

                    Get piColumnId of oColCCli  to cCli
                    Get piColumnId of oColCH1   to cH1
                    Get piColumnId of oColCH2   to cH2
                    Get piColumnId of oColCTot  to cTot
                    Get piColumnId of oColCPct2 to cPct

                    Get psDesde to sIni
                    Get psHasta to sFin
                    Move "SELECT R.CLIENTE, " to sQ
                    Append sQ "SUM(CASE WHEN DAY(D.FECHA) <= 15 THEN R.HH_MM + R.HH_GG ELSE 0 END), "
                    Append sQ "SUM(CASE WHEN DAY(D.FECHA) > 15 THEN R.HH_MM + R.HH_GG ELSE 0 END), "
                    Append sQ "SUM(R.HH_MM + R.HH_GG) "
                    Append sQ "FROM REGISTRO R INNER JOIN DIA D ON D.NUMERO = R.DIA WHERE D.FECHA > '17530101'"
                    If (sIni <> "") Append sQ " AND D.FECHA >= " sIni
                    If (sFin <> "") Append sQ " AND D.FECHA < DATEADD(DAY, 1, " sFin ")"
                    Append sQ " GROUP BY R.CLIENTE HAVING SUM(R.HH_MM + R.HH_GG) > 0 ORDER BY 4 DESC"
                    Get fSQLMatriz sQ 4 to aRes

                    Move (SizeOfArray(aRes) - 1) to iMax
                    For i from 0 to iMax
                        Move aRes[i][2] to nH2
                        Move aRes[i][3] to nTot
                        Move aRes[i][0] to aData[i].sValue[cCli]
                        Move aRes[i][1] to aData[i].sValue[cH1]
                        Move nH2        to aData[i].sValue[cH2]
                        Move nTot       to aData[i].sValue[cTot]
                        If (nTot > 0) Move ((nH2 / nTot) * 100) to aData[i].sValue[cPct]
                        Else          Move 0 to aData[i].sValue[cPct]
                    Loop
                    Send ReInitializeData aData False
                End_Procedure
            End_Object
        End_Object


        //=====================================================================
        // PESTA¥A 3: DÖAS FLOJOS, PICOS Y SIN REGISTRO
        //=====================================================================
        Object oTabExtremos is a dbTabView
            Set Label to "D¡as flojos y picos"

            Object oLblFlojos is a TextBox
                Set Location to 2 4
                Set Label to "Los 20 d¡as con menos horas"
                Set FontWeight to fw_Bold
                Set TextColor to C_ANA_TXT_ROJO
            End_Object

            Object oGridFlojos is a cAnaGrid
                Set Size to 226 250
                Set Location to 12 4

                Object oColFFecha is a cCJGridColumn
                    Set piWidth to 85
                    Set psCaption to "Fecha"
                End_Object
                Object oColFDia is a cCJGridColumn
                    Set piWidth to 95
                    Set psCaption to "D¡a"
                End_Object
                Object oColFHoras is a cAnaColCalor
                    Set piWidth to 70
                    Set psCaption to "Horas"
                End_Object
                Object oColFQ is a cAnaColNum
                    Set piWidth to 80
                    Set psCaption to "Valor Q"
                End_Object
                Object oColFTramo is a cCJGridColumn
                    Set piWidth to 95
                    Set psCaption to "Quincena"
                End_Object

                Procedure CargarDatos
                    Send LlenarExtremos Self "ASC" (piColumnId(oColFFecha(Self))) (piColumnId(oColFDia(Self))) ;
                        (piColumnId(oColFHoras(Self))) (piColumnId(oColFQ(Self))) (piColumnId(oColFTramo(Self)))
                End_Procedure
            End_Object

            Object oLblPicos is a TextBox
                Set Location to 2 262
                Set Label to "Los 20 d¡as con m s horas"
                Set FontWeight to fw_Bold
                Set TextColor to C_ANA_TXT_VERDE
            End_Object

            Object oGridPicos is a cAnaGrid
                Set Size to 226 250
                Set Location to 12 262

                Object oColPFecha is a cCJGridColumn
                    Set piWidth to 85
                    Set psCaption to "Fecha"
                End_Object
                Object oColPDia is a cCJGridColumn
                    Set piWidth to 95
                    Set psCaption to "D¡a"
                End_Object
                Object oColPHoras is a cAnaColCalor
                    Set piWidth to 70
                    Set psCaption to "Horas"
                End_Object
                Object oColPQ is a cAnaColNum
                    Set piWidth to 80
                    Set psCaption to "Valor Q"
                End_Object
                Object oColPTramo is a cCJGridColumn
                    Set piWidth to 95
                    Set psCaption to "Quincena"
                End_Object

                Procedure CargarDatos
                    Send LlenarExtremos Self "DESC" (piColumnId(oColPFecha(Self))) (piColumnId(oColPDia(Self))) ;
                        (piColumnId(oColPHoras(Self))) (piColumnId(oColPQ(Self))) (piColumnId(oColPTramo(Self)))
                End_Procedure
            End_Object

            Object oLblSinReg is a TextBox
                Set Location to 2 520
                Set Label to "D¡as h biles sin registro (feriados, vacaciones u olvidos)"
                Set FontWeight to fw_Bold
            End_Object

            Object oGridSinReg is a cAnaGrid
                Set Size to 226 255
                Set Location to 12 520

                Object oColSRFecha is a cCJGridColumn
                    Set piWidth to 100
                    Set psCaption to "Fecha"
                End_Object
                Object oColSRDia is a cCJGridColumn
                    Set piWidth to 110
                    Set psCaption to "D¡a"
                End_Object
                Object oColSRQ is a cCJGridColumn
                    Set piWidth to 110
                    Set psCaption to "Quincena"
                End_Object

                Procedure CargarDatos
                    tDataSourceRow[] aData
                    String[][] aRes
                    String     sQ sIni sFin
                    Integer    i iMax cFecha cDia cQ

                    Get piColumnId of oColSRFecha to cFecha
                    Get piColumnId of oColSRDia   to cDia
                    Get piColumnId of oColSRQ     to cQ

                    Get psDesde to sIni
                    Get psHasta to sFin
                    If ((sIni <> "") and (sFin <> "")) Begin
                        Move ";WITH N AS (SELECT TOP (CASE WHEN DATEDIFF(DAY, " to sQ
                        Append sQ sIni ", " sFin ") >= 0 THEN DATEDIFF(DAY, " sIni ", " sFin ") + 1 ELSE 0 END) "
                        Append sQ "ROW_NUMBER() OVER (ORDER BY (SELECT NULL)) - 1 AS I FROM sys.all_objects X1 CROSS JOIN sys.all_objects X2), "
                        Append sQ "F AS (SELECT DATEADD(DAY, I, " sIni ") AS FECHA FROM N) "
                        Append sQ "SELECT CONVERT(VARCHAR(10), F.FECHA, 103), DATEDIFF(DAY, '19000101', F.FECHA) % 7, DAY(F.FECHA) FROM F "
                        Append sQ "WHERE DATEDIFF(DAY, '19000101', F.FECHA) % 7 < 5 AND F.FECHA <= CAST(GETDATE() AS DATE) "
                        Append sQ "AND NOT EXISTS (SELECT 1 FROM DIA D WHERE D.FECHA >= F.FECHA AND D.FECHA < DATEADD(DAY, 1, F.FECHA)) "
                        Append sQ "ORDER BY F.FECHA DESC"
                        Get fSQLMatriz sQ 3 to aRes
                    End

                    Move (SizeOfArray(aRes) - 1) to iMax
                    For i from 0 to iMax
                        Move aRes[i][0] to aData[i].sValue[cFecha]
                        Move (fNombreDia(Self, aRes[i][1])) to aData[i].sValue[cDia]
                        If (Integer(aRes[i][2]) <= 15) Move "1¦ quincena" to aData[i].sValue[cQ]
                        Else                           Move "2¦ quincena" to aData[i].sValue[cQ]
                    Loop
                    Send ReInitializeData aData False
                End_Procedure
            End_Object

            // Llena el grid de flojos (ASC) o de picos (DESC)
            Procedure LlenarExtremos Handle hoGrid String sOrden Integer cFecha Integer cDia Integer cHoras Integer cQ Integer cTramo
                tDataSourceRow[] aData
                String[][] aRes
                String     sQ sBase
                Integer    i iMax

                Get fSQLBase to sBase
                Move (sBase + "SELECT TOP 20 CONVERT(VARCHAR(10), FECHA, 103), DS, HRS, Q, DM FROM B ORDER BY HRS " + sOrden + ", FECHA DESC") to sQ
                Get fSQLMatriz sQ 5 to aRes

                Move (SizeOfArray(aRes) - 1) to iMax
                For i from 0 to iMax
                    Move aRes[i][0] to aData[i].sValue[cFecha]
                    Move (fNombreDia(Self, aRes[i][1])) to aData[i].sValue[cDia]
                    Move aRes[i][2] to aData[i].sValue[cHoras]
                    Move aRes[i][3] to aData[i].sValue[cQ]
                    If (Integer(aRes[i][4]) <= 15) Move "1¦ quincena" to aData[i].sValue[cTramo]
                    Else                           Move "2¦ quincena" to aData[i].sValue[cTramo]
                Loop
                Send ReInitializeData of hoGrid aData False
            End_Procedure
        End_Object
    End_Object


    //=========================================================================
    Procedure Analizar
        Send LeerFechas of oTop
        Send CargarResumen of oTop
        Send RefrescarSiVisible of (oGridDM(oTabDias(oTabs(Self))))
        Send RefrescarSiVisible of (oGridQ(oTabDias(oTabs(Self))))
        Send RefrescarSiVisible of (oGridSeg(oTabDias(oTabs(Self))))
        Send RefrescarSiVisible of (oGridDSQ(oTabDias(oTabs(Self))))
        Send RefrescarSiVisible of (oGridMes(oTabMes(oTabs(Self))))
        Send RefrescarSiVisible of (oGridCli(oTabMes(oTabs(Self))))
        Send RefrescarSiVisible of (oGridFlojos(oTabExtremos(oTabs(Self))))
        Send RefrescarSiVisible of (oGridPicos(oTabExtremos(oTabs(Self))))
        Send RefrescarSiVisible of (oGridSinReg(oTabExtremos(oTabs(Self))))
    End_Procedure

Cd_End_Object
