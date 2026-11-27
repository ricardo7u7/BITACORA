//*****************************************************************************
// REGISTROS.vw  -  Bit cora de registros (versi¢n mejorada)
//
// Cambios principales:
//  - Dise¤o ordenado en 4 franjas: encabezado, captura, totales del d¡a y
//    panel del per¡odo con an lisis (meta, ritmo, dinero, liquidaci¢n).
//  - El panel del d¡a muestra el d¡a SELECCIONADO (antes mostraba el £ltimo
//    d¡a pintado en el grid porque se calculaba en Relate_Main_File).
//  - Totales del per¡odo en 1 sola consulta SQL que corre solo al cambiar de
//    per¡odo o al guardar (antes: 2 consultas por cada relate + 12 consultas
//    de SUMA_INV por cada movimiento en el grid).
//  - Filtros corregidos: con "Todos" + cliente/descripci¢n el SQL quedaba
//    "  AND ..." (inv lido). Comillas escapadas.
//  - CalcularDiferenciaHoras terminaba con End_Procedure (TOT HRS = 00:00).
//  - Objetos con nombre duplicado renombrados.
//  - Reporte de pendientes: fechas sin comillas en el BETWEEN.
//  - El nombre del d¡a lo llena DIA.dd al guardar (columna DIA de solo
//    lectura). Ver CAMBIOS_DIA_dd_y_REGISTROS.txt.
//*****************************************************************************

Use Windows.pkg
Use DFClient.pkg
Use REGISTRO.dd
Use DETALLE.dd
Use DIA.dd
Use PERIODO.dd
Use DFEntry.pkg
Use cTextEdit.pkg
Use dfTable.pkg
Use DFTimer.pkg
Use cProgressBar.pkg //RV
Use MonthCalendarPrompt.dg
Use dfEnChk.pkg
Use cDbTextEdit.pkg
Use dfLine.pkg

//-----------------------------------------------------------------------------
// Par metros de negocio (antes estaban escritos dentro de las f¢rmulas)
//-----------------------------------------------------------------------------
Define C_REG_TARIFA_MM    for 75      // Q por hora MM
Define C_REG_TARIFA_GG    for 50      // Q por hora GG (capacitaci¢n)
Define C_REG_TARIFA_INV   for 75      // valor de referencia hora INV
Define C_REG_META_Q       for 5000    // meta del per¡odo en Q
Define C_REG_META_HORAS   for 66      // meta del per¡odo en horas MM
Define C_REG_META_DIARIA  for 6.66    // horas MM por d¡a
Define C_REG_IMPUESTO     for 0.05    // 5 %

//-----------------------------------------------------------------------------
// Colores
//-----------------------------------------------------------------------------
Define C_REG_FONDO        for 16772313   // celeste de la vista (el suyo)
Define C_REG_AQUA         for 16776960   // horas MM
Define C_REG_NARANJA      for 4227327    // horas GG / INV
Define C_REG_VERDE        for 8454016    // dinero / positivo
Define C_REG_AMARILLO     for 65535      // impuestos
Define C_REG_SALMON       for 8421631    // meta / alerta
Define C_REG_ROJO         for 255        // bajo meta
Define C_REG_LIMA         for 65280      // sobre meta
Define C_REG_AZUL_TXT     for 7949855    // t¡tulos
Define C_REG_FILA_SEL     for 16245964   // fila actual en grids
Define C_REG_CELDA_SEL    for 10086143   // celda actual en grids

//-----------------------------------------------------------------------------
// Form de solo lectura para totales
//-----------------------------------------------------------------------------
Class cRegKpi is a Form
    Procedure Construct_Object
        Forward Send Construct_Object
        Set Size to 12 52
        Set Label_Col_Offset to 2
        Set Label_Justification_Mode to JMode_Right
        Set Focus_Mode to NonFocusable
        Set Form_Justification_Mode to Form_DisplayRight
        Set Color to clWhite
    End_Procedure

    Procedure Mostrar Number nValor Integer iDecimales
        Set Numeric_Mask item 0 to 8 iDecimales ',*'
        Set Value item 0 to nValor
    End_Procedure
End_Class


Deferred_View Activate_REGISTROS for ;
Object REGISTROS is a dbView
    Property Integer pI_Opcion      Public 0
    Property Integer pI_Opcion2     Public 0
    Property String  ps_Cliente     Public ''
    Property String  PS_DESCRIPCION Public ''
    Property Boolean pbRefrescando  False
    Property Integer piUltimoDia    -1

    Register_Procedure RefrescarDia
    Register_Procedure RefrescarPeriodo
    Register_Procedure RefrescarTodo

    Procedure Activate
        Clear PERIODO
        Move 'N' to PERIODO.LIQUIDADO_SN
        Find GE PERIODO by Index.5
        If ((Found) and (PERIODO.LIQUIDADO_SN EQ 'N')) Begin
            Send Request_Assign to oPERIODO_DD PERIODO.File_Number
        End
        Forward Send Activate
        Send RefrescarTodo
    End_Procedure

    Function fUltFechaPndte Global Returns Date
        Local Handle htabla hEjecucion
        Local String sQ
        Local Date dFecha
        Move '' to sQ
        Append sQ " SELECT TOP 1 (CONVERT(VARCHAR,FECHA,103)) FROM DIA WHERE COMPLETADO_SN = 'N' AND FECHA <> '17530101' ORDER BY FECHA ASC"
        SQLFileConnect DIA to htabla
        SQLOpen htabla to hEjecucion
        SQLExecDirect hEjecucion sQ
        Repeat
           SQLFileFetch hEjecucion
           If (SQLResult) Begin
              Get SQLColumnValue of hEjecucion   1 to dFecha
           End
        Until (not(SQLResult))
        SQLClose hEjecucion
        SQLDisconnect htabla

        Function_Return dFecha
    End_Function

    Open CONFIG

    //-------------------------------------------------------------------------
    // Apoyo SQL
    //-------------------------------------------------------------------------
    Function fSQLStr String sValor Returns String
        Function_Return ("'" + Replaces("'", Trim(sValor), "''") + "'")
    End_Function

    Function fSQLLike String sValor Returns String
        Move (Replaces("'", Trim(sValor), "''")) to sValor
        Function_Return ("'%" + sValor + "%'")
    End_Function

    // D¡as h biles (lunes a viernes) entre dos expresiones SQL de fecha
    Function fSQLHabiles String sDesde String sHasta Returns String
        String sRes
        Move "(SELECT COUNT(*) FROM (SELECT TOP (CASE WHEN DATEDIFF(DAY, " to sRes
        Append sRes sDesde ", " sHasta ") >= 0 THEN DATEDIFF(DAY, " sDesde ", " sHasta ") + 1 ELSE 0 END) "
        Append sRes "DATEADD(DAY, ROW_NUMBER() OVER (ORDER BY (SELECT NULL)) - 1, " sDesde ") AS F "
        Append sRes "FROM sys.all_objects) XH WHERE DATEDIFF(DAY, '19000101', XH.F) % 7 < 5)"
        Function_Return sRes
    End_Function

    // Ejecuta un SELECT y devuelve [fila][columna]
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

    Function fContar String sQ Returns Integer
        String[][] aRes
        Integer    iCount
        Move 0 to iCount
        Get fSQLMatriz sQ 1 to aRes
        If (SizeOfArray(aRes) > 0) Move aRes[0][0] to iCount
        Function_Return iCount
    End_Function

    //-------------------------------------------------------------------------
    // Data Dictionaries
    //-------------------------------------------------------------------------
    Object oPERIODO_DD is a PERIODO_DataDictionary
        Function Validate_Delete Returns Integer
            Integer iReturn iCount
            String  sClave
            Forward Get Validate_Delete to iReturn
            If (iReturn eq 0) Begin
                Get fSQLStr PERIODO.CLAVE to sClave
                Get fContar ("SELECT COUNT(*) FROM DIA WHERE PERIODO = " + sClave) to iCount
                If (iCount NE 0) Begin
                    Send Stop_Box 'Existen dias en periodo, imposible eliminar'
                    Function_Return 1
                End
            End
            Function_Return iReturn
        End_Function

        Procedure OnPostFind Integer eMessage Boolean bFound
            Forward Send OnPostFind eMessage bFound
            Send RefrescarTodo
        End_Procedure
    End_Object

    Object oDIA_DD is a DIA_DataDictionary
        Set Constrain_file to PERIODO.File_number
        Set DDO_Server to oPERIODO_DD
        Set pbUseDDSQLFilters to True

        Procedure OnConstrain
            String  sFiltro sCliente sDesc sTmp
            Integer iOpcion
            Forward Send OnConstrain
            Get pI_Opcion      to iOpcion
            Get ps_Cliente     to sCliente
            Get PS_DESCRIPCION to sDesc

            Move "1 = 1" to sFiltro
            If (iOpcion EQ 0) Append sFiltro " AND COMPLETADO_SN = 'N'"
            If (iOpcion EQ 1) Append sFiltro " AND COMPLETADO_SN = 'S'"
            If (Trim(sCliente) <> '') Begin
                Get fSQLStr sCliente to sTmp
                Append sFiltro " AND NUMERO IN (SELECT DIA FROM REGISTRO WHERE CLIENTE = " sTmp " AND REPORTADO_SN = 'N')"
            End
            If (Trim(sDesc) <> '') Begin
                Get fSQLLike sDesc to sTmp
                Append sFiltro " AND NUMERO IN (SELECT R.DIA FROM REGISTRO R INNER JOIN DETALLE DT ON DT.REGISTRO = R.NUMERO WHERE DT.DESCRIPCION LIKE " sTmp ")"
            End
            Set psSQLFilter to sFiltro
        End_Procedure

        Function Validate_Delete Returns Integer
            Integer iReturn iCount
            Forward Get Validate_Delete to iReturn
            If (iReturn eq 0) Begin
                Get fContar ("SELECT COUNT(*) FROM REGISTRO WHERE DIA = " + String(DIA.NUMERO)) to iCount
                If (iCount NE 0) Begin
                    Send Stop_Box 'Existen Datos en dia, imposible eliminar'
                    Function_Return 1
                End
            End
            Function_Return iReturn
        End_Function

        // El panel del d¡a se actualiza con el d¡a seleccionado
        Procedure OnPostFind Integer eMessage Boolean bFound
            Forward Send OnPostFind eMessage bFound
            Send RefrescarDia
        End_Procedure

        Procedure Request_Save
            Forward Send Request_Save
            Send RefrescarTodo
        End_Procedure

        Procedure Request_Delete
            Forward Send Request_Delete
            Send RefrescarTodo
        End_Procedure
    End_Object

    Object oREGISTRO_DD is a REGISTRO_DataDictionary
        Set DDO_Server to oDIA_DD
        Set Constrain_file to DIA.File_number
        Set pbUseDDSQLFilters to True

        Procedure OnConstrain
            String  sFiltro sCliente sDesc sTmp
            Integer iOpcion
            Forward Send OnConstrain
            Get pI_Opcion2     to iOpcion
            Get ps_Cliente     to sCliente
            Get PS_DESCRIPCION to sDesc

            Move "1 = 1" to sFiltro
            If (iOpcion EQ 0) Append sFiltro " AND REPORTADO_SN = 'N'"
            If (iOpcion EQ 1) Append sFiltro " AND REPORTADO_SN = 'S'"
            If (Trim(sCliente) <> '') Begin
                Get fSQLStr sCliente to sTmp
                Append sFiltro " AND CLIENTE = " sTmp
            End
            If (Trim(sDesc) <> '') Begin
                Get fSQLLike sDesc to sTmp
                Append sFiltro " AND NUMERO IN (SELECT DT.REGISTRO FROM DETALLE DT WHERE DT.DESCRIPCION LIKE " sTmp ")"
            End
            Set psSQLFilter to sFiltro
        End_Procedure

        Function Validate_Delete Returns Integer
            Integer iReturn iConfirm iCount
            Forward Get Validate_Delete to iReturn
            If (iReturn eq 0) Begin
                Get fContar ("SELECT COUNT(*) FROM DETALLE WHERE REGISTRO = " + String(REGISTRO.NUMERO)) to iCount
                If (iCount NE 0) Begin
                    Get Confirm 'Existen detalles en registro, ¨Desea eliminar?' to iConfirm
                    If (iConfirm eq 1) Function_Return 1
                End
            End
            Function_Return iReturn
        End_Function

        Procedure Request_Save
            Forward Send Request_Save
            Send RefrescarTodo
        End_Procedure

        Procedure Request_Delete
            Forward Send Request_Delete
            Send RefrescarTodo
        End_Procedure
    End_Object

    Object oDETALLE_DD is a DETALLE_DataDictionary
        Set Constrain_file to REGISTRO.File_number
        Set DDO_Server to oREGISTRO_DD
        Set pbUseDDSQLFilters to True

        Procedure OnConstrain
            String sFiltro sDesc sTmp
            Forward Send OnConstrain
            Get PS_DESCRIPCION to sDesc
            Move "" to sFiltro
            If (Trim(sDesc) <> '') Begin
                Get fSQLLike sDesc to sTmp
                Move ("DESCRIPCION LIKE " + sTmp) to sFiltro
            End
            Set psSQLFilter to sFiltro
        End_Procedure

        Procedure Request_Save
            Forward Send Request_Save
            Send RefrescarTodo
        End_Procedure

        Procedure Request_Delete
            Forward Send Request_Delete
            Send RefrescarTodo
        End_Procedure
    End_Object

    Set Main_DD to oPERIODO_DD
    Set Server to oPERIODO_DD
    Set Size to 322 795
    Set Location to 2 2
    Set Label to "REGISTROS - Bit cora"
    Set Color to C_REG_FONDO


    //=========================================================================
    // FRANJA 1: ENCABEZADO
    //=========================================================================
    Object oHeader is a dbContainer3d
        Set Size to 24 783
        Set Location to 2 6
        Set Color to clWhite

        Object oTextBox1 is a TextBox
            Set Location to 7 8
            Set Label to "P E R I O D O :"
            Set FontWeight to fw_Bold
            Set TextColor to C_REG_AZUL_TXT
        End_Object

        Object oPERIODO_CLAVE is a dbForm
            Entry_Item PERIODO.CLAVE
            Set Location to 5 68
            Set Size to 13 66
        End_Object

        Object oPERIODO_FECHA_INICIO is a dbForm
            Entry_Item PERIODO.FECHA_INICIO
            Set Shadow_State 0 to True
            Set Location to 5 200
            Set Size to 13 60
            Set Label to "Inicio:"
            Set Prompt_Button_Mode to True
            Set Prompt_Object to oMonthCalendarPrompt
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object oPERIODO_FECHA_FIN is a dbForm
            Set Shadow_State 0 to True
            Entry_Item PERIODO.FECHA_FIN
            Set Location to 5 300
            Set Size to 13 60
            Set Label to "Fin:"
            Set Prompt_Button_Mode to True
            Set Prompt_Object to oMonthCalendarPrompt
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object oPERIODO_LIQUIDADO_SN is a dbCheckBox
            Entry_Item PERIODO.LIQUIDADO_SN
            Set Location to 7 380
            Set Size to 10 70
            Set Label to "Per¡odo liquidado"
        End_Object

        Object oLblEstadoMeta is a TextBox
            Set Auto_Size_State to False
            Set Size to 10 220
            Set Location to 7 460
            Set Label to ""
            Set FontWeight to fw_Bold
        End_Object

        Object oImprimir is a Button
            Set Size to 20 30
            Set Location to 2 710
            Set Label to 'Print'
            Set Bitmap to 'Print.bmp'
            Set psToolTip to "Imprimir bit cora del d¡a"
            Procedure OnClick
                Send RunReport of oReporte_VDF
            End_Procedure
        End_Object

        Object oButton2 is a Button
            Set Size to 20 30
            Set Location to 2 745
            Set Label to 'oButton2'
            Set Bitmap to 'print3.bmp'
            Set psToolTip to "Imprimir pendientes"
            Procedure OnClick
                Send Popup to oCONTADOR
            End_Procedure
        End_Object
    End_Object


    //=========================================================================
    // FRANJA 2: CAPTURA (d¡as / actividades / detalle)
    //=========================================================================
    Object oDbContainer3d2 is a dbContainer3d
        Set Size to 152 783
        Set Location to 29 6
        Set Color to clWhite

        Object GRID_DIA is a dbGrid
            Set Server to oDIA_DD
            Set Size to 120 160
            Set Location to 27 4
            Set Ordering to 3

            Begin_Row
                Entry_Item DIA.NOMBRE
                Entry_Item DIA.FECHA
                Entry_Item DIA.TOTAL_HHMM
                Entry_Item DIA.COMPLETADO_SN
            End_Row

            Set Main_File to DIA.File_Number

            // El nombre lo pone DIA.dd al guardar: solo lectura
            Set Form_Width 0 to 47
            Set Header_Label 0 to "DIA"
            Set Column_Shadow_State 0 to True

            Set Form_Width 1 to 46
            Set Header_Label 1 to "FECHA"
            Set Column_Prompt_Object 1 to oMonthCalendarPrompt
            Set Column_Entry_msg item 1 to AsignaFecha

            Set Form_Width 2 to 30
            Set Header_Label 2 to "HHM"
            Set Header_Justification_Mode 2 to JMode_Right
            Set Column_Shadow_State 2 to True

            Set Form_Width 3 to 31
            Set Header_Label 3 to "LIQUI?"
            Set Column_Checkbox_State 3 to True

            Set CurrentCellColor to C_REG_CELDA_SEL
            Set CurrentRowColor to C_REG_FILA_SEL

            // Fecha de hoy al entrar a la columna FECHA si est  vac¡a
            Procedure AsignaFecha
                Date    dFechaIngresada dSysDate
                Integer iRow
                Sysdate dSysDate
                Get Base_Item to iRow
                Get Value item (iRow + 1) to dFechaIngresada
                If (dFechaIngresada eq '') Begin
                    Set Value item (iRow + 1) to dSysDate
                    Set Item_Changed_State item (iRow + 1) to True
                End
            End_Procedure
        End_Object

        Object GRID_REGISTRO is a dbGrid
            Set Server to oREGISTRO_DD
            Set Size to 96 265
            Set Location to 27 167

            Begin_Row
                Entry_Item REGISTRO.CLIENTE
                Entry_Item REGISTRO.DESCRIPCION
                Entry_Item REGISTRO.HH_MM
                Entry_Item REGISTRO.REPORTADO_SN
            End_Row

            Set Main_File to REGISTRO.File_Number
            Set Form_Width 0 to 47
            Set Header_Label 0 to "CLIENTE"
            Set Column_CapsLock_State 0 to True
            Set Form_Width 1 to 154
            Set Header_Label 1 to "DESCRIPCION"
            Set Column_CapsLock_State 1 to True
            Set Form_Width 2 to 30
            Set Header_Label 2 to "HHM"
            Set Header_Justification_Mode 2 to JMode_Right
            Set Column_Shadow_State 2 to True
            Set Form_Width 3 to 30
            Set Header_Label 3 to "LIQU?"
            Set Column_Checkbox_State 3 to True
            Set CurrentCellColor to C_REG_CELDA_SEL
            Set CurrentRowColor to C_REG_FILA_SEL

            Procedure Entering
                Forward Send Entering
                Send Request_Save to oDIA_DD
            End_Procedure
        End_Object

        Object GRID_DETALLE is a dbGrid
            Set Size to 67 345
            Set Location to 27 434
            Set CurrentCellColor to C_REG_CELDA_SEL
            Set CurrentRowColor to C_REG_FILA_SEL
            Set Wrap_State to True

            Begin_Row
                Entry_Item DETALLE.DESCRIPCION
                Entry_Item DETALLE.HH_MM
            End_Row

            Set Main_File to DETALLE.File_Number
            Set Server to oDETALLE_DD

            Set Form_Width 0 to 312
            Set Header_Label 0 to "DESCRIPCION"
            Set Form_Width 1 to 30
            Set Header_Label 1 to "HHM"

            Procedure Entering
                Forward Send Entering
                Send Request_Save to oREGISTRO_DD
            End_Procedure
        End_Object

        Object oRadioGroup2 is a RadioGroup
            Set Location to 2 4
            Set Size to 22 160
            Set Label to 'Filtro D¡a'

            Object oRadio1 is a Radio
                Set Label to "Pendientes"
                Set Size to 10 49
                Set Location to 10 5
            End_Object
            Object oRadio2 is a Radio
                Set Label to "Liquidados"
                Set Size to 10 49
                Set Location to 10 58
            End_Object
            Object oRadio3 is a Radio
                Set Label to "Todos"
                Set Size to 10 35
                Set Location to 10 115
            End_Object

            Procedure Notify_Select_State Integer iToItem Integer iFromItem
                Forward Send Notify_Select_State iToItem iFromItem
                Set pI_Opcion to iToItem
                Send Rebuild_Constraints of oDIA_DD
                Send Beginning_of_Data to GRID_DIA
            End_Procedure
        End_Object

        Object oRadioGroup_2 is a RadioGroup
            Set Location to 2 167
            Set Size to 22 160
            Set Label to 'Filtro Actividad'

            Object oRadio1 is a Radio
                Set Label to "Pendientes"
                Set Size to 10 49
                Set Location to 10 5
            End_Object
            Object oRadio2 is a Radio
                Set Label to "Liquidados"
                Set Size to 10 49
                Set Location to 10 58
            End_Object
            Object oRadio3 is a Radio
                Set Label to "Todos"
                Set Size to 10 35
                Set Location to 10 115
            End_Object

            Procedure Notify_Select_State Integer iToItem Integer iFromItem
                Forward Send Notify_Select_State iToItem iFromItem
                Set pI_Opcion2 to iToItem
                Send Rebuild_Constraints of oREGISTRO_DD
                Send Beginning_of_Data to GRID_REGISTRO
            End_Procedure
        End_Object

        // Diferencia entre H INICIO y H FIN del detalle (HH:MM)
        Function CalcularDiferenciaHoras Returns String
            String  sHoraIni sHoraFin sResultado
            Integer iH1 iM1 iS1 iH2 iM2 iS2
            Integer iTotalSegIni iTotalSegFin iDiffSeg iResHrs iResMin

            Get Value of oDETALLE_H_INICIO to sHoraIni
            Get Value of oDETALLE_H_FIN    to sHoraFin
            If ((Trim(Replaces(":", sHoraIni, "")) = "") or (Trim(Replaces(":", sHoraFin, "")) = "")) ;
                Function_Return "00:00"

            // Mid(texto, largo, posici¢n) sobre HH:MM:SS
            Move (Mid(sHoraIni, 2, 1)) to iH1
            Move (Mid(sHoraIni, 2, 4)) to iM1
            Move (Mid(sHoraIni, 2, 7)) to iS1
            Move (Mid(sHoraFin, 2, 1)) to iH2
            Move (Mid(sHoraFin, 2, 4)) to iM2
            Move (Mid(sHoraFin, 2, 7)) to iS2

            Move ((iH1 * 3600) + (iM1 * 60) + iS1) to iTotalSegIni
            Move ((iH2 * 3600) + (iM2 * 60) + iS2) to iTotalSegFin

            If (iTotalSegFin >= iTotalSegIni) Move (iTotalSegFin - iTotalSegIni) to iDiffSeg
            Else Move ((86400 - iTotalSegIni) + iTotalSegFin) to iDiffSeg

            Move (iDiffSeg / 3600) to iResHrs
            Move ((Mod(iDiffSeg, 3600)) / 60) to iResMin
            Move (Right("00" + String(iResHrs), 2) + ":" + Right("00" + String(iResMin), 2)) to sResultado
            Function_Return sResultado
        End_Function

        Object oBtnObtenerDetalle is a Button
            Set Size to 14 70
            Set Location to 8 709
            Set Label to 'Obtener Detalle'
            Set psToolTip to "Muestra el texto de la actividad y sus detalles"
            Procedure OnClick
                Showln (TRIM(REGISTRO.DESCRIPCION))
                Clear DETALLE
                Move REGISTRO.NUMERO to DETALLE.REGISTRO
                Find ge DETALLE by Index.2
                While (Found and (DETALLE.REGISTRO eq REGISTRO.NUMERO))
                    Showln (" " + (TRIM(DETALLE.DESCRIPCION)) + ", ")
                    Find GT DETALLE by Index.2
                Loop
            End_Procedure
        End_Object

        Object oGroup1 is a dbGroup
            Set Size to 28 345
            Set Location to 95 434
            Set Label to "Control de horas del detalle"

            Object oDETALLE_H_INICIO is a dbForm
                Entry_Item DETALLE.H_INICIO
                Set Server to oDETALLE_DD
                Set Location to 11 40
                Set Size to 12 37
                Set Label to "H INICIO:"
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
                Set Form_Datatype to Mask_Time
                Set Exit_msg to salida
                Procedure Salida
                    Send Request_Save of oDETALLE_DD
                End_Procedure
            End_Object

            Object oDETALLE_H_FIN is a dbForm
                Entry_Item DETALLE.H_FIN
                Set Server to oDETALLE_DD
                Set Location to 11 110
                Set Size to 12 37
                Set Label to "H FIN:"
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
                Set Form_Datatype to Mask_Time
                Set Exit_msg to salida
                Procedure Salida
                    Send Request_Save of oDETALLE_DD
                End_Procedure
            End_Object

            Object TOT_HORA is a dbForm
                Entry_Item (CalcularDiferenciaHoras(Self))
                Set Size to 12 37
                Set Location to 11 197
                Set Label to "TOT HRS:"
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
                Set Shadow_State 0 to True
            End_Object

            // (antes se llamaba igual que H FIN: oDETALLE_H_FIN)
            Object oDETALLE_HH_INV is a dbForm
                Entry_Item DETALLE.HH_INV
                Set Server to oDETALLE_DD
                Set Location to 11 295
                Set Size to 12 37
                Set Label to "HH INV:"
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
                Set Color to C_REG_NARANJA
                Set Exit_msg to salida
                Procedure Salida
                    Send Request_Save of oDETALLE_DD
                End_Procedure
            End_Object
        End_Object

        Object oDbGroupActividad is a dbGroup
            Set Size to 22 345
            Set Location to 125 434
            Set Label to 'Total actividad'

            Object oREGISTRO_HH_MM is a dbForm
                Entry_Item REGISTRO.HH_MM
                Set Server to oREGISTRO_DD
                Set Location to 7 90
                Set Size to 11 42
                Set Label to "HH MM:"
                Set Entry_State to False
                Set Skip_State to True
                Set Color to C_REG_AQUA
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object

            Object oREGISTRO_HH_GG is a dbForm
                Entry_Item REGISTRO.HH_GG
                Set Server to oREGISTRO_DD
                Set Location to 7 203
                Set Size to 11 42
                Set Label to "HH GG:"
                Set Entry_State to False
                Set Skip_State to True
                Set Color to C_REG_NARANJA
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object
        End_Object

        Object oREGISTRO_HORA_INICIO is a dbForm
            Entry_Item REGISTRO.HORA_INICIO
            Set Server to oREGISTRO_DD
            Set Location to 129 222
            Set Size to 13 36
            Set Label to "HORA INICIO:"
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
            Set Form_Datatype to Mask_Time
            Set Exit_msg to salida
            Procedure Salida
                Send Request_Save of oREGISTRO_DD
            End_Procedure
        End_Object

        Object oREGISTRO_HORA_FIN is a dbForm
            Entry_Item REGISTRO.HORA_FIN
            Set Server to oREGISTRO_DD
            Set Location to 129 302
            Set Size to 13 36
            Set Label to "HORA FIN:"
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
            Set Form_Datatype to Mask_Time
            Set Exit_msg to salida
            Procedure Salida
                Send Request_Save of oREGISTRO_DD
            End_Procedure
        End_Object
    End_Object


    //=========================================================================
    // FRANJA 3: DÖA SELECCIONADO + BéSQUEDA
    //=========================================================================
    Object oPanelDia is a dbContainer3d
        Set Size to 58 783
        Set Location to 184 6
        Set Color to clWhite

        Object oGrpTotalDia is a Group
            Set Size to 52 330
            Set Location to 2 4
            Set Label to "Total del d¡a seleccionado"

            Object oDiaMM is a cRegKpi
                Set Location to 9 50
                Set Label to "HH MM:"
                Set Color to C_REG_AQUA
            End_Object
            Object oDiaMMQ is a cRegKpi
                Set Location to 9 105
                Set Color to C_REG_AQUA
            End_Object

            Object oDiaGG is a cRegKpi
                Set Location to 23 50
                Set Label to "HH GG:"
                Set Color to C_REG_NARANJA
            End_Object
            Object oDiaGGQ is a cRegKpi
                Set Location to 23 105
                Set Color to C_REG_NARANJA
            End_Object

            Object oDiaInv is a cRegKpi
                Set Location to 37 50
                Set Label to "HH INV:"
                Set Color to C_REG_NARANJA
            End_Object
            Object oDiaInvQ is a cRegKpi
                Set Location to 37 105
                Set Color to C_REG_NARANJA
            End_Object

            Object oDiaTotal is a cRegKpi
                Set Size to 12 70
                Set Location to 9 250
                Set Label to "TOTAL DÖA:"
                Set FontWeight to fw_Bold
            End_Object
            Object oDiaValor is a cRegKpi
                Set Size to 12 70
                Set Location to 23 250
                Set Label to "VALOR DÖA:"
                Set Color to C_REG_VERDE
                Set FontWeight to fw_Bold
            End_Object
            Object oDiaVsMeta is a cRegKpi
                Set Size to 12 70
                Set Location to 37 250
                Set Label to "Vs meta diaria:"
            End_Object
        End_Object

        Object oGrpLiqDia is a Group
            Set Size to 52 150
            Set Location to 2 338
            Set Label to "Liquidaci¢n del d¡a"

            Object oDiaLiq is a cRegKpi
                Set Location to 9 92
                Set Label to "Horas liquidadas:"
                Set Color to C_REG_VERDE
            End_Object
            Object oDiaPend is a cRegKpi
                Set Location to 23 92
                Set Label to "Horas por liquidar:"
                Set Color to C_REG_NARANJA
            End_Object
            Object oDiaPctLiq is a cRegKpi
                Set Location to 37 92
                Set Label to "% liquidado:"
            End_Object
        End_Object

        Object oBUSCA_DESC is a Form
            Set Size to 13 140
            Set Location to 14 520
            Set Border_Style to Border_Normal
            Set Label to 'Buscar por descripci¢n del detalle'
            Set Label_Col_Offset to 0
            Set Label_Justification_Mode to JMode_Top

            Procedure BuscaDesc
                String sValue
                Get Value to sValue
                Set PS_DESCRIPCION to sValue
                Send Rebuild_Constraints of oDIA_DD
                Send Rebuild_Constraints of oREGISTRO_DD
                Send Rebuild_Constraints of oDETALLE_DD
                Send Beginning_of_Data to GRID_DIA
                Send Beginning_of_Data to GRID_REGISTRO
                Send Beginning_of_Data to GRID_DETALLE
            End_Procedure
        End_Object

        Object oButton_SEARCH is a Button
            Set Location to 31 520
            Set Label to "Buscar"
            Procedure OnClick
                Send BuscaDesc of oBUSCA_DESC
            End_Procedure
        End_Object

        Object oButton3 is a Button
            Set Location to 31 575
            Set Label to "Limpiar"
            Procedure OnClick
                Set Value of oBUSCA_DESC to ''
                Send BuscaDesc of oBUSCA_DESC
            End_Procedure
        End_Object

        // Usa el registro ACTUAL del DD (Current_Record), no el buffer: as¡
        // muestra siempre el d¡a seleccionado aunque el grid est‚ pintando.
        Procedure ActualizarDia Boolean bForzar
            Boolean    bHay
            Integer    iRec iUlt
            Number     nMM nGG nInv nLiq nPend nTotal nValor nPct
            String     sQ
            String[][] aRes

            Move 0 to nMM
            Move 0 to nGG
            Move 0 to nInv
            Move 0 to nLiq
            Move 0 to nPend
            Move 0 to iRec

            Get HasRecord of oDIA_DD to bHay
            If (bHay) Get Current_Record of oDIA_DD to iRec
            Get piUltimoDia to iUlt
            If ((iRec = iUlt) and not(bForzar)) Procedure_Return
            Set piUltimoDia to iRec

            If (iRec <> 0) Begin
                Move "SELECT D.TOTAL_HHMM, D.TOTAL_HHGG, " to sQ
                Append sQ "ISNULL((SELECT SUM(DT.HH_INV) FROM DETALLE DT INNER JOIN REGISTRO R ON R.NUMERO = DT.REGISTRO WHERE R.DIA = D.NUMERO), 0), "
                Append sQ "ISNULL((SELECT SUM(R.HH_MM + R.HH_GG) FROM REGISTRO R WHERE R.DIA = D.NUMERO AND R.REPORTADO_SN = 'S'), 0), "
                Append sQ "ISNULL((SELECT SUM(R.HH_MM + R.HH_GG) FROM REGISTRO R WHERE R.DIA = D.NUMERO AND R.REPORTADO_SN = 'N'), 0) "
                Append sQ "FROM DIA D WHERE D.RECNUM = " iRec
                Get fSQLMatriz sQ 5 to aRes
                If (SizeOfArray(aRes) > 0) Begin
                    Move aRes[0][0] to nMM
                    Move aRes[0][1] to nGG
                    Move aRes[0][2] to nInv
                    Move aRes[0][3] to nLiq
                    Move aRes[0][4] to nPend
                End
            End

            // Misma regla que ten¡a la vista: valor del d¡a = horas * 75
            Move (nMM + nGG + nInv) to nTotal
            Move (nTotal * C_REG_TARIFA_MM) to nValor

            Send Mostrar of oDiaMM   nMM                       2
            Send Mostrar of oDiaMMQ  (nMM * C_REG_TARIFA_MM)   2
            Send Mostrar of oDiaGG   nGG                       2
            Send Mostrar of oDiaGGQ  (nGG * C_REG_TARIFA_GG)   2
            Send Mostrar of oDiaInv  nInv                      2
            Send Mostrar of oDiaInvQ (nInv * C_REG_TARIFA_INV) 2
            Send Mostrar of oDiaTotal  nTotal                  2
            Send Mostrar of oDiaValor  nValor                  2
            Send Mostrar of oDiaVsMeta (nMM - C_REG_META_DIARIA) 2
            If (nMM >= C_REG_META_DIARIA) Set Color of oDiaVsMeta to C_REG_LIMA
            Else                          Set Color of oDiaVsMeta to C_REG_SALMON

            Move 0 to nPct
            If ((nLiq + nPend) > 0) Move ((nLiq / (nLiq + nPend)) * 100) to nPct
            Send Mostrar of oDiaLiq    nLiq  2
            Send Mostrar of oDiaPend   nPend 2
            Send Mostrar of oDiaPctLiq nPct  1
            If ((nPend = 0) and (nLiq > 0)) Set Color of oDiaPctLiq to C_REG_LIMA
            Else                            Set Color of oDiaPctLiq to clWhite
        End_Procedure
    End_Object


    //=========================================================================
    // FRANJA 4: PERÖODO - horas, ritmo, inversi¢n, dinero, meta, liquidaci¢n
    //=========================================================================
    Object oPanelPeriodo is a dbContainer3d
        Set Size to 74 783
        Set Location to 245 6
        Set Color to clWhite

        Object oGrpHoras is a Group
            Set Size to 66 128
            Set Location to 2 3
            Set Label to "Horas del per¡odo"

            Object TOTA_HMM_MES is a cRegKpi
                Set Location to 10 70
                Set Label to "MM per¡odo:"
                Set Color to C_REG_AQUA
            End_Object
            Object TOTA_HGG_MES is a cRegKpi
                Set Location to 23 70
                Set Label to "GG (capa):"
                Set Color to C_REG_NARANJA
            End_Object
            Object TOTA_HMM_MES_PENDIENTE is a cRegKpi
                Set Location to 36 70
                Set Label to "Faltan hrs meta:"
                Set Color to C_REG_AQUA
            End_Object
            Object oDAYDIFF is a cRegKpi
                Set Location to 49 70
                Set Label to "D¡as calendario:"
            End_Object
        End_Object

        Object oGrpRitmo is a Group
            Set Size to 66 135
            Set Location to 2 134
            Set Label to "Ritmo"

            Object PROMEDIO_DIARIO is a cRegKpi
                Set Location to 10 78
                Set Label to "Promedio MM/d¡a:"
            End_Object
            Object oDiasTrab is a cRegKpi
                Set Location to 23 78
                Set Label to "D¡as trabajados:"
            End_Object
            Object oHabiles is a cRegKpi
                Set Location to 36 78
                Set Label to "H biles restantes:"
            End_Object
            Object oPROM_META is a cRegKpi
                Set Location to 49 78
                Set Label to "MM/d¡a para meta:"
                Set Color to C_REG_AMARILLO
            End_Object
        End_Object

        Object oGrpInv is a Group
            Set Size to 66 110
            Set Location to 2 272
            Set Label to "P‚rdida / Inversi¢n"

            Object oMES_TOTAL_HHINV is a cRegKpi
                Set Location to 10 52
                Set Label to "Horas:"
                Set Color to C_REG_NARANJA
            End_Object
            Object oMESVLR_HHINV is a cRegKpi
                Set Location to 23 52
                Set Label to "Valor Q:"
                Set Color to C_REG_NARANJA
            End_Object
            Object oPctInv is a cRegKpi
                Set Location to 36 52
                Set Label to "% del tiempo:"
            End_Object
        End_Object

        Object oGrpDinero is a Group
            Set Size to 66 130
            Set Location to 2 385
            Set Label to "Dinero"

            Object TOTAL_Q is a cRegKpi
                Set Size to 12 62
                Set Location to 10 62
                Set Label to "Generado:"
                Set Color to C_REG_VERDE
            End_Object
            Object TOTAL_IMPUESTO is a cRegKpi
                Set Size to 12 62
                Set Location to 23 62
                Set Label to "Impuesto 5%:"
                Set Color to C_REG_AMARILLO
            End_Object
            Object TOTAL_LIQUIDO is a cRegKpi
                Set Size to 12 62
                Set Location to 36 62
                Set Label to "L¡quido:"
                Set Color to C_REG_LIMA
            End_Object
        End_Object

        Object oGrpMeta is a Group
            Set Size to 66 130
            Set Location to 2 518
            Set Label to "Meta"

            Object TOTAL_META is a cRegKpi
                Set Size to 12 62
                Set Location to 10 62
                Set Label to "Meta Q:"
                Set Color to C_REG_SALMON
            End_Object
            Object TOTAL_PENDIENTE is a cRegKpi
                Set Size to 12 62
                Set Location to 23 62
                Set Label to "Falta Q:"
            End_Object
            Object oPctMeta is a cRegKpi
                Set Size to 12 62
                Set Location to 36 62
                Set Label to "% alcanzado:"
            End_Object
            Object oProyeccion is a cRegKpi
                Set Size to 12 62
                Set Location to 49 62
                Set Label to "Proyecci¢n:"
                Set FontWeight to fw_Bold
            End_Object
        End_Object

        Object oGrpLiq is a Group
            Set Size to 66 129
            Set Location to 2 651
            Set Label to "Liquidaci¢n del per¡odo"

            Object oPerLiq is a cRegKpi
                Set Location to 10 72
                Set Label to "Hrs liquidadas:"
                Set Color to C_REG_VERDE
            End_Object
            Object oPerPend is a cRegKpi
                Set Location to 23 72
                Set Label to "Hrs por liquidar:"
                Set Color to C_REG_NARANJA
            End_Object
            Object oPerPctLiq is a cRegKpi
                Set Location to 36 72
                Set Label to "% liquidado:"
            End_Object
        End_Object

        Procedure ActualizarPeriodo
            Boolean    bHay
            String     sQ sClave sFin sHab
            String[][] aRes
            Number     nMM nGG nProm nInv nHLiq nHPend nQ nFaltaQ nPct nProy nMMDia nPctInv nPctLiq
            Integer    iDiasCal iHab iDiasTrab

            Move 0 to nMM
            Move 0 to nGG
            Move 0 to nProm
            Move 0 to nInv
            Move 0 to nHLiq
            Move 0 to nHPend
            Move 0 to iDiasCal
            Move 0 to iHab
            Move 0 to iDiasTrab

            Get HasRecord of oPERIODO_DD to bHay
            If (bHay) Begin
                Get fSQLStr PERIODO.CLAVE to sClave
                Move ("(SELECT FECHA_FIN FROM PERIODO WHERE CLAVE = " + sClave + ")") to sFin
                Get fSQLHabiles "CAST(GETDATE() AS DATE)" sFin to sHab

                Move "SELECT ISNULL(SUM(D.TOTAL_HHMM), 0), ISNULL(SUM(D.TOTAL_HHGG), 0), ISNULL(AVG(D.TOTAL_HHMM), 0), " to sQ
                Append sQ "ISNULL((SELECT SUM(DT.HH_INV) FROM DETALLE DT INNER JOIN REGISTRO R ON R.NUMERO = DT.REGISTRO "
                Append sQ "INNER JOIN DIA DA ON DA.NUMERO = R.DIA WHERE DA.PERIODO = " sClave "), 0), "
                Append sQ "ISNULL((SELECT SUM(R.HH_MM + R.HH_GG) FROM REGISTRO R INNER JOIN DIA DA ON DA.NUMERO = R.DIA "
                Append sQ "WHERE DA.PERIODO = " sClave " AND R.REPORTADO_SN = 'S'), 0), "
                Append sQ "ISNULL((SELECT SUM(R.HH_MM + R.HH_GG) FROM REGISTRO R INNER JOIN DIA DA ON DA.NUMERO = R.DIA "
                Append sQ "WHERE DA.PERIODO = " sClave " AND R.REPORTADO_SN = 'N'), 0), "
                Append sQ "ISNULL((SELECT DATEDIFF(DAY, GETDATE(), FECHA_FIN) FROM PERIODO WHERE CLAVE = " sClave "), 0), "
                Append sQ sHab ", "
                Append sQ "SUM(CASE WHEN D.TOTAL_HHMM + D.TOTAL_HHGG > 0 THEN 1 ELSE 0 END) "
                Append sQ "FROM DIA D WHERE D.PERIODO = " sClave
                Get fSQLMatriz sQ 9 to aRes
                If (SizeOfArray(aRes) > 0) Begin
                    Move aRes[0][0] to nMM
                    Move aRes[0][1] to nGG
                    Move aRes[0][2] to nProm
                    Move aRes[0][3] to nInv
                    Move aRes[0][4] to nHLiq
                    Move aRes[0][5] to nHPend
                    Move aRes[0][6] to iDiasCal
                    Move aRes[0][7] to iHab
                    Move aRes[0][8] to iDiasTrab
                End
            End
            If (iDiasCal < 0) Move 0 to iDiasCal

            // Dinero (mismas f¢rmulas de la vista original)
            Move ((nMM * C_REG_TARIFA_MM) + (nGG * C_REG_TARIFA_GG)) to nQ
            Move (C_REG_META_Q - nQ) to nFaltaQ
            Move ((nQ / C_REG_META_Q) * 100) to nPct

            // Proyecci¢n: lo generado + promedio por d¡a trabajado * h biles restantes
            Move nQ to nProy
            If (iDiasTrab > 0) Move (nQ + ((nQ / iDiasTrab) * iHab)) to nProy

            // Horas MM por d¡a h bil que faltan para la meta en Q
            Move 0 to nMMDia
            If ((iHab > 0) and (nFaltaQ > 0)) Move ((nFaltaQ / C_REG_TARIFA_MM) / iHab) to nMMDia

            Move 0 to nPctInv
            If ((nMM + nGG + nInv) > 0) Move ((nInv / (nMM + nGG + nInv)) * 100) to nPctInv

            Move 0 to nPctLiq
            If ((nHLiq + nHPend) > 0) Move ((nHLiq / (nHLiq + nHPend)) * 100) to nPctLiq

            Send Mostrar of TOTA_HMM_MES           nMM                          2
            Send Mostrar of TOTA_HGG_MES           nGG                          2
            Send Mostrar of TOTA_HMM_MES_PENDIENTE (C_REG_META_HORAS - nMM)     2
            Send Mostrar of oDAYDIFF               iDiasCal                     0

            Send Mostrar of PROMEDIO_DIARIO        nProm                        2
            Send Mostrar of oDiasTrab              iDiasTrab                    0
            Send Mostrar of oHabiles               iHab                         0
            Send Mostrar of oPROM_META             nMMDia                       2
            If (nProm >= C_REG_META_DIARIA) Set Color of PROMEDIO_DIARIO to C_REG_LIMA
            Else                            Set Color of PROMEDIO_DIARIO to C_REG_ROJO

            Send Mostrar of oMES_TOTAL_HHINV       nInv                         2
            Send Mostrar of oMESVLR_HHINV          (nInv * C_REG_TARIFA_INV)    2
            Send Mostrar of oPctInv                nPctInv                      1

            Send Mostrar of TOTAL_Q                nQ                           2
            Send Mostrar of TOTAL_IMPUESTO         (nQ * C_REG_IMPUESTO)        2
            Send Mostrar of TOTAL_LIQUIDO          (nQ * (1 - C_REG_IMPUESTO))  2

            Send Mostrar of TOTAL_META             C_REG_META_Q                 2
            Send Mostrar of TOTAL_PENDIENTE        nFaltaQ                      2
            Send Mostrar of oPctMeta               nPct                         1
            Send Mostrar of oProyeccion            nProy                        2

            Send Mostrar of oPerLiq                nHLiq                        2
            Send Mostrar of oPerPend               nHPend                       2
            Send Mostrar of oPerPctLiq             nPctLiq                      1

            // Sem foro de la meta (tambi‚n en el encabezado)
            If (nProy >= C_REG_META_Q) Begin
                Set Color of oProyeccion to C_REG_LIMA
                Set Label of (oLblEstadoMeta(oHeader(Parent(Self)))) to "A este ritmo SÖ llega a la meta"
                Set TextColor of (oLblEstadoMeta(oHeader(Parent(Self)))) to 3962880
            End
            Else Begin
                Set Color of oProyeccion to C_REG_SALMON
                Set Label of (oLblEstadoMeta(oHeader(Parent(Self)))) to "A este ritmo NO llega: suba horas MM por d¡a"
                Set TextColor of (oLblEstadoMeta(oHeader(Parent(Self)))) to 190
            End
        End_Procedure
    End_Object


    //=========================================================================
    // REPORTES (sin cambios, salvo comillas de fechas en el de pendientes)
    //=========================================================================
    // RV 03/07/2025: VDF REPORT
    Object oReporte_VDF is a cDRReport
        Set psReportName to 'BITACORA.dr'

        Procedure OnInitializeReport
            String sReportId sQuery3
            Variant[][] vResultSQL
            Integer iRow
            Handle  hdbc2 hstmt2
            Get psReportId  to sReportId

            Move 0 to iRow
            Append sQuery3 " SELECT D.NOMBRE, (CONVERT(varchar(10), D.FECHA, 103)), R.CLIENTE, R.DESCRIPCION, R.HH_MM, R.HH_GG, DT.DESCRIPCION, DT.HH_MM, DT.HH_INV  ";
                           " FROM REGISTRO R " ;
                           " INNER JOIN DIA D ON D.NUMERO = R.DIA INNER JOIN DETALLE DT ON DT.REGISTRO = R.NUMERO ";
                           " WHERE 1 = 1 AND D.NUMERO = " DIA.NUMERO " ORDER BY CLIENTE ASC "
            SQLFileConnect DIA to hdbc2
            SQLOpen hdbc2 to hstmt2
            SQLExecDirect hstmt2 sQuery3

            Repeat
                SQLFileFetch hstmt2
                If (SQLResult <> 0) Begin
                    Move (ToOEM(hstmt2)) to hstmt2 // TRADUCIMOS CON SIGNOS ESPECIALES
                    Get SQLColumnValue of hstmt2 1 to vResultSQL[iRow][0]
                    Get SQLColumnValue of hstmt2 2 to vResultSQL[iRow][1]
                    Get SQLColumnValue of hstmt2 3 to vResultSQL[iRow][2]
                    Get SQLColumnValue of hstmt2 4 to vResultSQL[iRow][3]
                    Get SQLColumnValue of hstmt2 5 to vResultSQL[iRow][4]
                    Get SQLColumnValue of hstmt2 6 to vResultSQL[iRow][5]
                    Get SQLColumnValue of hstmt2 7 to vResultSQL[iRow][6]
                    Get SQLColumnValue of hstmt2 8 to vResultSQL[iRow][7]
                    Get SQLColumnValue of hstmt2 9 to vResultSQL[iRow][8]
                    Increment iRow
                End
            Until (SQLResult = 0)

            Send SQLClose of hstmt2
            Send SQLDisconnect of hdbc2

            Send TableData sReportId 0 vResultSQL
        End_Procedure

        Procedure PreviewClick
        End_Procedure
    End_Object

    // RV 03/07/2025: VDF REPORT
    Object oReporte_2_VDF is a cDRReport
        Set psReportName to 'BITACORA2.dr'
        Set pePreviewStyle to C_DRPREVIEW_DESKTOPVIEW

        Procedure OnInitializeReport
            String sReportId sQuery3
            Variant[][] vResultSQL
            Integer iRow
            Handle  hdbc2 hstmt2
            Date    dFechaIni dFechaFin
            String  sCliente
            Integer iExcluirFecha
            Get psReportId  to sReportId
            Get Checked_State of oCheck_Excluir_fecha to iExcluirFecha
            Get Value of oFILTRO to sCliente
            Get Value of oFecha_inicio to dFechaIni
            Get Value of oFecha_Fin to dFechaFin

            If (iExcluirFecha eq 1) Set psFunction of oReporte_2_VDF sReportId 'QuitarFecha' to (SFormat(" return 'S'"))
            If (iExcluirFecha eq 0) Set psFunction of oReporte_2_VDF sReportId 'QuitarFecha' to (SFormat(" return ''"))

            Move 0 to iRow
            Append sQuery3 " SELECT R.CLIENTE, R.DESCRIPCION AS DESC_ISSUE, (D.HH_GG+D.HH_MM) AS TOTAL_HRS, D.DESCRIPCION AS DESC_ACTIVIDAD, CONVERT(VARCHAR(10),DD.FECHA,103) AS FECHA, " ;
                           " D.HH_MM AS HORAS_MM, D.HH_INV AS OTRAS ";
                           " FROM REGISTRO R  ";
                           " INNER JOIN DETALLE D ON D.REGISTRO = R.NUMERO inner join DIA DD ON DD.NUMERO = R.DIA ";
                           " WHERE R.REPORTADO_SN = 'N' AND DD.COMPLETADO_SN = 'N' "
            If (sCliente ne '') Append sQuery3 " AND R.CLIENTE = '" (Replaces("'", sCliente, "''")) "'"
            // CORREGIDO: antes las fechas iban sin comillas
            If ((dFechaIni ne '') and (dFechaFin ne '')) ;
                Append sQuery3 " AND DD.FECHA BETWEEN '" (fSQL_date(dFechaIni)) "' AND '" (fSQL_date(dFechaFin)) "'"
            Append sQuery3 " ORDER BY DD.FECHA ASC, R.CLIENTE ASC "
            SQLFileConnect DIA to hdbc2
            SQLOpen hdbc2 to hstmt2
            SQLExecDirect hstmt2 sQuery3

            Repeat
                SQLFileFetch hstmt2
                If (SQLResult <> 0) Begin
                    Move (ToOEM(hstmt2)) to hstmt2 // TRADUCIMOS CON SIGNOS ESPECIALES
                    Get SQLColumnValue of hstmt2 1 to vResultSQL[iRow][0]
                    Get SQLColumnValue of hstmt2 2 to vResultSQL[iRow][1]
                    Get SQLColumnValue of hstmt2 3 to vResultSQL[iRow][2]
                    Get SQLColumnValue of hstmt2 4 to vResultSQL[iRow][3]
                    Get SQLColumnValue of hstmt2 5 to vResultSQL[iRow][4]
                    Get SQLColumnValue of hstmt2 6 to vResultSQL[iRow][5]
                    Get SQLColumnValue of hstmt2 7 to vResultSQL[iRow][6]
                    Increment iRow
                End
            Until (SQLResult = 0)

            Send SQLClose of hstmt2
            Send SQLDisconnect of hdbc2

            Send TableData sReportId 0 vResultSQL
        End_Procedure

        Procedure PreviewClick
        End_Procedure
    End_Object


    //=========================================================================
    // POPUP: IMPRIMIR PENDIENTES (sin cambios de l¢gica)
    //=========================================================================
    Object oCONTADOR is a dbContainer3d
        Set Size to 72 234
        Set Location to 27 519
        Set Color to clAqua
        Set Popup_State to True

        Object oTextBox1 is a TextBox
            Set Size to 9 66
            Set Location to 10 11
            Set Label to "Imprimir Pendientes"
            Set FontItalics to True
            Set FontWeight to fw_Bold
        End_Object

        Object oCheck_Excluir_fecha is a CheckBox
            Set Size to 10 50
            Set Location to 23 12
            Set Label to 'Excluir Fecha?'
        End_Object

        Object oFecha_inicio is a Form
            Set Size to 13 53
            Set Location to 48 13
            Set Prompt_Button_Mode to True
            Set Prompt_Object to oMonthCalendarPrompt
            Set Border_Style to Border_Normal
            Set Entry_msg to asigfecha
            Procedure asigfecha
                If (Value(Self) eq '') Begin
                    Local Date dfecha
                    Move (fUltFechaPndte()) to dfecha
                    Set Value item 0 to dfecha
                End
            End_Procedure
        End_Object

        Object oFecha_Fin is a Form
            Set Size to 13 53
            Set Location to 48 75
            Set Prompt_Button_Mode to True
            Set Prompt_Object to oMonthCalendarPrompt
            Set Border_Style to Border_Normal
            Set Entry_msg to asigfecha
            Procedure asigfecha
                If (Value(Self) eq '') Begin
                    Local Date dDate
                    Sysdate dDate
                    Set Value item 0 to dDate
                End
            End_Procedure
        End_Object

        Object oButton1 is a Button
            Set Size to 32 43
            Set Location to 17 134
            Set Label to "Obtener Detalle PENDIENTES"
            Set Bitmap to 'print2.BMP'
            Procedure OnClick
                Send RunReport of oReporte_2_VDF
            End_Procedure
        End_Object

        Object oCANCEL is a Button
            Set Size to 32 43
            Set Location to 17 180
            Set Label to 'oButton2'
            Set Bitmap to 'Cancel.bmp'
            Procedure OnClick
                Send Msg_Exit to oCONTADOR
            End_Procedure
        End_Object
    End_Object

    // Filtro por cliente (oculto, se conserva)
    Object oFILTRO is a Form
        Set Size to 13 100
        Set Location to 348 502
        Set Label to 'filtro'
        Set Capslock_State to True
        Set Border_Style to Border_Normal
        Set Label_Col_Offset to 2
        Set Label_Justification_Mode to JMode_Right
        Set Exit_msg to Salida
        Set Visible_State to False
        Procedure Salida
            Set ps_Cliente to (Value(Self))
            Send Rebuild_Constraints to oDIA_DD
            Send Rebuild_Constraints to oREGISTRO_DD
            Send Beginning_of_Data to GRID_DIA
            Send Beginning_of_Data to GRID_REGISTRO
        End_Procedure
    End_Object


    //=========================================================================
    // REFRESCO DE PANELES
    //=========================================================================
    Procedure RefrescarDia
        Boolean bRefrescando
        Get pbRefrescando to bRefrescando
        If (bRefrescando) Procedure_Return
        Set pbRefrescando to True
        Send ActualizarDia of oPanelDia False
        Set pbRefrescando to False
    End_Procedure

    Procedure RefrescarPeriodo
        Boolean bRefrescando
        Get pbRefrescando to bRefrescando
        If (bRefrescando) Procedure_Return
        Set pbRefrescando to True
        Send ActualizarPeriodo of oPanelPeriodo
        Set pbRefrescando to False
    End_Procedure

    // Despu‚s de guardar/borrar o cambiar de per¡odo: recalcula todo
    Procedure RefrescarTodo
        Boolean bRefrescando
        Send RefrescarPeriodo
        Get pbRefrescando to bRefrescando
        If (bRefrescando) Procedure_Return
        Set pbRefrescando to True
        Send ActualizarDia of oPanelDia True
        Set pbRefrescando to False
    End_Procedure

Cd_End_Object
