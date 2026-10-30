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
Use cProgressBar.pkg 
Use MonthCalendarPrompt.dg
Use dfEnChk.pkg 
Use cDbTextEdit.pkg
Use dfLine.pkg
Use cDRReport.pkg

Deferred_View Activate_REGISTROS2 for ; 
Object REGISTROS2 is a dbView
    Property Integer pI_Opcion         Public 0 
    Property Integer pI_Opcion2        Public 0 
    Property String  ps_Cliente        Public ''
    
    Set Border_Style to Border_Thick
    Set Size to 450 820
    Set Location to 2 2
    Set Label to "SISTEMA DE REGISTRO DE ACTIVIDADES"
    Set Color to 16772313

    Procedure Activate 
        Clear PERIODO
        Move 'N' to PERIODO.LIQUIDADO_SN
        Find GE PERIODO by Index.5
        If ((Found) and (PERIODO.LIQUIDADO_SN EQ 'N')) Begin
            Send Request_Assign to oPERIODO_DD PERIODO.File_Number
        End
        Forward Send Activate
    End_Procedure
    
//    Function fUltFechaPndte Global Returns Date
//        Local Handle htabla hEjecucion 
//        Local String sQ
//        Local Date dFecha 
//        Move '' to sQ
//        Append sQ " SELECT TOP 1 (CONVERT(VARCHAR,FECHA,103)) FROM DIA WHERE COMPLETADO_SN = 'N' AND FECHA <> '17530101' ORDER BY FECHA ASC" 
//        SQLFileConnect DIA to htabla
//        SQLOpen htabla to hEjecucion
//        SQLExecDirect hEjecucion sQ
//        Repeat
//           SQLFileFetch hEjecucion
//           If (SQLResult) Begin
//              Get SQLColumnValue of hEjecucion   1 to dFecha
//           End
//        Until (not(SQLResult))
//        SQLClose hEjecucion
//        SQLDisconnect htabla
//        Function_Return dFecha
//    End_Function
    
    Open CONFIG  

    Object oPERIODO_DD is a PERIODO_DataDictionary
        Function Validate_Delete Returns Integer
            Local Integer iReturn
            Forward Get Validate_Delete to iReturn
            If (iReturn eq 0) Begin
                Local Handle htabla hEjecucion 
                Local String sQ
                Local Integer iCount
                Move '' to sQ
                Append sQ " SELECT COUNT(*) FROM DIA WHERE PERIODO = '" (Trim(PERIODO.CLAVE)) "'  "
                SQLFileConnect DIA to htabla
                SQLOpen htabla to hEjecucion
                SQLExecDirect hEjecucion sQ
                Repeat
                   SQLFileFetch hEjecucion
                   If (SQLResult) Begin
                      Get SQLColumnValue of hEjecucion   1 to iCount
                   End
                Until (not(SQLResult))
                SQLClose hEjecucion
                SQLDisconnect htabla
                If (iCount NE 0) Begin
                    Send Stop_Box 'Existen dias en periodo, imposible eliminar'
                    Function_Return 1
                End
            End
        End_Function
    End_Object
    
    Object oDIA_DD is a DIA_DataDictionary
        Set Constrain_file to PERIODO.File_number
        Set DDO_Server to oPERIODO_DD
        Set pbUseDDSQLFilters to True
        
        Procedure OnConstrain
            Local String sFiltro sCliente
            Local Integer iOpcion
            Move " " to sFiltro
            Get pI_Opcion to iOpcion
            Get ps_Cliente to sCliente
            Move (Trim(sCliente)) to sCliente
            If iOpcion EQ 0 Append  sFiltro  "  COMPLETADO_SN = 'N'"
            If iOpcion EQ 1 Append  sFiltro  "  COMPLETADO_SN = 'S'"
            If (sCliente ne '') Append  sFiltro  "  AND NUMERO IN (SELECT DIA FROM REGISTRO WHERE CLIENTE = '" sCliente "' AND REPORTADO_SN = 'N')"
            Set psSQLFilter to sFiltro 
        End_Procedure
        
        Procedure Relate_Main_File
            Forward Send Relate_Main_File 
            Local String sQ 
            Local Handle hdbc69 hstmt69
            Local Number nTotalMM nTotalGG nPromedioDia
            Move '' to sQ
            Move 0  to nTotalMM
            Move 0  to nTotalGG
            Append sQ " SELECT SUM(TOTAL_HHMM), SUM(TOTAL_HHGG) FROM DIA WHERE PERIODO = '" PERIODO.CLAVE "'"
            SQLFileConnect DIA to hdbc69
            SQLOpen hdbc69 to hstmt69
            SQLExecDirect hstmt69 sQ
            Repeat
               SQLFileFetch hstmt69
               If (SQLResult) Begin
                  Get SQLColumnValue of hstmt69   1 to nTotalMM
                  Get SQLColumnValue of hstmt69   2 to nTotalGG
               End
            Until (not(SQLResult))
            SQLClose hstmt69
            SQLDisconnect hdbc69
            Move '' to sQ
            Move 0  to nPromedioDia
            Append sQ " SELECT AVG(TOTAL_HHMM) FROM DIA WHERE PERIODO = '" PERIODO.CLAVE "'"
            SQLFileConnect DIA to hdbc69
            SQLOpen hdbc69 to hstmt69
            SQLExecDirect hstmt69 sQ
            Repeat
               SQLFileFetch hstmt69
               If (SQLResult) Begin
                  Get SQLColumnValue of hstmt69   1 to nPromedioDia
               End
            Until (not(SQLResult))
            SQLClose hstmt69
            SQLDisconnect hdbc69
            Set Value of TOTA_HMM_MES to nTotalMM
            Set Value of TOTA_HGG_MES to nTotalGG
            Set Value of TOTA_HMM_MES_PENDIENTE to (66-nTotalMM)
            Set Value of PROMEDIO_DIARIO to nPromedioDia
            Set Value of TOTAL_LIQUIDO to ((nTotalMM*71.25)+(nTotalGG*47.5)) 
            Set Value of TOTAL_Q to ((nTotalMM*75)+(nTotalGG*50)) 
            Set Value of TOTAL_IMPUESTO to (((nTotalMM*75)+(nTotalGG*50)) *0.05)
            Set Value of TOTAL_META to 5000
            Set Value of TOTAL_PENDIENTE to (5000-((nTotalMM*75)+(nTotalGG*50))) 
            Set Value of PENDIENTE_DIARIO to (DIA.TOTAL_HHMM-6.66)
            If (nPromedioDia < 6) Set Color of PROMEDIO_DIARIO to clRed 
            If (nPromedioDia >= 6) Set Color of PROMEDIO_DIARIO to clLime 
        End_Procedure
    End_Object

    Object oREGISTRO_DD is a REGISTRO_DataDictionary
        Set DDO_Server to oDIA_DD
        Set Constrain_file to DIA.File_number
        Set pbUseDDSQLFilters to True
        Procedure OnConstrain
            Local String sFiltro sCliente
            Local Integer iOpcion
            Move " " to sFiltro
            Get pI_Opcion2 to iOpcion
            Get ps_Cliente to sCliente
            Move (Trim(sCliente)) to sCliente
            If iOpcion EQ 0 Append  sFiltro  "  REPORTADO_SN = 'N'"
            If iOpcion EQ 1 Append  sFiltro  "  REPORTADO_SN = 'S'"
            If (sCliente ne '') Append sFiltro " AND CLIENTE = '" sCliente "'"
            Set psSQLFilter to sFiltro 
        End_Procedure
        Function Validate_Delete Returns Integer
            Local Integer iReturn iConfirm
            Forward Get Validate_Delete to iReturn
            If (iReturn eq 0) Begin
                Local Handle htabla hEjecucion 
                Local String sQ
                Local Integer iCount
                Move '' to sQ
                Append sQ " SELECT COUNT(*) FROM DETALLE WHERE REGISTRO = " REGISTRO.NUMERO
                SQLFileConnect DIA to htabla
                SQLOpen htabla to hEjecucion
                SQLExecDirect hEjecucion sQ
                Repeat
                   SQLFileFetch hEjecucion
                   If (SQLResult) Begin
                      Get SQLColumnValue of hEjecucion   1 to iCount
                   End
                Until (not(SQLResult))
                SQLClose hEjecucion
                SQLDisconnect htabla
                If (iCount NE 0) Begin
                    Get Confirm 'Existen detalles en registro, ¨Desea eliminar?' to iConfirm
                    If (iConfirm eq 1) Function_Return 1
                End
            End
        End_Function
    End_Object

    Object oDETALLE_DD is a DETALLE_DataDictionary
        Set Constrain_file to REGISTRO.File_number
        Set DDO_Server to oREGISTRO_DD
    End_Object

    Set Main_DD to oPERIODO_DD
    Set Server to oPERIODO_DD

    // --- DISE¥O DE LA VISTA ---

    // 1. AREA DE PERIODO (SUPERIOR)
    Object oGroupPeriodo is a Group
        Set Size to 35 800
        Set Location to 5 5
        Set Label to "Periodo de Trabajo"

        Object oPERIODO_CLAVE is a dbForm
            Entry_Item PERIODO.CLAVE
            Set Location to 12 50
            Set Size to 13 60
            Set Label to "CLAVE:"
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object oPERIODO_FECHA_INICIO is a dbForm
            Entry_Item PERIODO.FECHA_INICIO
            Set Location to 12 180
            Set Size to 13 66
            Set Label to "INICIO:"
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object oPERIODO_FECHA_FIN is a dbForm
            Entry_Item PERIODO.FECHA_FIN
            Set Location to 12 300
            Set Size to 13 66
            Set Label to "FIN:"
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object oPERIODO_LIQUIDADO_SN is a dbCheckBox
            Entry_Item PERIODO.LIQUIDADO_SN
            Set Location to 13 400
            Set Size to 10 70
            Set Label to "LIQUIDADO"
        End_Object
    End_Object

    // 2. COLUMNA IZQUIERDA (LISTA DE DIAS)
    Object oGroupListaDias is a Group
        Set Size to 300 180
        Set Location to 45 5
        Set Label to "1. Seleccione D¡a"

        Object oRadioGroup2 is a RadioGroup
            Set Location to 12 5
            Set Size to 45 170
            Set Label to 'Filtro Dia'
            Object oRadio1 is a Radio
                Set Label to "Pendientes"
                Set Size to 10 60
                Set Location to 12 5
            End_Object
            Object oRadio2 is a Radio
                Set Label to "Liquidados"
                Set Size to 10 60
                Set Location to 25 5
            End_Object
            Object oRadio3 is a Radio
                Set Label to "Todos"
                Set Size to 10 40
                Set Location to 12 80
            End_Object
            Procedure Notify_Select_State Integer iToItem Integer iFromItem
                Set pI_Opcion to iToItem
                Send OnConstrain of oDIA_DD
                Send Beginning_of_Data to GRID_DIA
            End_Procedure
        End_Object

        Object GRID_DIA is a dbGrid
            Set Server to oDIA_DD
            Set Size to 230 170
            Set Location to 60 5
            Set Main_File to DIA.File_Number
            Begin_Row
                Entry_Item DIA.NOMBRE
                Entry_Item DIA.FECHA
                Entry_Item DIA.TOTAL_HHMM
            End_Row
            Set Form_Width 0 to 45
            Set Header_Label 0 to "D¡a"
            Set Form_Width 1 to 85
            Set Header_Label 1 to "Fecha"
            Set Form_Width 2 to 35
            Set Header_Label 2 to "Hrs"
            Set CurrentCellColor to 4227327
            Set CurrentRowColor to 16776960
        End_Object
    End_Object

    // 3. COLUMNA DERECHA (ACTIVIDADES Y DETALLES)
    Object oGroupWorkArea is a Group
        Set Size to 300 615
        Set Location to 45 190
        Set Label to "2. Registro de Actividades"

        Object oRadioGroup_2 is a RadioGroup
            Set Location to 10 5
            Set Size to 25 300
            Set Label to 'Filtro Actividad'
            Object oRadio1 is a Radio
                Set Label to "Pendientes"
                Set Size to 10 60
                Set Location to 10 5
            End_Object
            Object oRadio2 is a Radio
                Set Label to "Liquidados"
                Set Size to 10 60
                Set Location to 10 100
            End_Object
            Object oRadio3 is a Radio
                Set Label to "Todos"
                Set Size to 10 50
                Set Location to 10 200
            End_Object
            Procedure Notify_Select_State Integer iToItem Integer iFromItem
                Set pI_Opcion2 to iToItem
                Send OnConstrain of oREGISTRO_DD
                Send Beginning_of_Data to GRID_REGISTRO
            End_Procedure
        End_Object

        Object GRID_REGISTRO is a dbGrid
            Set Server to oREGISTRO_DD
            Set Size to 90 605
            Set Location to 40 5
            Set Main_File to REGISTRO.File_Number
            Begin_Row
                Entry_Item REGISTRO.CLIENTE
                Entry_Item REGISTRO.DESCRIPCION
                Entry_Item REGISTRO.HH_MM
            End_Row
            Set Form_Width 0 to 80
            Set Header_Label 0 to "CLIENTE"
            Set Form_Width 1 to 480
            Set Header_Label 1 to "ASUNTO / DESCRIPCION"
            Set Form_Width 2 to 40
            Set Header_Label 2 to "HHM"
            Set CurrentCellColor to 4227327
            Set CurrentRowColor to 16776960
            Procedure Entering
                Forward Send Entering
                Send Request_Save to oDIA_DD
            End_Procedure
        End_Object

        Object GRID_DETALLE is a dbGrid
            Set Server to oDETALLE_DD
            Set Size to 80 605
            Set Location to 135 5
            Set Main_File to DETALLE.File_Number
            Begin_Row
                Entry_Item DETALLE.DESCRIPCION
                Entry_Item DETALLE.HH_MM
            End_Row
            Set Form_Width 0 to 560
            Set Header_Label 0 to "DESGLOSE DE ACTIVIDAD"
            Set Form_Width 1 to 40
            Set Header_Label 1 to "HHM"
            Set CurrentCellColor to 4227327
            Set CurrentRowColor to 16776960
            Procedure Entering
                Forward Send Entering
                Send Request_Save to oREGISTRO_DD
            End_Procedure
        End_Object

        Object oGroupTimeEntry is a Group
            Set Size to 35 605
            Set Location to 220 5
            Set Label to "Entrada de Horas"

            Object oDETALLE_H_INICIO is a dbForm
                Entry_Item DETALLE.H_INICIO
                Set Server to oDETALLE_DD
                Set Location to 14 50
                Set Size to 13 45
                Set Label to "INICIO:"
                Set Form_Datatype to Mask_Time
                Set Label_Justification_Mode to JMode_Right
            End_Object

            Object oDETALLE_H_FIN is a dbForm
                Entry_Item DETALLE.H_FIN
                Set Server to oDETALLE_DD
                Set Location to 14 140
                Set Size to 13 45
                Set Label to "FIN:"
                Set Form_Datatype to Mask_Time
                Set Label_Justification_Mode to JMode_Right
            End_Object

            Object oDETALLE_HH_INV is a dbForm
                Entry_Item DETALLE.HH_INV
                Set Server to oDETALLE_DD
                Set Location to 14 230
                Set Size to 13 40
                Set Label to "HGG:"
                Set Label_Justification_Mode to JMode_Right
            End_Object

            Object oBtnSave is a Button
                Set Size to 14 60
                Set Location to 13 535
                Set Label to "Guardar"
                Procedure OnClick
                    Send Request_Save of oDETALLE_DD
                End_Procedure
            End_Object
        End_Object
        
        Object oDIA_TOTAL_HHMM_SHOW is a dbForm
            Entry_Item DIA.TOTAL_HHMM
            Set Label to "TOTAL DÖA:"
            Set Location to 270 100
            Set Size to 13 50
            Set Entry_State to False
            Set Label_Justification_Mode to JMode_Right
        End_Object
    End_Object

    // 4. AREA DE DASHBOARD (INFERIOR)
    Object oGroupDashboard is a Group
        Set Size to 75 800
        Set Location to 350 5
        Set Label to "Resumen y Estad¡sticas"

        Object TOTA_HMM_MES is a dbForm
            Set Size to 13 60
            Set Location to 15 100
            Set Label to "HH MM Mes:"
            Set Entry_State to False
            Set Color to 16776960
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object TOTA_HMM_MES_PENDIENTE is a dbForm
            Set Size to 13 60
            Set Location to 32 100
            Set Label to "Meta Faltante:"
            Set Entry_State to False
            Set Color to 16776960
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object PROMEDIO_DIARIO is a dbForm
            Set Size to 13 60
            Set Location to 15 250
            Set Label to "Promedio/D¡a:"
            Set Entry_State to False
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object TOTAL_Q is a dbForm
            Set Size to 13 80
            Set Location to 15 420
            Set Label to "Generado Q:"
            Set Entry_State to False
            Set Color to 8454016
            Set Numeric_Mask 0 to 8 2 ',*'
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object TOTAL_LIQUIDO is a dbForm
            Set Size to 13 80
            Set Location to 32 420
            Set Label to "L¡quido:"
            Set Entry_State to False
            Set Color to 65280
            Set Numeric_Mask 0 to 8 2 ',*'
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object TOTAL_PENDIENTE is a dbForm
            Set Size to 13 80
            Set Location to 15 620
            Set Label to "Pendiente Meta:"
            Set Entry_State to False
            Set Numeric_Mask 0 to 8 2 ',*'
            Set Label_Justification_Mode to JMode_Right
        End_Object
        
        Object oImprimir_Main is a Button
            Set Size to 30 70
            Set Location to 15 720
            Set Label to "IMPRIMIR"
            Procedure OnClick
                Send RunReport of oReporte_VDF
            End_Procedure
        End_Object
    End_Object

    // --- REPORTES Y CONTENEDORES AUXILIARES ---

    Object oReporte_VDF is a cDRReport
        Set psReportName to 'BITACORA.dr'
        Procedure OnInitializeReport 
            String sReportId sUsuario sQuery3 sTemp sEmpresa
            Variant[][] vResultSQL 
            Integer iRow iFicha
            Handle hdbc2 hstmt2
            Get psReportId to sReportId
            Move 0 to iRow
            Append sQuery3 " SELECT D.NOMBRE, (CONVERT(varchar(10), D.FECHA, 103)), R.CLIENTE, R.DESCRIPCION, R.HH_MM, R.HH_GG, DT.DESCRIPCION, DT.HH_MM, DT.HH_INV  "
            Append sQuery3 " FROM REGISTRO R " 
            Append sQuery3 " INNER JOIN DIA D ON D.NUMERO = R.DIA INNER JOIN DETALLE DT ON DT.REGISTRO = R.NUMERO " 
            Append sQuery3 " WHERE 1 = 1 AND D.NUMERO = " DIA.NUMERO " ORDER BY CLIENTE ASC " 
            SQLFileConnect DIA to hdbc2
            SQLOpen hdbc2 to hstmt2
            SQLExecDirect hstmt2 sQuery3 
            Repeat
                SQLFileFetch hstmt2
                If (SQLResult <> 0) Begin
                    Get SQLColumnValue of hstmt2 1 to vResultSQL[iRow][0] 
                    Get SQLColumnValue of hstmt2 2 to vResultSQL[iRow][1] 
                    Get SQLColumnValue of hstmt2 3 to vResultSQL[iRow][2] 
                    Get SQLColumnValue of hstmt2 4 to vResultSQL[iRow][3] 
                    Get SQLColumnValue of hstmt2 5 to vResultSQL[iRow][4] 
                    Get SQLColumnValue of hstmt2 6 to vResultSQL[iRow][5] 
                    Get SQLColumnValue of hstmt2 7 to vResultSQL[iRow][6] 
                    Get SQLColumnValue of hstmt2 8 to vResultSQL[iRow][7] 
                    Get SQLColumnValue of hstmt2 9 to vResultSQL[iRow][8] 
                End
                Increment iRow
            Until (SQLResult = 0)  
            Send SQLClose of hstmt2
            Send SQLDisconnect of hdbc2
            Send TableData sReportId 0 vResultSQL
        End_Procedure
    End_Object

    Object oReporte_2_VDF is a cDRReport
        Set psReportName to 'BITACORA2.dr'
        Set pePreviewStyle to C_DRPREVIEW_DESKTOPVIEW
        Procedure OnInitializeReport 
            String sReportId sQuery3
            Variant[][] vResultSQL 
            Integer iRow iExcluirFecha
            Handle hdbc2 hstmt2
            Date dFechaIni dFechaFin
            String sCliente
            Get psReportId to sReportId
            Get Checked_State of oCheck_Excluir_fecha to iExcluirFecha 
            Get Value of oFILTRO to sCliente
            Get Value of oFecha_inicio to dFechaIni
            Get Value of oFecha_Fin to dFechaFin
            If (iExcluirFecha eq 1) Set psFunction of oReporte_2_VDF sReportId 'QuitarFecha' to "return 'S'"
            If (iExcluirFecha eq 0) Set psFunction of oReporte_2_VDF sReportId 'QuitarFecha' to "return ''"
            Move 0 to iRow
            Append sQuery3 " SELECT R.CLIENTE, R.DESCRIPCION AS DESC_ISSUE, (D.HH_GG+D.HH_MM) AS TOTAL_HRS, D.DESCRIPCION AS DESC_ACTIVIDAD, CONVERT(VARCHAR(10),DD.FECHA,103) AS FECHA, " 
            Append sQuery3 " D.HH_MM AS HORAS_MM, D.HH_INV AS OTRAS "
            Append sQuery3 " FROM REGISTRO R  " 
            Append sQuery3 " INNER JOIN DETALLE D ON D.REGISTRO = R.NUMERO inner join DIA DD ON DD.NUMERO = R.DIA "
            Append sQuery3 " WHERE R.REPORTADO_SN = 'N' AND DD.COMPLETADO_SN = 'N' "
            If (sCliente ne '') Append sQuery3 " AND CLIENTE = '" sCliente "'" 
            Append sQuery3 " ORDER BY DD.FECHA ASC, CLIENTE ASC "
            SQLFileConnect DIA to hdbc2
            SQLOpen hdbc2 to hstmt2
            SQLExecDirect hstmt2 sQuery3 
            Repeat
                SQLFileFetch hstmt2
                If (SQLResult <> 0) Begin
                    Get SQLColumnValue of hstmt2 1 to vResultSQL[iRow][0] 
                    Get SQLColumnValue of hstmt2 2 to vResultSQL[iRow][1] 
                    Get SQLColumnValue of hstmt2 3 to vResultSQL[iRow][2] 
                    Get SQLColumnValue of hstmt2 4 to vResultSQL[iRow][3] 
                    Get SQLColumnValue of hstmt2 5 to vResultSQL[iRow][4] 
                    Get SQLColumnValue of hstmt2 6 to vResultSQL[iRow][5] 
                    Get SQLColumnValue of hstmt2 7 to vResultSQL[iRow][6] 
                End
                Increment iRow
            Until (SQLResult = 0)  
            Send SQLClose of hstmt2
            Send SQLDisconnect of hdbc2
            Send TableData sReportId 0 vResultSQL
        End_Procedure
    End_Object

    Object oCONTADOR is a dbContainer3d
        Set Size to 72 234
        Set Location to 100 250
        Set Color to clAqua
        Set Popup_State to True 

        Object oFecha_inicio is a Form
            Set Size to 13 53
            Set Location to 48 13
            Set Prompt_Button_Mode to True 
            Set Prompt_Object to oMonthCalendarPrompt
            Procedure asigfecha
                If (Value(Self) eq '') Begin
                    Date dfecha 
                    Get fUltFechaPndte to dfecha
                    Set Value item 0 to dfecha
                End
            End_Procedure
            Set Entry_msg to asigfecha
        End_Object

        Object oFecha_Fin is a Form
            Set Size to 13 53
            Set Location to 48 75
            Set Prompt_Button_Mode to True 
            Set Prompt_Object to oMonthCalendarPrompt
            Procedure asigfecha
                If (Value(Self) eq '') Begin
                    Date dDate 
                    Sysdate dDate
                    Set Value item 0 to dDate
                End
            End_Procedure
            Set Entry_msg to asigfecha
        End_Object

        Object oButtonPrint2 is a Button
            Set Size to 32 43
            Set Location to 17 134
            Set Label to "Print"
            Procedure OnClick
                Send RunReport of oReporte_2_VDF
            End_Procedure
        End_Object

        Object oCANCEL is a Button
            Set Size to 32 43
            Set Location to 17 180
            Set Label to "Cerrar"
            Procedure OnClick
                Send Msg_Exit to oCONTADOR
            End_Procedure
        End_Object

        Object oCheck_Excluir_fecha is a CheckBox
            Set Size to 10 50
            Set Location to 23 12
            Set Label to 'Excluir Fecha?'
        End_Object

        Object oTextBox1 is a TextBox
            Set Size to 9 66
            Set Location to 10 11
            Set Label to "Imprimir Pendientes"
        End_Object
    End_Object

    Object oFILTRO is a Form
        Set Size to 13 100
        Set Location to 325 200
        Set Label to "Filtro Cliente:"
        Set Capslock_State to True 
        Set Label_Justification_Mode to JMode_Right
        Procedure Salida
            Set ps_Cliente to (Value(Self)) 
            Send OnConstrain to oDIA_DD
            Send OnConstrain to oREGISTRO_DD
            Send Beginning_of_Data to GRID_DIA 
            Send Beginning_of_Data to GRID_REGISTRO
        End_Procedure
        Set Exit_msg to Salida
    End_Object

Cd_End_Object