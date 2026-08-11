Use Windows.pkg
Use DFClient.pkg
Use REGISTRO.dd
Use DETALLE.dd
Use DIA.dd
Use PERIODO.dd
Use DFEntry.pkg
Use cTextEdit.pkg
Use dfTable.pkg
Use Windows.pkg
Use DFTimer.pkg
Use cProgressBar.pkg //RV
Use MonthCalendarPrompt.dg
Use dfEnChk.pkg
Use cDbTextEdit.pkg


Deferred_View Activate_REGISTROS for ; 
Object REGISTROS is a dbView
    Property Integer pI_Opcion         Public 0 
    Property Integer pI_Opcion2         Public 0 
    Property String  ps_Cliente         Public ''
    
    Procedure Activate 
        Clear PERIODO
        Move 'N' to PERIODO.LIQUIDADO_SN
        Find GE PERIODO by Index.5
        If ((Found) and (PERIODO.LIQUIDADO_SN EQ 'N')) Begin
            Send Request_Assign to oPERIODO_DD PERIODO.File_Number
        End
        Forward Send Activate
    End_Procedure
    
    Function fUltFechaPndte Global Returns Date
        Local Handle htabla hEjecucion 
        Local String sQ
        Local Integer iCount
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
        
        Procedure Bloquea_Campos
//            If (DIA.Recnum NE 0 ) Begin
//                Set Column_Shadow_State of (GRID_DIA(Current_Object)) item 0 to True 
//                Set Column_Shadow_State of (GRID_DIA(Current_Object)) item 1 to True 
//            End 
//            If (DIA.Recnum eq 0 ) Begin
//                Set Column_Shadow_State of (GRID_DIA(Current_Object)) item 0 to False 
//                Set Column_Shadow_State of (GRID_DIA(Current_Object)) item 1 to False 
//            End  
        End_Procedure
        
        Function Validate_Delete Returns Integer
            Local Integer iReturn
            Forward Get Validate_Delete to iReturn
            If (iReturn eq 0) Begin
                Local Handle htabla hEjecucion 
                Local String sQ
                Local Integer iCount
                Move '' to sQ
                Append sQ " SELECT COUNT(*) FROM REGISTRO WHERE DIA = " DIA.NUMERO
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
                    Send Stop_Box 'Existen Datos en dia, imposible eliminar'
                    Function_Return 1
                End
            End
        End_Function
        
        Procedure Relate_Main_File
            Forward Send Relate_Main_File 
                Local String sQ 
                Local Handle hdbc69 hstmt69
                Local Number nTotalMM nTotalGG nPromedioDia
                Local Date dSysdate dFechaInicio dFechaFin 
                Sysdate dSysdate
                
                // 01012026
                
                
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
                
                //--------------------- PROMEDIO X DIA 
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
                If (nPromedioDia > 6) Set Color of PROMEDIO_DIARIO to clLime 
                
                If (DIA.RECNUM NE 0) Send Bloquea_Campos 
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
    Set Size to 332 772
    Set Location to 2 2
    Set Label to "REGISTROS"
    Set Color to 16772313

    Object oPERIODO_CLAVE is a dbForm
        Entry_Item PERIODO.CLAVE
        Set Location to 2 112
        Set Size to 13 66
        Set Label to "CLAVE:"
    End_Object

    Object oPERIODO_FECHA_INICIO is a dbForm
        Entry_Item PERIODO.FECHA_INICIO
        Set Shadow_State 0 to True
        Set Location to 2 245
        Set Size to 13 66
        Set Label to "FECHA INICIO:"
        Set Prompt_Button_Mode to True 
        Set Prompt_Object to oMonthCalendarPrompt
        Set Label_Col_Offset to 2
        Set Label_Justification_Mode to JMode_Right
    End_Object

    Object oPERIODO_FECHA_FIN is a dbForm
        Set Shadow_State 0 to True
        Entry_Item PERIODO.FECHA_FIN
        Set Location to 2 377
        Set Size to 13 66
        Set Label to "FECHA FIN:"
        Set Prompt_Button_Mode to True 
        Set Prompt_Object to oMonthCalendarPrompt
        Set Label_Col_Offset to 2
        Set Label_Justification_Mode to JMode_Right
    End_Object

    Object oPERIODO_LIQUIDADO_SN is a dbCheckBox
        Entry_Item PERIODO.LIQUIDADO_SN
        Set Location to 4 480
        Set Size to 10 60
        Set Label to "LIQUIDADO SN"
    End_Object

    Object oDbContainer3d2 is a dbContainer3d
        Set Size to 161 758
        Set Location to 25 11

        Object GRID_DIA is a dbGrid
            Set Server to oDIA_DD
            Set Size to 124 146
            Set Location to 27 6
    
            Begin_Row
                Entry_Item DIA.NOMBRE
                Entry_Item DIA.FECHA
                Entry_Item DIA.COMPLETADO_SN
            End_Row
    
            Set Main_File to DIA.File_Number
    
            Set Form_Width 0 to 57
            Set Header_Label 0 to "DIA"
            Set Column_Combo_State 0 to True
            Set Column_CapsLock_State 0 to True
             
            
            Set Form_Width 1 to 51
            Set Header_Label 1 to "FECHA"
            Set Column_Prompt_Object 1 to oMonthCalendarPrompt
            
            Set Form_Width 2 to 31
            Set Header_Label 2 to "LIQUI?"
            Set Column_Checkbox_State 2 to True
            
            Set CurrentCellColor to 4227327
            Set CurrentRowColor to 16776960
            
            Set Column_Entry_msg item 1 to AsignaFecha
            
            Procedure Salida 
                Set Item_Changed_State item  0 to True 
            End_Procedure

            
            Procedure AsignaFecha
                Local Date dFechaIngresada dSysDate
                Local String sDiaIngresado
                Local Integer iRow
                Sysdate dSysDate
                
                Get Base_Item to iRow
                Get Value item (iRow+1) to dFechaIngresada
                If (Value(Self,iRow+0) ne '') Begin
                    If (dFechaIngresada eq '') Begin
                        Set Value item (iRow+1) to dSysDate
                        Set Item_Changed_State item (iRow+1) to True 
                    End
                End
            End_Procedure
        End_Object
         Object GRID_REGISTRO is a dbGrid
            Set Server to oREGISTRO_DD
            Set Size to 124 248
            Set Location to 27 155
    
            Begin_Row
                Entry_Item REGISTRO.CLIENTE
                Entry_Item REGISTRO.DESCRIPCION
                Entry_Item REGISTRO.REPORTADO_SN
            End_Row
    
            Set Main_File to REGISTRO.File_Number
            Set Form_Width 0 to 47
            Set Header_Label 0 to "CLIENTE"
             Set Column_CapsLock_State 0 to True
            Set Form_Width 1 to 164
            Set Header_Label 1 to "DESCRIPCION"
             Set Column_CapsLock_State 1 to True
            Set Form_Width 2 to 30
            Set Header_Label 2 to "LIQUI?"
            Set Column_Checkbox_State 2 to True
            Set CurrentCellColor to 4227327
            Set CurrentRowColor to 16776960
    
            Procedure Entering
                Forward Send Entering
                Send Request_Save to oDIA_DD
            End_Procedure
        End_Object
        Object GRID_DETALLE is a dbGrid
            Set Size to 49 338
            Set Location to 27 405
            Set CurrentCellColor to 4227327
            Set CurrentRowColor to 16776960
            Set Wrap_State to True 
    
            Begin_Row
                Entry_Item DETALLE.DESCRIPCION
                Entry_Item DETALLE.HH_MM
                Entry_Item DETALLE.HH_GG
                Entry_Item DETALLE.HH_INV
            End_Row
    
            Set Main_File to DETALLE.File_Number
    
            Set Server to oDETALLE_DD
    
            Set Form_Width 0 to 254
            Set Header_Label 0 to "DESCRIPCION"
            Set Form_Width 1 to 25
            Set Header_Label 1 to "MM"
            Set Form_Width 2 to 25
            Set Header_Label 2 to "CAP"
            Set Form_Width 3 to 25
            Set Header_Label 3 to "INV"
    
            Procedure Entering
                Forward Send Entering
                Send Request_Save to oREGISTRO_DD
            End_Procedure
        End_Object

        Object oRadioGroup2 is a RadioGroup
            Set Location to 2 6
            Set Size to 25 157
            Set Label to 'Filtro Dia'
        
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
                Send OnConstrain of oDIA_DD
                Send Beginning_of_Data to GRID_DIA
            End_Procedure
        
            // If you set Current_Radio, you must set it AFTER the
            // radio objects have been created AND AFTER Notify_Select_State has been
            // created. i.e. Set in bottom-code of object at the end!!
        //    Set Current_Radio to 0
        
        End_Object

        Object oRadioGroup_2 is a RadioGroup
            Set Location to 2 172
            Set Size to 25 157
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
                Send OnConstrain of oREGISTRO_DD
                Send Beginning_of_Data to GRID_REGISTRO
            End_Procedure
        
            // If you set Current_Radio, you must set it AFTER the
            // radio objects have been created AND AFTER Notify_Select_State has been
            // created. i.e. Set in bottom-code of object at the end!!
        //    Set Current_Radio to 0
        
        End_Object

        Object oDETALLE_DESCRIPCION is a Edit
            Set Server to oDETALLE_DD
            Set Location to 95 405
            Set Size to 56 339
//            Set Label to "DESCRIPCION:"
        End_Object
        
        Function CalcularDiferenciaHoras Returns String
            String sHoraIni sHoraFin
            Integer iH1 iM1 iS1
            Integer iH2 iM2 iS2
            Integer iTotalSegIni iTotalSegFin iDiffSeg
            Integer iResHrs iResMin
            String sResultado
        
            // 1. Obtener los valores tal cual se ven en pantalla (HH:MM:SS)
            Get Value of oDETALLE_H_INICIO to sHoraIni
            Get Value of oDETALLE_H_FIN    to sHoraFin
        
            // 2. Extraer partes usando Mid (posiciones fijas en HH:MM:SS)
            // Hora: pos 1, largo 2 | Min: pos 4, largo 2 | Seg: pos 7, largo 2
            Move (Mid(sHoraIni, 2, 1)) to iH1
            Move (Mid(sHoraIni, 2, 4)) to iM1
            Move (Mid(sHoraIni, 2, 7)) to iS1
        
            Move (Mid(sHoraFin, 2, 1)) to iH2
            Move (Mid(sHoraFin, 2, 4)) to iM2
            Move (Mid(sHoraFin, 2, 7)) to iS2
        
            // 3. Convertir todo a segundos totales
            Move ( (iH1 * 3600) + (iM1 * 60) + iS1 ) to iTotalSegIni
            Move ( (iH2 * 3600) + (iM2 * 60) + iS2 ) to iTotalSegFin
        
            // 4. Calcular diferencia (Manejo de cambio de d¡a)
            If (iTotalSegFin >= iTotalSegIni) Begin
                Move (iTotalSegFin - iTotalSegIni) to iDiffSeg
            End
            Else Begin
                // Si la hora fin es menor, asumimos que pas¢ a las 00:00 del d¡a siguiente
                Move ( (86400 - iTotalSegIni) + iTotalSegFin ) to iDiffSeg
            End
        
            // 5. Convertir segundos de diferencia a HH y MM
            Move (iDiffSeg / 3600) to iResHrs
            Move ((Mod(iDiffSeg, 3600)) / 60) to iResMin
        
            // 6. Formatear el resultado final HH:MM
            Move (Right("00" + String(iResHrs), 2) + ":" + Right("00" + String(iResMin), 2)) to sResultado
    
            Function_Return sResultado
        End_Procedure

        Object oDETALLE_H_INICIO is a dbForm
            Entry_Item DETALLE.H_INICIO

            Set Server to oDETALLE_DD
            Set Location to 79 445
            Set Size to 13 51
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
            Set Location to 79 527
            Set Size to 13 51
            Set Label to "H FIN:"
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
            Set Form_Datatype to Mask_Time
            Set Exit_msg to salida
            Procedure Salida
                Send Request_Save  of oDETALLE_DD
            End_Procedure
            
        End_Object

        Object TOT_HORA is a dbForm
            Entry_Item (CalcularDiferenciaHoras(Self))
            Set Size to 13 37
            Set Location to 79 620
            Set Label to "TOT HRS:"
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
            
        End_Object
    End_Object

    Object oImprimir is a Button
        Set Size to 23 30
        Set Location to 206 716
        Set Label to 'Print'
        Set Bitmap to 'Print.bmp'
    
        // fires when the button is clicked
        Procedure OnClick
            Send RunReport of oReporte_VDF
        End_Procedure
    
    End_Object
    
    // RV 03/07/2025: VDF REPORT 
     Object oReporte_VDF is a cDRReport
            Set psReportName to 'BITACORA.dr'
            
            Procedure OnInitializeReport 
                // Basic Variables
                String sReportId sUsuario sQuery3 sTemp  sEmpresa
                Variant[][] vResultSQL 
                Integer iRow iFicha
                Handle  hdbc2 hstmt2
                Local Date dFechaIni dFechaFin
                Local String @Empresa @CtroCsto
                Local Integer iNivel
                Get psReportId  to sReportId
                
                // =============================  EJECUCION SQL =====================================
                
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
                    Number iSalarioTotal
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
                    End
                    Increment iRow
                Until (SQLResult = 0)  
                
                // CERRAR SQL ==========================================================================
                Send SQLClose of hstmt2
                Send SQLDisconnect of hdbc2
                
                tDRTableName[] TableNames
                Get RDSTableNames sReportId to TableNames
                
                //Enviar informacion a Tablas
                Send TableData sReportId 0 vResultSQL
                
            End_Procedure
            
            Procedure PreviewClick
            End_Procedure
     End_Object // fin de VDF report
     
      // RV 03/07/2025: VDF REPORT 
     Object oReporte_2_VDF is a cDRReport
            Set psReportName to 'BITACORA2.dr'
            Set pePreviewStyle to C_DRPREVIEW_DESKTOPVIEW
            Procedure OnInitializeReport 
                // Basic Variables
                String sReportId sUsuario sQuery3 sTemp  sEmpresa
                Variant[][] vResultSQL 
                Integer iRow iFicha
                Handle  hdbc2 hstmt2
                Local Date dFechaIni dFechaFin
                Local String @Empresa @CtroCsto @Cliente
                Local Integer iNivel iExcluirFecha
                Get psReportId  to sReportId
                Get Checked_State of oCheck_Excluir_fecha to iExcluirFecha 
                Get Value of oFILTRO to @Cliente
                Get value of oFecha_inicio to dFechaIni
                Get value of oFecha_Fin to dFechaFin
                
                
                If (iExcluirFecha eq 1) Set psFunction of oReporte_2_VDF sReportId 'QuitarFecha' to (SFormat(" return 'S'"))
                If (iExcluirFecha eq 0) Set psFunction of oReporte_2_VDF sReportId 'QuitarFecha' to (SFormat(" return ''"))
                
                
                // =============================  EJECUCION SQL =====================================
                
                Move 0 to iRow
                Append sQuery3 " SELECT R.CLIENTE, R.DESCRIPCION AS DESC_ISSUE, (D.HH_GG+D.HH_MM) AS TOTAL_HRS, D.DESCRIPCION AS DESC_ACTIVIDAD, CONVERT(VARCHAR(10),DD.FECHA,103) AS FECHA, " ;
                               " D.HH_MM AS HORAS_MM, D.HH_INV AS OTRAS ";
                               " FROM REGISTRO R  "; 
                               " INNER JOIN DETALLE D ON D.REGISTRO = R.NUMERO inner join DIA DD ON DD.NUMERO = R.DIA ";
                               " WHERE R.REPORTADO_SN = 'N' AND DD.COMPLETADO_SN = 'N' "
                If (@Cliente ne '') Append sQuery3 " AND CLIENTE = '" @Cliente "'" 
                If (dFechaIni ne '' and dFechaFin ne '') Append sQuery3 " AND FECHA BETWEEN " (fSQL_date(dFechaIni)) " AND " (fSQL_date(dFechaFin)) ""
                Append sQuery3 " ORDER BY DD.FECHA ASC, CLIENTE ASC "
                SQLFileConnect DIA to hdbc2
                SQLOpen hdbc2 to hstmt2
                SQLExecDirect hstmt2 sQuery3 
                
                Repeat
                    SQLFileFetch hstmt2
                    Number iSalarioTotal
                    If (SQLResult <> 0) Begin
                        Move (ToOEM(hstmt2)) to hstmt2 // TRADUCIMOS CON SIGNOS ESPECIALES
                        Get SQLColumnValue of hstmt2 1 to vResultSQL[iRow][0] 
                        Get SQLColumnValue of hstmt2 2 to vResultSQL[iRow][1] 
                        Get SQLColumnValue of hstmt2 3 to vResultSQL[iRow][2] 
                        Get SQLColumnValue of hstmt2 4 to vResultSQL[iRow][3] 
                        Get SQLColumnValue of hstmt2 5 to vResultSQL[iRow][4] 
                        Get SQLColumnValue of hstmt2 6 to vResultSQL[iRow][5] 
                        Get SQLColumnValue of hstmt2 7 to vResultSQL[iRow][6] 
//                        Get SQLColumnValue of hstmt2 8 to vResultSQL[iRow][7] 
//                        Get SQLColumnValue of hstmt2 9 to vResultSQL[iRow][8] 
                    End
                    Increment iRow
                Until (SQLResult = 0)  
                
                // CERRAR SQL ==========================================================================
                Send SQLClose of hstmt2
                Send SQLDisconnect of hdbc2
                
                tDRTableName[] TableNames
                Get RDSTableNames sReportId to TableNames
                
                //Enviar informacion a Tablas
                Send TableData sReportId 0 vResultSQL
                
            End_Procedure
            
            Procedure PreviewClick
            End_Procedure
     End_Object // fin de VDF report

    Object oButton1 is a Button
        Set Size to 14 59
        Set Location to 210 646
        Set Label to 'Obtener Detalle'
    
        // fires when the button is clicked
        Procedure OnClick
            Local Integer iRow
            Local String sDescripcion
            Move 1 to iRow
            //Showln ("Cliente: "+ (TRIM(REGISTRO.CLIENTE))+", Asunto: ("+ (TRIM(REGISTRO.DESCRIPCION)) +" ), Total Horas: " +String(REGISTRO.HH_GG+REGISTRO.HH_MM) )
            // Showln "Actividades Realizadas: "
            
//            Move (TRIM(REGISTRO.DESCRIPCION)) to sDescripcion
            Showln (TRIM(REGISTRO.DESCRIPCION))
            Clear DETALLE
            Move REGISTRO.NUMERO to DETALLE.REGISTRO
            Find ge DETALLE by Index.2
            While (Found and (DETALLE.REGISTRO eq REGISTRO.NUMERO))
                Showln (" "+ (TRIM(DETALLE.DESCRIPCION))+", " )
                Increment iRow
                Find GT DETALLE by Index.2
            Loop
        End_Procedure
    
    End_Object

//Object oButton1 is a Button
//    Set Size to 14 59
//    Set Location to 210 646
//    Set Label to 'Obtener Detalle'
//
//    // fires when the button is clicked
//    Procedure OnClick
//        String sTexto sSaltolinea
//        Number nTotalHoras
//        Integer iCant
//        
//        // Definimos el salto de l¡nea est ndar de Windows (CR+LF)
//        Move (Character(13) + Character(10)) to sSaltolinea
//        
//        // 1. Validamos que haya un registro seleccionado
//        If (not(HasRecord(oREGISTRO_DD))) Procedure_Return
//
//        // 2. Construimos el encabezado
//        Move ("CLIENTE: " + Trim(REGISTRO.CLIENTE)) to sTexto
//        Append sTexto sSaltolinea ("ASUNTO: " + Trim(REGISTRO.DESCRIPCION))
//        
//        Move (REGISTRO.HH_GG + REGISTRO.HH_MM) to nTotalHoras
//        Append sTexto sSaltolinea ("TOTAL HORAS: " + String(nTotalHoras))
//        Append sTexto sSaltolinea "--------------------------------------------" sSaltolinea
//        Append sTexto "ACTIVIDADES REALIZADAS:" sSaltolinea
//
//        // 3. Buscamos los detalles y los acumulamos con saltos de l¡nea
//        Clear DETALLE
//        Move REGISTRO.NUMERO to DETALLE.REGISTRO
//        Find ge DETALLE by Index.2 // Asumiendo que Index.2 es REGISTRO, NUMERO
//        
//        Move 0 to iCant
//        While (Found and DETALLE.REGISTRO = REGISTRO.NUMERO)
//            Increment iCant
//            // A¤adimos cada detalle en una l¡nea nueva con un guion
//            Append sTexto ("  " + String(iCant) + ") " + Trim(DETALLE.DESCRIPCION)) sSaltolinea
//            
//            Find gt DETALLE by Index.2
//        Loop
//
//        // 4. Enviamos el texto final al objeto Edit
//        // Importante: El objeto debe tener Set Wrap_State to True
//        Set Value of oDETALLE_DESCRIPCION to sTexto
//    End_Procedure
//End_Object



    Object oDbContainer3d1 is a dbContainer3d
        Set Size to 68 752
        Set Location to 260 11
        Set Border_Style to Border_Normal

        Object TOTA_HMM_MES is a dbForm
            Set Size to 13 69
            Set Location to 7 98
            Set Label to "Total MM Periodo:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 16776960
            Set Column_Offset to 2 
        End_Object

        Object TOTA_HGG_MES is a dbForm
            Set Size to 13 69
            Set Location to 38 98
            Set Label to "Total HH Capa:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 4227327
            Set Column_Offset to 2 
        End_Object

        Object TOTA_HMM_MES_PENDIENTE is a dbForm
            Set Size to 13 69
            Set Location to 22 98
            Set Label to "Faltante META:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 16776960
            Set Column_Offset to 2 
        End_Object
        
        

        Object PROMEDIO_DIARIO is a dbForm
            Set Size to 13 69
            Set Location to 37 233
            Set Label to "Promedio Diario:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to clLime
            Set Column_Offset to 2 
        End_Object

        Object TOTAL_Q is a dbForm
            Set Size to 13 73
            Set Location to 8 496
            Set Label to "Total Generado:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 8454016
            Set Column_Offset to 2  
            Set Numeric_Mask 0 to 8 2 ',*' 
            Set Form_Justification_Mode to JMode_Center 
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object TOTAL_IMPUESTO is a dbForm
            Set Size to 13 73
            Set Location to 25 496
            Set Label to "Valor Impuestos:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 65535
            Set Column_Offset to 2  
            Set Numeric_Mask 0 to 8 2 ',*' 
            Set Form_Justification_Mode to JMode_Center 
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object TOTAL_LIQUIDO is a dbForm
            Set Size to 13 73
            Set Location to 41 496
            Set Label to "Total Liquido:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 65280
            Set Column_Offset to 2  
            Set Numeric_Mask 0 to 8 2 ',*' 
            Set Form_Justification_Mode to JMode_Center 
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object TOTAL_META is a dbForm
            Set Size to 13 73
            Set Location to 8 629
            Set Label to "Total META:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 8421631
            Set Column_Offset to 2  
            Set Numeric_Mask 0 to 8 2 ',*' 
            Set Form_Justification_Mode to JMode_Center 
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object TOTAL_PENDIENTE is a dbForm
            Set Size to 13 73
            Set Location to 24 629
            Set Label to "Total Pendiente:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to CLWHITE
            Set Column_Offset to 2  
            Set Numeric_Mask 0 to 8 2 ',*' 
            Set Form_Justification_Mode to JMode_Center 
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object PENDIENTE_DIARIO is a dbForm
            Set Size to 13 69
            Set Location to 20 233
            Set Label to "Pendiente Diario:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to clLime
            Set Column_Offset to 2 
        End_Object

        Object oMES_TOTAL_HHINV is a Form
            Set Numeric_Mask item 0 to 8 2 ',*'
            Set Location to 20 347
            Set Size to 13 54
            Set Label to "Cantidad"
            Set Skip_State to True
            Set Color to 4227327
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
        End_Object

        Object oTextBox2 is a TextBox
            Set Size to 9 35
            Set Location to 11 314
            Set Label to 'P‚rdida/Inversi¢n Periodo:'
            Set FontWeight to fw_Bold
            Set FontItalics to True
        End_Object

        Object oMESVLR_HHINV is a Form
            Set Numeric_Mask item 0 to 8 2 ',*'
            Set Location to 35 347
            Set Size to 13 54
            Set Label to "Valor"
            Set Skip_State to True
            Set Color to 4227327
            Set Label_Col_Offset to 2
            Set Label_Justification_Mode to JMode_Right
        End_Object
    End_Object

    Object oRadioGroup1 is a RadioGroup
        Set Location to 201 485
        Set Size to 40 77
        Set Label to 'Orden de Fecha DIA'
        Set Color to 16772313
    
        Object oRadio1 is a Radio
            Set Label to "Descendente"
            Set Size to 10 61
            Set Location to 10 5
            Set Color to 16772313
        End_Object
    
        Object oRadio2 is a Radio
            Set Color to 16772313
            Set Label to "Ascendente"
            Set Size to 10 61
            Set Location to 25 5
        End_Object
    
    
        Procedure Notify_Select_State Integer iToItem Integer iFromItem
            Forward Send Notify_Select_State iToItem iFromItem
            If (iToItem eq 0) Set Ordering of GRID_DIA to 3 //Index3 fecha
            If (iToItem eq 1) Set Ordering of GRID_DIA to 1 
            Send Beginning_of_Data to GRID_DIA
        End_Procedure
    
        // If you set Current_Radio, you must set it AFTER the
        // radio objects have been created AND AFTER Notify_Select_State has been
        // created. i.e. Set in bottom-code of object at the end!!
    //    Set Current_Radio to 0
    
    End_Object

    Object oDbContainer3d3 is a dbContainer3d
        Set Size to 64 464
        Set Location to 191 12
        Set Border_Style to Border_Normal

        Object oDbGroupDIA is a dbGroup
            Set Size to 46 102
            Set Location to 8 348
            Set Label to 'Total Actividad'

            Object oREGISTRO_HH_MM is a dbForm
                Entry_Item REGISTRO.HH_MM
        
                Set Server to oREGISTRO_DD
                Set Location to 11 49
                Set Size to 13 42
                Set Label to "HH MM:"
                Set Entry_State to False
                Set Skip_State to True
                Set Color to 16776960
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object
            Object oREGISTRO_HH_GG is a dbForm
                Entry_Item REGISTRO.HH_GG
        
                Set Server to oREGISTRO_DD
                Set Location to 26 49
                Set Size to 13 42
                Set Label to "HH GG:"
                Set Entry_State to False
                Set Skip_State to True
                Set Color to 4227327
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object
        End_Object

        Object oDbGroupDIA is a dbGroup
            Set Size to 56 319
            Set Location to 2 18
            Set Label to 'Total Dia'
            
             Function SUMA_INV Returns Number
                Local Handle htabla hEjecucion 
                Local String sQ
                lOCAL Number nValor nValor2
                Move '' to sQ
                Append sQ " SELECT SUM(D.HH_INV) FROM DETALLE D INNER JOIN REGISTRO R ON R.NUMERO = D.REGISTRO INNER JOIN DIA DA ON DA.NUMERO = R.DIA  WHERE DA.PERIODO = '" PERIODO.CLAVE "'"
                SQLFileConnect DIA to htabla
                SQLOpen htabla to hEjecucion
                SQLExecDirect hEjecucion sQ
                Repeat
                   SQLFileFetch hEjecucion
                   If (SQLResult) Begin
                      Get SQLColumnValue of hEjecucion   1 to nValor2
                   End
                Until (not(SQLResult))
                SQLClose hEjecucion
                SQLDisconnect htabla
                Set Value of oMES_TOTAL_HHINV to nValor2
                Set Value of oMESVLR_HHINV to (nValor2*75)
                
                
                Move '' to sQ
                Append sQ " SELECT SUM(D.HH_INV) FROM DETALLE D INNER JOIN REGISTRO R ON R.NUMERO = D.REGISTRO INNER JOIN DIA DA ON DA.NUMERO = R.DIA  WHERE DA.NUMERO = " DIA.NUMERO 
                SQLFileConnect DIA to htabla
                SQLOpen htabla to hEjecucion
                SQLExecDirect hEjecucion sQ
                Repeat
                   SQLFileFetch hEjecucion
                   If (SQLResult) Begin
                      Get SQLColumnValue of hEjecucion   1 to nValor
                   End
                Until (not(SQLResult))
                SQLClose hEjecucion
                SQLDisconnect htabla
                
                Function_Return nValor
            End_Function

            Object oDIA_TOTAL_HHMM is a dbForm
                Entry_Item DIA.TOTAL_HHMM
                Set Numeric_Mask item 0 to 8 2 ',*'
                Set Location to 8 73
                Set Size to 13 50
                Set Label to "HH MM:"
                Set Skip_State to True
                Set Color to 16776960
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object
            Object oDIA_TOTAL_HHGG is a dbForm
                Entry_Item DIA.TOTAL_HHGG
                Set Numeric_Mask item 0 to 8 2 ',*'
                Set Location to 23 73
                Set Size to 13 50
                Set Label to "HH GG:"
                Set Skip_State to True
                Set Color to 4227327
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object
            Object TOTAL_DIA is a dbForm
                Entry_Item (DIA.TOTAL_HHGG+DIA.TOTAL_HHMM+(SUMA_INV(Self)))
                Set Numeric_Mask item 0 to 8 2 ',*'
                Set Size to 13 75
                Set Location to 20 228
                Set Label to "TOTAL DIA:"
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object
            
           

            Object oDIA_TOTAL_HHINV is a dbForm
                Entry_Item (SUMA_INV(Self))
                Set Numeric_Mask item 0 to 8 2 ',*'
                Set Location to 38 73
                Set Size to 13 50
                Set Label to "HH INV:"
                Set Skip_State to True
                Set Color to 4227327
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object

            Object oDIA_TOTAL_HHMM is a dbForm
                Entry_Item (DIA.TOTAL_HHMM*75)
                Set Numeric_Mask item 0 to 8 2 ',*'
                Set Location to 8 125
                Set Size to 13 45
                Set Skip_State to True
                Set Color to 16776960
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object
            Object oDIA_TOTAL_HHGG is a dbForm
                Entry_Item (DIA.TOTAL_HHGG*50)
                Set Numeric_Mask item 0 to 8 2 ',*'
                Set Location to 23 125
                Set Size to 13 45
                Set Skip_State to True
                Set Color to 4227327
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object
            Object oDIA_TOTAL_HHINV is a dbForm
                Entry_Item ((SUMA_INV(Self))*75)
                Set Numeric_Mask item 0 to 8 2 ',*'
                Set Location to 38 125
                Set Size to 13 45
                Set Skip_State to True
                Set Color to 4227327
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object

            Object VLR_DIA is a dbForm
                Entry_Item ((DIA.TOTAL_HHGG+DIA.TOTAL_HHMM+(SUMA_INV(Self)))*75)
                Set Numeric_Mask item 0 to 8 2 ',*'
                Set Size to 13 75
                Set Location to 35 228
                Set Label to "VALOR DIA:"
                Set Label_Col_Offset to 2
                Set Label_Justification_Mode to JMode_Right
            End_Object
        End_Object
    End_Object

    Object oRadioGroup2 is a RadioGroup
        Set Location to 201 572
        Set Size to 52 68
        Set Label to 'Orden Actividad'
        Set Color to 16772313
    
        Object oRadio1 is a Radio
            Set Color to 16772313
            Set Label to "Fecha"
            Set Size to 10 49
            Set Location to 10 5
        End_Object
    
        Object oRadio2 is a Radio
            Set Color to 16772313
            Set Label to "Cliente"
            Set Size to 10 49
            Set Location to 22 5
        End_Object

        Object oRadio4 is a Radio
            Set Color to 16772313
            Set Size to 10 50
            Set Location to 35 5
            Set Label to 'Realizado'
        End_Object
    
        Procedure Notify_Select_State Integer iToItem Integer iFromItem
            Forward Send Notify_Select_State iToItem iFromItem
            If (iToItem eq 0) Set Ordering of GRID_REGISTRO to 2
            If (iToItem eq 1) Set Ordering of GRID_REGISTRO to 4
            If (iToItem eq 2) Set Ordering of GRID_REGISTRO to 3
            Send Beginning_of_Data to GRID_REGISTRO
        End_Procedure
    
        // If you set Current_Radio, you must set it AFTER the
        // radio objects have been created AND AFTER Notify_Select_State has been
        // created. i.e. Set in bottom-code of object at the end!!
    //    Set Current_Radio to 0
    
    End_Object

    Object oCONTADOR is a dbContainer3d
        Set Size to 72 234
        Set Location to 24 526
        Set Color to clAqua
        Set Popup_State to True 

        Object oFecha_inicio is a Form
            Set Size to 13 53
            Set Location to 48 13
            Set Prompt_Button_Mode to True 
            Set Prompt_Object to oMonthCalendarPrompt
            Set Border_Style to Border_Normal
            Set Entry_msg to asigfecha
            Procedure asigfecha
                If (Value(Self) eq '') Begin
                    local Date dfecha 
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
            Set Bitmap to 'IMPRIMIR.BMP' 
        
            // fires when the button is clicked
            Procedure OnClick
                Send RunReport of oReporte_2_VDF
            End_Procedure
        
        End_Object

        Object oCANCEL is a Button
            Set Size to 32 43
            Set Location to 17 180
            Set Label to 'oButton2'
            Set Bitmap to 'Cancel.bmp'
        
            // fires when the button is clicked
            Procedure OnClick
                Send Msg_Exit to oCONTADOR
            End_Procedure
        
        End_Object
        Object oCheck_Excluir_fecha is a CheckBox
            Set Size to 10 50
            Set Location to 23 12
            Set Label to 'Excluir Fecha?'
        
            // Fires whenever the value of the control is changed
        //    Procedure OnChange
        //        Boolean bChecked
        //    
        //        Get Checked_State to bChecked
        //    End_Procedure
        
        End_Object
        Object oTextBox1 is a TextBox
            Set Size to 9 66
            Set Location to 10 11
            Set Label to "Imprimir Pendientes"
            Set FontItalics to True
            Set FontWeight to fw_Bold
        End_Object
    End_Object

    Object oButton2 is a Button
        Set Size to 23 30
        Set Location to 231 716
        Set Label to 'oButton2'
        Set Bitmap to 'reloj.bmp'
    
        // fires when the button is clicked
        Procedure OnClick
            Send Popup to oCONTADOR
        End_Procedure
    
    End_Object

    Object oFILTRO is a Form
        Set Size to 13 100
        Set Location to 2 594
        Set Label to 'filtro'
        Set Capslock_State to True 
        Set Border_Style to Border_Normal
        Set Label_Col_Offset to 2
        Set Label_Justification_Mode to JMode_Right
        Set Exit_msg to Salida
        Procedure Salida
            Set ps_Cliente to (Value(Self)) 
            Send OnConstrain to oDIA_DD
            Send OnConstrain to oREGISTRO_DD
            Send Beginning_of_Data to GRID_DIA 
            Send Beginning_of_Data to GRID_REGISTRO
        End_Procedure
    
    End_Object

Cd_End_Object
