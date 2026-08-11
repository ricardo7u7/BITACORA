Use Windows.pkg
Use DFClient.pkg
Use REGISTRO.dd
Use DETALLE.dd
Use DIA.dd
Use ACTIVIDAD.dd
Use CLIENTE.dd
Use DFEntry.pkg
Use cTextEdit.pkg
Use dfTable.pkg
Use Windows.pkg
Use DFTimer.pkg
Use cProgressBar.pkg //RV


Deferred_View Activate_REGISTROS_1 for ; 
Object REGISTROS_1 is a dbView
    Property Integer pI_Opcion         Public 0 
    Property Integer pI_Opcion2         Public 0 

    Object oCLIENTE_DD is a CLIENTE_DataDictionary
    End_Object

    Object oACTIVIDAD_DD is a ACTIVIDAD_DataDictionary
    End_Object
    
    Object oDIA_DD is a DIA_DataDictionary
        
        Set pbUseDDSQLFilters to True
        Procedure OnConstrain
            Local String sFiltro 
            Local Integer iOpcion
            Move " " to sFiltro
            Get pI_Opcion to iOpcion
            
            If iOpcion EQ 0 Append  sFiltro  "  COMPLETADO_SN = 'N'"
            If iOpcion EQ 1 Append  sFiltro  "  COMPLETADO_SN = 'S'"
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
                Append sQ " SELECT SUM(TOTAL_HHMM), SUM(TOTAL_HHGG) FROM DIA WHERE FECHA BETWEEN '" (String(DateGetYear(dSysdate))+(Mid(dSysdate,2,4))+"01") "' AND " (fSQL_date(dSysdate))  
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
                Append sQ " SELECT AVG(TOTAL_HHMM) FROM DIA WHERE FECHA BETWEEN '" (String(DateGetYear(dSysdate))+(Mid(dSysdate,2,4))+"01") "' AND " (fSQL_date(dSysdate))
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
                Set Value of TOTA_HMM_MES_PENDIENTE to (120-nTotalMM)
                Set Value of PROMEDIO_DIARIO to nPromedioDia
                If (nPromedioDia < 6) Set Color of PROMEDIO_DIARIO to clRed 
                If (nPromedioDia > 6) Set Color of PROMEDIO_DIARIO to clLime 
                
                If (DIA.RECNUM NE 0) Send Bloquea_Campos 
        End_Procedure
    End_Object
    
    

    Object oREGISTRO_DD is a REGISTRO_DataDictionary
        Set DDO_Server to oDIA_DD
        Set DDO_Server to oCLIENTE_DD
        Set DDO_Server to oACTIVIDAD_DD
        Set Constrain_file to DIA.File_number
        
        Set pbUseDDSQLFilters to True
        Procedure OnConstrain
            Local String sFiltro 
            Local Integer iOpcion
            Move " " to sFiltro
            Get pI_Opcion2 to iOpcion
            
            If iOpcion EQ 0 Append  sFiltro  "  REPORTADO_SN = 'N'"
            If iOpcion EQ 1 Append  sFiltro  "  REPORTADO_SN = 'S'"
            Set psSQLFilter to sFiltro 
        End_Procedure
        
    End_Object

    Object oDETALLE_DD is a DETALLE_DataDictionary
        Set Constrain_file to REGISTRO.File_number
        Set DDO_Server to oREGISTRO_DD
    End_Object

    Set Main_DD to oDIA_DD
    Set Server to oDIA_DD
    Set Size to 313 772
    Set Location to 2 2
    Set Label to "REGISTROS"
    Set Color to 16772313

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
                Append sQuery3 " SELECT D.NOMBRE, (CONVERT(varchar(10), D.FECHA, 103)), R.CLIENTE, R.DESCRIPCION, R.HH_MM, R.HH_GG, DT.DESCRIPCION, DT.HH_MM, DT.HH_GG  "; 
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

    Object oButton1 is a Button
        Set Size to 14 59
        Set Location to 210 646
        Set Label to 'Obtener Detalle'
    
        // fires when the button is clicked
        Procedure OnClick
            Local Integer iRow
            Move 1 to iRow
            Showln ("Cliente: "+ (TRIM(REGISTRO.CLIENTE))+", Asunto: ("+ (TRIM(REGISTRO.DESCRIPCION)) +" ), Total Horas: " +String(REGISTRO.HH_GG+REGISTRO.HH_MM) )
            Showln "Actividades Realizadas: "
            Clear DETALLE
            Move REGISTRO.NUMERO to DETALLE.REGISTRO
            Find ge DETALLE by Index.2
            While (Found and (DETALLE.REGISTRO eq REGISTRO.NUMERO))
                Showln (" "+String(iRow)+". "+ (TRIM(DETALLE.DESCRIPCION))+", " )
                Increment iRow
                Find GT DETALLE by Index.2
            Loop
        End_Procedure
    
    End_Object

    Object oDbContainer3d1 is a dbContainer3d
        Set Size to 44 752
        Set Location to 260 11
        Set Border_Style to Border_Normal

        Object TOTA_HMM_MES is a dbForm
            Set Size to 13 100
            Set Location to 7 234
            Set Label to "TOTAL MM MES:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 16776960
            Set Column_Offset to 2 
        End_Object

        Object TOTA_HGG_MES is a dbForm
            Set Size to 13 100
            Set Location to 7 480
            Set Label to "TOTAL GG MES:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 4227327
            Set Column_Offset to 2 
        End_Object

        Object TOTA_HMM_MES_PENDIENTE is a dbForm
            Set Size to 13 100
            Set Location to 22 234
            Set Label to "FALTANTE META:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 16776960
            Set Column_Offset to 2 
        End_Object
        
        

        Object PROMEDIO_DIARIO is a dbForm
            Set Size to 13 100
            Set Location to 23 480
            Set Label to "PROM/HHMM:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to clLime
            Set Column_Offset to 2 
        End_Object
    End_Object

    Object oDbContainer3d2 is a dbContainer3d
        Set Size to 167 758
        Set Location to 11 11
        
        // --- BARRA DE PROGRESO ---
    
    // --- CRONOMETRO (L¢gica Central) ---
    Object oCronometro is a dfTimer
        Set Timeout to 1000             // Tick cada 1 segundo
        Set Timer_Active_State to False
        
        Property Integer piSegundosTranscurridos 0
        Property Integer piLimiteMaximo 10800 // 3 Horas en segundos
    
        Procedure OnTimer
            Integer iTotal iMax iPosBarra
            
            Get piSegundosTranscurridos to iTotal
            Get piLimiteMaximo to iMax
            
            If (iTotal < iMax) Begin
                Increment iTotal
                Set piSegundosTranscurridos to iTotal
                Set Value of oTIEMPO to (SFormat("Horas: %1 - Minutos: %2 - Segundos: %3 ", ((iTotal/60)/60), (iTotal/60), iTotal))
                
                
                // La barra de progreso se reinicia cada hora (3600 seg)
                // Usamos el operador Modulo (Residuo de la divisi¢n)
                Move (Mod(iTotal, 3600)) to iPosBarra
                
                // Si iPosBarra es 0 y ha pasado tiempo, significa que complet¢ una hora
                If (iPosBarra = 0 and iTotal > 0) Set piPosition of oProgressBar to 3600
                Else Set piPosition of oProgressBar to iPosBarra
            End
            Else Begin
                Set Timer_Active_State to False
                Send Bell
                Send Info_Box "Se ha alcanzado el l¡mite de 3 horas de esta tarea." "Aviso"
            End
        End_Procedure
        
        Procedure ReiniciarCronometro
            Set piSegundosTranscurridos to 0
            Set piPosition of oProgressBar to 0 
            Set Timer_Active_State to False
        End_Procedure
    End_Object
    
    // --- BOTON: INICIAR ---

    // --- BOTON: PAUSAR (NUEVO) ---
    
    // --- BOTON: TERMINAR (Modificado) ---
        
//        Object oBtnStart is a Button
//            Set Size to 14 64
//            Set Location to 7 410
//            Set Label to "Iniciar Tarea"
//            Procedure OnClick
//                Send ReiniciarCronometro of oCronometro
//                Set Timer_Active_State of oCronometro to True
//            End_Procedure
//        End_Object
        
//        Object oBtnStop is a Button
//            Set Size to 14 64
//            Set Location to 6 680
//            Set Label to "Terminar Tarea"
//            
//            Procedure OnClick
//                Integer iTotalSegundos
//                Integer eResponse eCampo
//                Number nHoras
//                
//                // 1. Parar el tiempo
//                Set Timer_Active_State of oCronometro to False
//                Get piSegundosTranscurridos of oCronometro to iTotalSegundos
//                
//                If (iTotalSegundos = 0) Begin
//                    Send Info_Box "No hay tiempo acumulado."
//                    Procedure_Return
//                End
//        
//                // Convertir segundos a horas decimales (Ej: 3600 seg = 1.0 hora)
//                Move (iTotalSegundos / 3600.0) to nHoras
//        
//                // 2. Preguntar si desea guardar
//                Get YesNo_Box (SFormat("Tiempo transcurrido: %1 segundos (%2 horas). \n\n ¨Desea guardar este tiempo en el detalle?", iTotalSegundos, nHoras)) "Finalizar Tarea" to eResponse
//                
//                If (eResponse = MBR_YES) Begin
//                    // 3. Preguntar el tipo de campo
//                    Get YesNo_Box "Presione 'SÖ' para guardar en HH_GG \nPresione 'NO' para guardar en HH_MM" "Seleccione Destino" to eCampo
//                    
//                    // Validar que haya un registro seleccionado en el grid de detalle
//                    If (HasRecord(oDETALLE_DD)) Begin
//                        If (eCampo = MBR_YES) Begin
//                            Move nHoras to DETALLE.HH_GG
//                            SaveRecord DETALLE
//                        End
//                        Else Begin
//                            Move nHoras to DETALLE.HH_GG
//                            SaveRecord DETALLE
//                        End
//                        
//                        // Guardar f¡sicamente en la tabla
//                        Send Request_Save of oDETALLE_DD
//                        Send Info_Box "Tiempo guardado exitosamente."
//                    End
//                    Else Begin
//                        Send Stop_Box "Debe seleccionar una l¡nea en el Detalle para guardar el tiempo."
//                    End
//                End
//        
//                // 4. Reiniciar conteo siempre al final (si el usuario dijo que NO, solo se para y limpia)
//                Send ReiniciarCronometro of oCronometro
//            End_Procedure
//        End_Object

        Object GRID_DIA is a dbGrid
            Set Size to 129 146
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
            Set Form_Width 2 to 31
            Set Header_Label 2 to "LIQUI?"
            Set Column_Checkbox_State 2 to True
            
            Set CurrentCellColor to 4227327
            Set CurrentRowColor to 16776960
            
            Set Column_Entry_msg item 1 to AsignaFecha
            
//            
//            Send Column_Combo_Add_Item 0 "LUNES" ""
//            Send Column_Combo_Add_Item 0 "MARTES" ""
//            Send Column_Combo_Add_Item 0 "MIERCOLES" ""
//            Send Column_Combo_Add_Item 0 "JUEVES" ""
//            Send Column_Combo_Add_Item 0 "VIERNES" ""
//            
//            Set Column_Exit_msg 0 to Salida
            
            Procedure Salida 
                Set Item_Changed_State item  0 to True 
            End_Procedure

            
            Procedure AsignaFecha
                Local Date dFechaIngresada dSysDate
                Local Integer iRow
                Sysdate dSysDate
                
                Get Base_Item to iRow
                Get Value item (iRow+1) to dFechaIngresada
                
                If (dFechaIngresada eq '') Begin
                    Set Value item (iRow+1) to dSysDate
                    Set Item_Changed_State item (iRow+1) to True 
                End
                
            End_Procedure
        End_Object
         Object GRID_REGISTRO is a dbGrid
            Set Server to oREGISTRO_DD
            Set Size to 129 248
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
            Set Size to 129 338
            Set Location to 27 405
            Set CurrentCellColor to 4227327
            Set CurrentRowColor to 16776960
            Set Wrap_State to True 
            
            Procedure APL_HHRS_MM
                Local Integer iRow
                Local Number nValorHH_old nHorasAplicar
                Get Base_Item to iRow 
                Get Value item (iRow+1) to nValorHH_old
                Get Value of HORAS_CRONOMETRO to nHorasAplicar
                Set Value item (iRow+1) to (nValorHH_old+nHorasAplicar)
                Set Item_Changed_State (iRow+1) to True 
            End_Procedure
            
            Procedure APL_HHRS_GG
                Local Integer iRow
                Local Number nValorHH_old nHorasAplicar
                Get Base_Item to iRow 
                Get Value item (iRow+2) to nValorHH_old
                Get Value of HORAS_CRONOMETRO to nHorasAplicar
                Set Value item (iRow+2) to (nValorHH_old+nHorasAplicar)
                Set Item_Changed_State (iRow+2) to True 
            End_Procedure
    
            Begin_Row
                Entry_Item DETALLE.DESCRIPCION
                Entry_Item DETALLE.HH_MM
                Entry_Item DETALLE.HH_GG
            End_Row
    
            Set Main_File to DETALLE.File_Number
    
            Set Server to oDETALLE_DD
    
            Set Form_Width 0 to 259
            Set Header_Label 0 to "DESCRIPCION"
            Set Form_Width 1 to 39
            Set Header_Label 1 to "HH MM"
            Set Form_Width 2 to 35
            Set Header_Label 2 to "HH GG"
    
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
    End_Object

    Object oRadioGroup1 is a RadioGroup
        Set Location to 201 442
        Set Size to 40 77
        Set Label to 'Orden de Fecha DIA'
    
        Object oRadio1 is a Radio
            Set Label to "Descendente"
            Set Size to 10 61
            Set Location to 10 5
        End_Object
    
        Object oRadio2 is a Radio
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
        Set Size to 64 423
        Set Location to 191 12
        Set Border_Style to Border_Normal

        Object oDIA_TOTAL_HHMM is a dbForm
            Entry_Item DIA.TOTAL_HHMM
            Set Location to 8 83
            Set Size to 13 86
            Set Label to "TOTAL HHMM:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 16776960
        End_Object
        Object oDIA_TOTAL_HHGG is a dbForm
            Entry_Item DIA.TOTAL_HHGG
            Set Location to 23 83
            Set Size to 13 86
            Set Label to "TOTAL HHGG:"
            Set Skip_State to True
            Set Entry_State to False
            Set Color to 4227327
        End_Object
        Object TOTAL_DIA is a dbForm
            Entry_Item (DIA.TOTAL_HHGG+DIA.TOTAL_HHMM)
            Set Size to 13 86
            Set Location to 38 83
            Set Entry_State to False
            Set Label to "TOTAL DIA:"
        End_Object
        Object oREGISTRO_HH_MM is a dbForm
            Entry_Item REGISTRO.HH_MM
    
            Set Server to oREGISTRO_DD
            Set Location to 9 310
            Set Size to 13 78
            Set Label to "HH MM:"
            Set Entry_State to False
            Set Skip_State to True
            Set Color to 16776960
        End_Object
        Object oREGISTRO_HH_GG is a dbForm
            Entry_Item REGISTRO.HH_GG
    
            Set Server to oREGISTRO_DD
            Set Location to 24 310
            Set Size to 13 78
            Set Label to "HH GG:"
            Set Entry_State to False
            Set Skip_State to True
            Set Color to 4227327
        End_Object
    End_Object

    Object oRadioGroup2 is a RadioGroup
        Set Location to 201 529
        Set Size to 52 68
        Set Label to 'Orden Actividad'
    
        Object oRadio1 is a Radio
            Set Label to "Fecha"
            Set Size to 10 49
            Set Location to 10 5
        End_Object
    
        Object oRadio2 is a Radio
            Set Label to "Cliente"
            Set Size to 10 49
            Set Location to 22 5
        End_Object

        Object oRadio4 is a Radio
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
        Set Size to 100 299
        Set Location to 155 447
        Set Color to clAqua
        Set Popup_State to True 

        Object oProgressBar is a cProgressBar
            Set Size to 11 225
            Set Location to 6 9
            Set piMinimum to 0
            Set piMaximum to 3600 // Representa 1 hora (3600 segundos)
            
            Procedure Activating
                Forward Send Activating
                Set piPosition to 0
            End_Procedure
        End_Object

        Object oBtnStart is a Button
            Set Size to 11 64
            Set Location to 21 8
            Set Label to "Iniciar"
            Procedure OnClick
                Set Timer_Active_State of oCronometro to True
            End_Procedure
        End_Object
        Object oBtnPause is a Button
            Set Size to 11 64
            Set Location to 21 78
            Set Label to "Pausar"
            Procedure OnClick
                Set Timer_Active_State of oCronometro to False
            End_Procedure
        End_Object

        Object oBtnStop is a Button
            Set Size to 11 64
            Set Location to 20 149
            Set Label to "Terminar"
            
            Procedure OnClick
                Integer iTotalSegundos
                Number nHoras
                
                // 1. Detener el tiempo
                Set Timer_Active_State of oCronometro to False
                Get piSegundosTranscurridos of oCronometro to iTotalSegundos
                
                If (iTotalSegundos = 0) Begin
                    Send Info_Box "No hay tiempo acumulado." "Aviso"
                    Procedure_Return
                End
        
                // 2. Calcular horas decimales
                Move (iTotalSegundos / 3600.0) to nHoras
        
                // 3. Mostrar InfoBox con el resultado
                Set Color of HORAS_CRONOMETRO to clBlue
                Set Value of HORAS_CRONOMETRO to nHoras
                Send Info_Box (SFormat("Resumen de Tarea: \n\n Minutos totales: %1 \n Horas totales: %2", (iTotalSegundos/60), nHoras)) "Tiempo Transcurrido"
                Set Color of HORAS_CRONOMETRO to clWindow
                
        
                // 4. Reiniciar conteo y barra
                Send ReiniciarCronometro of oCronometro
            End_Procedure
        End_Object

        Object oTIEMPO is a TextBox
            Set Auto_Size_State to False
            Set Size to 9 195
            Set Location to 60 23
            Set Label to 'oTextBox1'
            Set Justification_Mode to JMode_Center
        End_Object
        Object HORAS_CRONOMETRO is a Form
            Set Size to 12 64
            Set Location to 72 13
            Set Entry_State to False
        
            // OnChange is called on every changed character
        //    Procedure OnChange
        //        String sValue
        //    
        //        Get Value to sValue
        //    End_Procedure
        
        End_Object
        Object oAPL_HHMM is a Button
            Set Size to 12 67
            Set Location to 72 89
            Set Label to 'Aplica HHMM'
        
            // fires when the button is clicked
            Procedure OnClick
                If DETALLE.Recnum eq 0 Procedure_Return 
                Local Number nHoras 
                Local Integer iNumero_Detalle
                Get Value of HORAS_CRONOMETRO to nHoras
                Send APL_HHRS_MM of (GRID_DETALLE(Current_Object)) 
                Send Beginning_of_Data of GRID_DETALLE
                Set Value of HORAS_CRONOMETRO to 0 
            End_Procedure
        
        End_Object
        Object oAPL_HHGG is a Button
            Set Size to 12 67
            Set Location to 72 162
            Set Label to 'Aplica HHGG'
        
            // fires when the button is clicked
            Procedure OnClick
                If DETALLE.Recnum eq 0 Procedure_Return 
                Local Number nHoras 
                Local Integer iNumero_Detalle
                Get Value of HORAS_CRONOMETRO to nHoras
                Send APL_HHRS_GG of (GRID_DETALLE(Current_Object)) 
                Send Beginning_of_Data of GRID_DETALLE
                Set Value of HORAS_CRONOMETRO to 0 
            End_Procedure
        
        End_Object

        Object oCANCEL is a Button
            Set Size to 23 30
            Set Location to 32 251
            Set Label to 'oButton2'
            Set Bitmap to 'Cancel.bmp'
        
            // fires when the button is clicked
            Procedure OnClick
                Send Msg_Exit to oCONTADOR
            End_Procedure
        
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

Cd_End_Object
