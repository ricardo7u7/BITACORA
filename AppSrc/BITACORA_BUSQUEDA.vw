//*****************************************************************************
// BITACORA_BUSQUEDA.vw
// B£squeda, liquidaci¢n y an lisis de la bit cora
//
// Pesta¤a 1 - Buscar y liquidar:
//   filtros por fecha, cliente, t¡tulo del registro, texto del detalle y
//   estado; liquidar con doble clic o con botones; control por d¡a de lo
//   liquidado y lo pendiente.
// Pesta¤a 2 - An lisis del per¡odo: meta, ritmo, clientes, d¡as de la semana
//   y avance diario.
//
// "Liquidar" = REGISTRO.REPORTADO_SN = 'S' (la casilla LIQU? del grid de
// actividades en REGISTROS). Se graba por medio del DD.
//
// Supuestos (tomados de REGISTROS.vw):
//   REGISTRO.DIA = DIA.NUMERO,  DETALLE.REGISTRO = REGISTRO.NUMERO,
//   DIA.PERIODO = PERIODO.CLAVE, y las tablas tienen columna RECNUM.
//*****************************************************************************

Use Windows.pkg
Use DFClient.pkg
Use DFEntry.pkg
Use dfTabDlg.pkg
Use cDbCJGrid.pkg
Use cDbCJGridColumn.pkg
Use cCJGrid.pkg
Use cCJGridColumn.pkg
Use MonthCalendarPrompt.dg
Use PERIODO.dd
Use DIA.dd
Use REGISTRO.dd
Use DETALLE.dd

//-----------------------------------------------------------------------------
// Par metros de negocio (los mismos de REGISTROS.vw)
//-----------------------------------------------------------------------------
Define C_BIT_TARIFA_MM  for 75      // Q por hora MM
Define C_BIT_TARIFA_GG  for 50      // Q por hora GG
Define C_BIT_TARIFA_INV for 75      // valor de referencia de horas INV
Define C_BIT_META_Q     for 5000    // meta del per¡odo en Q
Define C_BIT_IMPUESTO   for 0.05    // 5 %

// Colores (mismos tonos que usa REGISTROS.vw)
Define C_BIT_AQUA       for 16776960
Define C_BIT_NARANJA    for 4227327
Define C_BIT_VERDE      for 8454016
Define C_BIT_AMARILLO   for 65535
Define C_BIT_SALMON     for 8421631
Define C_BIT_FONDO      for 16772313
Define C_BIT_FILA_ALT   for 16578290
Define C_BIT_FILA_SEL   for 16245964
Define C_BIT_TXT_VERDE  for 3962880
Define C_BIT_TXT_ROJO   for 190
Define C_BIT_TXT_NARAN  for 28360
Define C_BIT_RESALTE    for 10092543   // amarillo suave para coincidencias

//-----------------------------------------------------------------------------
// Portapapeles de Windows (API directa). Los nombres llevan prefijo "Bit"
// para no chocar con declaraciones que ya existan en otros paquetes.
//-----------------------------------------------------------------------------
External_Function BitOpenClipboard  "OpenClipboard"    user32.dll   Handle hWnd Returns Integer
External_Function BitEmptyClipboard "EmptyClipboard"   user32.dll   Returns Integer
External_Function BitSetClipboard   "SetClipboardData" user32.dll   Integer iFormato Handle hMem Returns Handle
External_Function BitCloseClipboard "CloseClipboard"   user32.dll   Returns Integer
External_Function BitGlobalAlloc    "GlobalAlloc"      kernel32.dll Integer iFlags Integer iBytes Returns Handle
External_Function BitGlobalLock     "GlobalLock"       kernel32.dll Handle hMem Returns Pointer
External_Function BitGlobalUnlock   "GlobalUnlock"     kernel32.dll Handle hMem Returns Integer

// Copia un texto al portapapeles (queda listo para Ctrl+V)
Function fCopiarAlPortapapeles Global String sTexto Handle hVentana Returns Boolean
    Handle  hMem
    Pointer pMem
    Integer iLargo iVoid
    Boolean bOk

    Move (ToANSI(sTexto)) to sTexto          // Windows espera texto ANSI (acentos)
    Move (Length(sTexto)) to iLargo
    Move False to bOk

    If (BitOpenClipboard(hVentana) = 0) Function_Return False
    Move (BitEmptyClipboard()) to iVoid
    Move (BitGlobalAlloc(66, iLargo + 1)) to hMem   // 66 = GMEM_MOVEABLE + GMEM_ZEROINIT
    If (hMem <> 0) Begin
        Move (BitGlobalLock(hMem)) to pMem
        If (pMem <> 0) Begin
            Move (MemCopy(pMem, AddressOf(sTexto), iLargo)) to iVoid
            Move (BitGlobalUnlock(hMem)) to iVoid
            If (BitSetClipboard(1, hMem) <> 0) Move True to bOk   // 1 = CF_TEXT
        End
    End
    Move (BitCloseClipboard()) to iVoid
    Function_Return bOk
End_Function

//-----------------------------------------------------------------------------
// Clases propias de esta vista (prefijo "Bit" para no chocar con otras)
//-----------------------------------------------------------------------------
Class cBitKpi is a Form
    Procedure Construct_Object
        Forward Send Construct_Object
        Set Size to 13 70
        Set Label_Col_Offset to 0
        Set Label_Justification_Mode to JMode_Top
        Set Focus_Mode to NonFocusable
        Set Form_Justification_Mode to Form_DisplayRight
    End_Procedure

    Procedure Mostrar Number nValor Integer iDecimales
        Set Numeric_Mask item 0 to 10 iDecimales ',*'
        Set Value item 0 to nValor
    End_Procedure
End_Class

Class cBitColNum is a cCJGridColumn
    Procedure Construct_Object
        Forward Send Construct_Object
        Set piWidth to 70
        Set peDataType to Mask_Numeric_Window
        Set psMask to "#,###,##0.00"
    End_Procedure
End_Class

Class cBitGrid is a cCJGrid
    Procedure Construct_Object
        Forward Send Construct_Object
        Set pbReadOnly to True
        Set pbUseAlternateRowBackgroundColor to True
        Set piAlternateRowBackgroundColor to C_BIT_FILA_ALT
        Set piHighlightBackColor to C_BIT_FILA_SEL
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


//=============================================================================
Deferred_View Activate_BITACORA_BUSQUEDA for ;
Object BITACORA_BUSQUEDA is a dbView

    Register_Procedure AplicarFiltros
    Register_Procedure RefrescarControl
    Register_Procedure CambiarLiquidacion String sNuevo

    // Filtros vigentes (los llena el bot¢n Buscar)
    Property String  psDesde   ""      // 'yyyymmdd' con comillas, o vac¡o
    Property String  psHasta   ""
    Property String  psCliente ""
    Property String  psTitulo  ""
    Property String  psDetalle ""
    Property Integer piEstado  0       // 0 pendientes, 1 liquidados, 2 todos

    Set Size to 330 795
    Set Location to 2 2
    Set Label to "Bit cora - Buscar, liquidar y analizar"
    Set Color to C_BIT_FONDO

    //-------------------------------------------------------------------------
    // Funciones de apoyo SQL
    //-------------------------------------------------------------------------
    // Fecha -> 'yyyymmdd' (formato que SQL Server entiende siempre)
    Function fYMD Date dFecha Returns String
        DateTime dtFecha
        Integer  iJuliano iYMD
        Move dFecha to iJuliano
        If (iJuliano = 0) Function_Return ""
        Move dFecha to dtFecha
        Move ((DateGetYear(dtFecha) * 10000) + (DateGetMonth(dtFecha) * 100) + DateGetDay(dtFecha)) to iYMD
        Function_Return ("'" + String(iYMD) + "'")
    End_Function

    Function fSQLStr String sValor Returns String
        Function_Return ("'" + Replaces("'", Trim(sValor), "''") + "'")
    End_Function

    Function fSQLLike String sValor Returns String
        Move (Replaces("'", Trim(sValor), "''")) to sValor
        Move (Replaces("[", sValor, "[[]")) to sValor
        Function_Return ("'%" + sValor + "%'")
    End_Function

    // Condici¢n de fechas sobre DIA con el alias indicado
    Function fCondFechaDia String sAlias Returns String
        String sRes sIni sFin
        Get psDesde to sIni
        Get psHasta to sFin
        Move "1 = 1" to sRes
        If (sIni <> "") Append sRes " AND " sAlias ".FECHA >= " sIni
        If (sFin <> "") Append sRes " AND " sAlias ".FECHA < DATEADD(DAY, 1, " sFin ")"
        Function_Return sRes
    End_Function

    // Condici¢n sobre REGISTRO (sA = alias; vac¡o para psSQLFilter del DD)
    Function fCondRegistro String sA Boolean bConEstado Returns String
        String  sP sRes sDia sCli sTit sDet sLike
        Integer iEst

        Move "" to sP
        If (sA <> "") Move (sA + ".") to sP

        Get fCondFechaDia "DX" to sDia
        Move ("1 = 1 AND " + sP + "DIA IN (SELECT DX.NUMERO FROM DIA DX WHERE " + sDia + ")") to sRes

        Get psCliente to sCli
        If (sCli <> "") Begin
            Get fSQLLike sCli to sLike
            Append sRes " AND " sP "CLIENTE LIKE " sLike
        End

        Get psTitulo to sTit
        If (sTit <> "") Begin
            Get fSQLLike sTit to sLike
            Append sRes " AND " sP "DESCRIPCION LIKE " sLike
        End

        Get psDetalle to sDet
        If (sDet <> "") Begin
            Get fSQLLike sDet to sLike
            Append sRes " AND " sP "NUMERO IN (SELECT DTX.REGISTRO FROM DETALLE DTX WHERE DTX.DESCRIPCION LIKE " sLike ")"
        End

        If (bConEstado) Begin
            Get piEstado to iEst
            If (iEst = 0) Append sRes " AND " sP "REPORTADO_SN = 'N'"
            If (iEst = 1) Append sRes " AND " sP "REPORTADO_SN = 'S'"
        End
        Function_Return sRes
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

    Procedure EjecutarSQL String sQ
        Handle hdbc hstmt
        SQLFileConnect DIA to hdbc
        SQLOpen hdbc to hstmt
        SQLExecDirect hstmt sQ
        SQLClose hstmt
        SQLDisconnect hdbc
    End_Procedure

    //-------------------------------------------------------------------------
    // Data Dictionaries (misma cadena que REGISTROS, sin constraint a DIA:
    // aqu¡ se buscan actividades de cualquier d¡a)
    //-------------------------------------------------------------------------
    Object oPERIODO_DD is a PERIODO_DataDictionary
    End_Object

    Object oDIA_DD is a DIA_DataDictionary
        Set DDO_Server to oPERIODO_DD
    End_Object

    Object oREGISTRO_DD is a REGISTRO_DataDictionary
        Set DDO_Server to oDIA_DD
        Set pbUseDDSQLFilters to True

        Procedure OnConstrain
            String sFiltro
            Forward Send OnConstrain
            Get fCondRegistro "" True to sFiltro
            Set psSQLFilter to sFiltro
        End_Procedure
    End_Object

    Object oDETALLE_DD is a DETALLE_DataDictionary
        Set Constrain_file to REGISTRO.File_number
        Set DDO_Server to oREGISTRO_DD
    End_Object

    Set Main_DD to oREGISTRO_DD
    Set Server  to oREGISTRO_DD

    //-------------------------------------------------------------------------
    // Al abrir: rango de fechas = per¡odo abierto
    //-------------------------------------------------------------------------
    Procedure Activate
        Clear PERIODO
        Move 'N' to PERIODO.LIQUIDADO_SN
        Find GE PERIODO by Index.5
        If ((Found) and (PERIODO.LIQUIDADO_SN = 'N')) Begin
            Send UsarFechas of (oFiltros(oTabBuscar(oTabs(Self)))) PERIODO.FECHA_INICIO PERIODO.FECHA_FIN
        End
        Send Buscar of (oFiltros(oTabBuscar(oTabs(Self))))
        Forward Send Activate
    End_Procedure


    //=========================================================================
    Object oTabs is a dbTabDialog
        Set Size to 322 787
        Set Location to 4 4

        //=====================================================================
        // PESTA¥A 1: BUSCAR Y LIQUIDAR
        //=====================================================================
        Object oTabBuscar is a dbTabView
            Set Label to "Buscar y liquidar"

            //--- Filtros -----------------------------------------------------
            Object oFiltros is a Group
                Set Size to 50 772
                Set Location to 2 4
                Set Label to "Filtros"

                Object oDesde is a Form
                    Set Size to 13 55
                    Set Location to 11 30
                    Set Label to "Desde:"
                    Set Label_Col_Offset to 2
                    Set Label_Justification_Mode to JMode_Right
                    Set Prompt_Button_Mode to True
                    Set Prompt_Object to oMonthCalendarPrompt
                End_Object

                Object oHasta is a Form
                    Set Size to 13 55
                    Set Location to 11 118
                    Set Label to "Hasta:"
                    Set Label_Col_Offset to 2
                    Set Label_Justification_Mode to JMode_Right
                    Set Prompt_Button_Mode to True
                    Set Prompt_Object to oMonthCalendarPrompt
                End_Object

                Object oCliente is a Form
                    Set Size to 13 55
                    Set Location to 11 210
                    Set Label to "Cliente:"
                    Set Label_Col_Offset to 2
                    Set Label_Justification_Mode to JMode_Right
                    Set Capslock_State to True
                End_Object

                Object oTitulo is a Form
                    Set Size to 13 140
                    Set Location to 11 300
                    Set Label to "T¡tulo:"
                    Set Label_Col_Offset to 2
                    Set Label_Justification_Mode to JMode_Right
                    Set Capslock_State to True
                End_Object

                Object oDetalle is a Form
                    Set Size to 13 140
                    Set Location to 11 478
                    Set Label to "Detalle:"
                    Set Label_Col_Offset to 2
                    Set Label_Justification_Mode to JMode_Right
                End_Object

                Object oEstado is a RadioGroup
                    Set Size to 22 170
                    Set Location to 25 6
                    Set Label to "Estado de la actividad"

                    Object oRadPend is a Radio
                        Set Label to "Pendientes"
                        Set Size to 10 50
                        Set Location to 10 5
                    End_Object
                    Object oRadLiq is a Radio
                        Set Label to "Liquidados"
                        Set Size to 10 50
                        Set Location to 10 60
                    End_Object
                    Object oRadTodos is a Radio
                        Set Label to "Todos"
                        Set Size to 10 40
                        Set Location to 10 118
                    End_Object

                    Procedure Notify_Select_State Integer iToItem Integer iFromItem
                        Forward Send Notify_Select_State iToItem iFromItem
                        Send Buscar
                    End_Procedure
                End_Object

                Object oLblAyuda is a TextBox
                    Set Location to 33 190
                    Set Label to "Deje vac¡o lo que no quiera filtrar. Para ver un solo d¡a ponga la misma fecha en Desde y Hasta."
                    Set TextColor to clGray
                End_Object

                Object oBtnBuscar is a Button
                    Set Size to 14 50
                    Set Location to 10 630
                    Set Label to "Buscar"
                    Set Default_State to True
                    Procedure OnClick
                        Send Buscar
                    End_Procedure
                End_Object

                Object oBtnLimpiar is a Button
                    Set Size to 14 50
                    Set Location to 10 684
                    Set Label to "Limpiar"
                    Procedure OnClick
                        Set Value of oCliente to ""
                        Set Value of oTitulo  to ""
                        Set Value of oDetalle to ""
                        Send Buscar
                    End_Procedure
                End_Object

                Object oBtnPeriodo is a Button
                    Set Size to 14 104
                    Set Location to 28 630
                    Set Label to "Fechas del per¡odo abierto"
                    Procedure OnClick
                        Clear PERIODO
                        Move 'N' to PERIODO.LIQUIDADO_SN
                        Find GE PERIODO by Index.5
                        If ((Found) and (PERIODO.LIQUIDADO_SN = 'N')) ;
                            Send UsarFechas PERIODO.FECHA_INICIO PERIODO.FECHA_FIN
                        Send Buscar
                    End_Procedure
                End_Object

                Procedure UsarFechas Date dIni Date dFin
                    Set Value of oDesde to dIni
                    Set Value of oHasta to dFin
                End_Procedure

                Procedure Buscar
                    Date    dIni dFin
                    String  sIni sFin
                    Integer iEst
                    Get Value of oDesde to dIni
                    Get Value of oHasta to dFin
                    Get fYMD dIni to sIni
                    Get fYMD dFin to sFin
                    Set psDesde   to sIni
                    Set psHasta   to sFin
                    Set psCliente to (Trim(Value(oCliente(Self))))
                    Set psTitulo  to (Trim(Value(oTitulo(Self))))
                    Set psDetalle to (Trim(Value(oDetalle(Self))))
                    Get Current_Radio of oEstado to iEst
                    Set piEstado  to iEst
                    Send AplicarFiltros
                End_Procedure
            End_Object

            //--- Grid de actividades (REGISTRO) ------------------------------
            Object oGridReg is a cDbCJGrid
                Set Server to oREGISTRO_DD
                Set Size to 150 520
                Set Location to 55 4
                Set pbReadOnly to True
                Set pbUseAlternateRowBackgroundColor to True
                Set piAlternateRowBackgroundColor to C_BIT_FILA_ALT
                Set piHighlightBackColor to C_BIT_FILA_SEL
                Set piHighlightForeColor to clBlack

                Object oColRFecha is a cDbCJGridColumn
                    Entry_Item DIA.FECHA
                    Set piWidth to 75
                    Set psCaption to "Fecha"
                End_Object
                Object oColRDia is a cDbCJGridColumn
                    Entry_Item DIA.NOMBRE
                    Set piWidth to 80
                    Set psCaption to "D¡a"
                End_Object
                Object oColRCliente is a cDbCJGridColumn
                    Entry_Item REGISTRO.CLIENTE
                    Set piWidth to 70
                    Set psCaption to "Cliente"
                End_Object
                Object oColRTitulo is a cDbCJGridColumn
                    Entry_Item REGISTRO.DESCRIPCION
                    Set piWidth to 370
                    Set psCaption to "T¡tulo del registro"
                End_Object
                Object oColRMM is a cDbCJGridColumn
                    Entry_Item REGISTRO.HH_MM
                    Set piWidth to 55
                    Set psCaption to "HH MM"
                End_Object
                Object oColRGG is a cDbCJGridColumn
                    Entry_Item REGISTRO.HH_GG
                    Set piWidth to 55
                    Set psCaption to "HH GG"
                End_Object
                Object oColRValor is a cDbCJGridColumn
                    Set piWidth to 75
                    Set psCaption to "Valor Q"
                    Set peDataType to Mask_Numeric_Window
                    Set psMask to "#,###,##0.00"
                    Procedure OnSetCalculatedValue String ByRef sValue
                        Move ((REGISTRO.HH_MM * C_BIT_TARIFA_MM) + (REGISTRO.HH_GG * C_BIT_TARIFA_GG)) to sValue
                    End_Procedure
                End_Object
                Object oColRLiq is a cDbCJGridColumn
                    Entry_Item REGISTRO.REPORTADO_SN
                    Set piWidth to 55
                    Set psCaption to "Liquidado"
                    Procedure OnSetDisplayMetrics Handle hoGridItemMetrics Integer iRow String ByRef sValue
                        Forward Send OnSetDisplayMetrics hoGridItemMetrics iRow (&sValue)
                        If ((sValue = "S") or (sValue = "1")) Set ComBackColor of hoGridItemMetrics to C_BIT_VERDE
                        Else Set ComBackColor of hoGridItemMetrics to C_BIT_NARANJA
                    End_Procedure
                End_Object

                // Doble clic = liquidar / revertir la actividad
                Procedure OnRowDoubleClick Integer iRow Integer iCol
                    Forward Send OnRowDoubleClick iRow iCol
                    If (REGISTRO.REPORTADO_SN = "S") Send CambiarLiquidacion "N"
                    Else                             Send CambiarLiquidacion "S"
                End_Procedure
            End_Object

            //--- Grid de detalle (DETALLE del registro seleccionado) ---------
            Object oGridDet is a cDbCJGrid
                Set Server to oDETALLE_DD
                Set Size to 68 520
                Set Location to 209 4
                Set pbReadOnly to True
                Set pbUseAlternateRowBackgroundColor to True
                Set piAlternateRowBackgroundColor to C_BIT_FILA_ALT

                Object oColDDesc is a cDbCJGridColumn
                    Entry_Item DETALLE.DESCRIPCION
                    Set piWidth to 560
                    Set psCaption to "Detalle de la actividad (resaltado = coincide con el filtro)"
                    Procedure OnSetDisplayMetrics Handle hoGridItemMetrics Integer iRow String ByRef sValue
                        String sFiltro
                        Forward Send OnSetDisplayMetrics hoGridItemMetrics iRow (&sValue)
                        Get psDetalle to sFiltro
                        If (sFiltro <> "") Begin
                            If (Pos(Uppercase(sFiltro), Uppercase(sValue)) > 0) ;
                                Set ComBackColor of hoGridItemMetrics to C_BIT_RESALTE
                        End
                    End_Procedure
                End_Object
                Object oColDIni is a cDbCJGridColumn
                    Entry_Item DETALLE.H_INICIO
                    Set piWidth to 70
                    Set psCaption to "H inicio"
                End_Object
                Object oColDFin is a cDbCJGridColumn
                    Entry_Item DETALLE.H_FIN
                    Set piWidth to 70
                    Set psCaption to "H fin"
                End_Object
                Object oColDMM is a cDbCJGridColumn
                    Entry_Item DETALLE.HH_MM
                    Set piWidth to 60
                    Set psCaption to "HH MM"
                End_Object
                Object oColDInv is a cDbCJGridColumn
                    Entry_Item DETALLE.HH_INV
                    Set piWidth to 60
                    Set psCaption to "HH INV"
                End_Object
            End_Object

            //--- Botones de liquidaci¢n --------------------------------------
            Object oBtnLiquidar is a Button
                Set Size to 14 85
                Set Location to 282 4
                Set Label to "Liquidar seleccionado"
                Procedure OnClick
                    Send CambiarLiquidacion "S"
                End_Procedure
            End_Object

            Object oBtnRevertir is a Button
                Set Size to 14 85
                Set Location to 282 93
                Set Label to "Revertir seleccionado"
                Procedure OnClick
                    Send CambiarLiquidacion "N"
                End_Procedure
            End_Object

            Object oBtnLiquidarTodos is a Button
                Set Size to 14 140
                Set Location to 282 182
                Set Label to "Liquidar todos los pendientes filtrados"
                Procedure OnClick
                    Send LiquidarFiltrados
                End_Procedure
            End_Object

            Object oBtnCopiar is a Button
                Set Size to 14 80
                Set Location to 282 326
                Set Label to "Copiar detalle"
                Set psToolTip to "Copia el t¡tulo y los detalles de la actividad al portapapeles (Ctrl+V para pegar)"
                Procedure OnClick
                    Send CopiarDetalle
                End_Procedure
            End_Object

            Object oLblDobleClic is a TextBox
                Set Location to 285 412
                Set Label to "Doble clic = liquidar / revertir"
                Set TextColor to clGray
            End_Object

            // Mismo formato que el bot¢n "Obtener Detalle" de REGISTROS:
            //   TITULO DEL REGISTRO
            //    detalle 1,
            //    detalle 2,
            Procedure CopiarDetalle
                String  sTexto sCRLF
                Boolean bHay bOk
                Handle  hVentana
                Integer iCant

                Get HasRecord of oREGISTRO_DD to bHay
                If (not(bHay)) Begin
                    Send Info_Box "Seleccione una actividad." "Copiar detalle"
                    Procedure_Return
                End

                Move (Character(13) + Character(10)) to sCRLF
                Move (Trim(REGISTRO.DESCRIPCION)) to sTexto
                Move 0 to iCant

                Clear DETALLE
                Move REGISTRO.NUMERO to DETALLE.REGISTRO
                Find GE DETALLE by Index.2
                While ((Found) and (DETALLE.REGISTRO = REGISTRO.NUMERO))
                    Append sTexto sCRLF " " (Trim(DETALLE.DESCRIPCION)) ", "
                    Increment iCant
                    Find GT DETALLE by Index.2
                Loop

                Get Window_Handle to hVentana
                Move (fCopiarAlPortapapeles(sTexto, hVentana)) to bOk
                If (bOk) Send Info_Box ("Copiado al portapapeles (" + String(iCant) + " detalles). Pegue con Ctrl+V.") "Copiar detalle"
                Else     Send Stop_Box "No se pudo abrir el portapapeles de Windows." "Copiar detalle"
            End_Procedure

            //--- Control de liquidaci¢n por d¡a ------------------------------
            Object oLblControl is a TextBox
                Set Location to 56 532
                Set Label to "Control de liquidaci¢n por d¡a"
                Set FontWeight to FW_BOLD
            End_Object

            Object oGridDias is a cBitGrid
                Set Size to 140 244
                Set Location to 66 532

                Object oColDiaRec is a cCJGridColumn
                    Set piWidth to 10
                    Set psCaption to "Rec"
                    Set pbVisible to False
                End_Object
                Object oColDiaFecha is a cCJGridColumn
                    Set piWidth to 70
                    Set psCaption to "Fecha"
                End_Object
                Object oColDiaNombre is a cCJGridColumn
                    Set piWidth to 75
                    Set psCaption to "D¡a"
                End_Object
                Object oColDiaHoras is a cBitColNum
                    Set piWidth to 50
                    Set psCaption to "Horas"
                End_Object
                Object oColDiaLiq is a cBitColNum
                    Set piWidth to 50
                    Set psCaption to "Liquid."
                End_Object
                Object oColDiaPend is a cBitColNum
                    Set piWidth to 50
                    Set psCaption to "Pend."
                    Procedure OnSetDisplayMetrics Handle hoGridItemMetrics Integer iRow String ByRef sValue
                        Forward Send OnSetDisplayMetrics hoGridItemMetrics iRow (&sValue)
                        If (Trim(Replaces("0", Replaces(".", Replaces(",", sValue, ""), ""), "")) = "") ;
                            Set ComBackColor of hoGridItemMetrics to C_BIT_VERDE
                        Else Set ComBackColor of hoGridItemMetrics to C_BIT_NARANJA
                    End_Procedure
                End_Object
                Object oColDiaEstado is a cCJGridColumn
                    Set piWidth to 60
                    Set psCaption to "D¡a"
                End_Object

                // Doble clic en un d¡a = filtrar las actividades de ese d¡a
                Procedure OnRowDoubleClick Integer iRow Integer iCol
                    String sFecha
                    Forward Send OnRowDoubleClick iRow iCol
                    Get SelectedRowValue of oColDiaFecha to sFecha
                    If (sFecha <> "") Send FiltrarDia sFecha
                End_Procedure

                Procedure CargarDatos
                    tDataSourceRow[] aData
                    String[][] aRes
                    String     sQ sCond sHoras sVal
                    Integer    i iMax cRec cFecha cNombre cHoras cLiq cPend cEst
                    Number     nHoras nLiq nPend nQLiq nQPend
                    Number     tLiq tPend tQLiq tQPend

                    Get piColumnId of oColDiaRec    to cRec
                    Get piColumnId of oColDiaFecha  to cFecha
                    Get piColumnId of oColDiaNombre to cNombre
                    Get piColumnId of oColDiaHoras  to cHoras
                    Get piColumnId of oColDiaLiq    to cLiq
                    Get piColumnId of oColDiaPend   to cPend
                    Get piColumnId of oColDiaEstado to cEst

                    Get fCondFechaDia "D" to sCond
                    Move "(R.HH_MM + R.HH_GG)" to sHoras
                    Move ("(R.HH_MM * " + String(C_BIT_TARIFA_MM) + " + R.HH_GG * " + String(C_BIT_TARIFA_GG) + ")") to sVal

                    Move "SELECT D.RECNUM, CONVERT(VARCHAR(10), D.FECHA, 103), D.NOMBRE, D.COMPLETADO_SN, " to sQ
                    Append sQ "SUM(" sHoras "), "
                    Append sQ "SUM(CASE WHEN R.REPORTADO_SN = 'S' THEN " sHoras " ELSE 0 END), "
                    Append sQ "SUM(CASE WHEN R.REPORTADO_SN = 'S' THEN 0 ELSE " sHoras " END), "
                    Append sQ "SUM(CASE WHEN R.REPORTADO_SN = 'S' THEN " sVal " ELSE 0 END), "
                    Append sQ "SUM(CASE WHEN R.REPORTADO_SN = 'S' THEN 0 ELSE " sVal " END) "
                    Append sQ "FROM DIA D INNER JOIN REGISTRO R ON R.DIA = D.NUMERO "
                    Append sQ "WHERE " sCond " "
                    Append sQ "GROUP BY D.RECNUM, D.FECHA, D.NOMBRE, D.COMPLETADO_SN ORDER BY D.FECHA DESC"
                    Get fSQLMatriz sQ 9 to aRes

                    Move 0 to tLiq
                    Move 0 to tPend
                    Move 0 to tQLiq
                    Move 0 to tQPend
                    Move (SizeOfArray(aRes) - 1) to iMax
                    For i from 0 to iMax
                        Move aRes[i][4] to nHoras
                        Move aRes[i][5] to nLiq
                        Move aRes[i][6] to nPend
                        Move aRes[i][7] to nQLiq
                        Move aRes[i][8] to nQPend
                        Add nLiq   to tLiq
                        Add nPend  to tPend
                        Add nQLiq  to tQLiq
                        Add nQPend to tQPend

                        Move aRes[i][0] to aData[i].sValue[cRec]
                        Move aRes[i][1] to aData[i].sValue[cFecha]
                        Move aRes[i][2] to aData[i].sValue[cNombre]
                        Move nHoras     to aData[i].sValue[cHoras]
                        Move nLiq       to aData[i].sValue[cLiq]
                        Move nPend      to aData[i].sValue[cPend]
                        If (aRes[i][3] = "S")  Move "Cerrado" to aData[i].sValue[cEst]
                        Else If (nPend = 0)    Move "Listo"   to aData[i].sValue[cEst]
                        Else                   Move "Abierto" to aData[i].sValue[cEst]
                    Loop
                    Send ReInitializeData aData False

                    Send MostrarTotales tLiq tPend tQLiq tQPend
                End_Procedure
            End_Object

            Object oKpiHLiq is a cBitKpi
                Set Location to 220 532
                Set Label to "Horas liquidadas"
                Set Color to C_BIT_VERDE
            End_Object
            Object oKpiHPend is a cBitKpi
                Set Location to 220 615
                Set Label to "Horas pendientes"
                Set Color to C_BIT_NARANJA
            End_Object
            Object oKpiPctLiq is a cBitKpi
                Set Location to 220 698
                Set Size to 13 70
                Set Label to "% liquidado"
                Set Color to clWhite
            End_Object
            Object oKpiQLiq is a cBitKpi
                Set Location to 247 532
                Set Label to "Q liquidado"
                Set Color to C_BIT_VERDE
            End_Object
            Object oKpiQPend is a cBitKpi
                Set Location to 247 615
                Set Label to "Q por liquidar"
                Set Color to C_BIT_NARANJA
            End_Object

            Object oBtnCerrarDia is a Button
                Set Size to 14 120
                Set Location to 266 532
                Set Label to "Marcar d¡a como liquidado"
                Set psToolTip to "Marca COMPLETADO_SN = 'S' en el d¡a seleccionado del control"
                Procedure OnClick
                    Send CerrarDiaSeleccionado
                End_Procedure
            End_Object

            Object oBtnFiltrarDia is a Button
                Set Size to 14 120
                Set Location to 282 532
                Set Label to "Ver actividades de ese d¡a"
                Procedure OnClick
                    String sFecha
                    Get SelectedRowValue of (oColDiaFecha(oGridDias(Self))) to sFecha
                    If (sFecha <> "") Send FiltrarDia sFecha
                End_Procedure
            End_Object

            Object oBtnActControl is a Button
                Set Size to 14 60
                Set Location to 266 656
                Set Label to "Actualizar"
                Procedure OnClick
                    Send CargarDatos of oGridDias
                End_Procedure
            End_Object

            Procedure MostrarTotales Number nHLiq Number nHPend Number nQLiq Number nQPend
                Number nPct
                Move 0 to nPct
                If ((nHLiq + nHPend) > 0) Move ((nHLiq / (nHLiq + nHPend)) * 100) to nPct
                Send Mostrar of oKpiHLiq   nHLiq  2
                Send Mostrar of oKpiHPend  nHPend 2
                Send Mostrar of oKpiPctLiq nPct   1
                Send Mostrar of oKpiQLiq   nQLiq  2
                Send Mostrar of oKpiQPend  nQPend 2
            End_Procedure

            Procedure FiltrarDia String sFecha
                Set Value of (oDesde(oFiltros(Self))) to sFecha
                Set Value of (oHasta(oFiltros(Self))) to sFecha
                Set Current_Radio of (oEstado(oFiltros(Self))) to 2
                Send Buscar of oFiltros
            End_Procedure

            Procedure CerrarDiaSeleccionado
                String  sRec sFecha sPend sQ sMsg
                Number  nPend
                Integer iResp

                Get SelectedRowValue of (oColDiaRec(oGridDias(Self)))   to sRec
                Get SelectedRowValue of (oColDiaFecha(oGridDias(Self))) to sFecha
                Get SelectedRowValue of (oColDiaPend(oGridDias(Self)))  to sPend
                If (Trim(sRec) = "") Procedure_Return
                Move (Replaces(",", sPend, "")) to sPend
                Move sPend to nPend

                Move ("¨Marcar el d¡a " + sFecha + " como liquidado?") to sMsg
                If (nPend > 0) Move ("El d¡a " + sFecha + " todav¡a tiene " + sPend + " horas sin liquidar.\n\n¨Marcarlo como liquidado de todas formas?") to sMsg
                Move (YesNo_Box(sMsg, "Liquidar d¡a", MBR_No)) to iResp
                If (iResp <> MBR_Yes) Procedure_Return

                Move ("UPDATE DIA SET COMPLETADO_SN = 'S' WHERE RECNUM = " + Trim(sRec)) to sQ
                Send EjecutarSQL sQ
                Send CargarDatos of oGridDias
            End_Procedure

            // Liquidar todas las actividades pendientes que cumplen el filtro
            Procedure LiquidarFiltrados
                String[][] aRes
                String     sQ sCond sMsg
                Integer    i iMax iRec iOk iResp
                Number     nHoras nTot
                Boolean    bErr

                Get fCondRegistro "R" False to sCond
                Move "SELECT R.RECNUM, (R.HH_MM + R.HH_GG) FROM REGISTRO R WHERE " to sQ
                Append sQ sCond " AND R.REPORTADO_SN = 'N'"
                Get fSQLMatriz sQ 2 to aRes

                Move (SizeOfArray(aRes) - 1) to iMax
                If (iMax < 0) Begin
                    Send Info_Box "No hay actividades pendientes con los filtros actuales." "Liquidar"
                    Procedure_Return
                End

                Move 0 to nTot
                For i from 0 to iMax
                    Move aRes[i][1] to nHoras
                    Add nHoras to nTot
                Loop

                Move "Se liquidar n " to sMsg
                Append sMsg (iMax + 1) " actividades (" nTot " horas) que cumplen los filtros.\n\n¨Continuar?"
                Move (YesNo_Box(sMsg, "Liquidar", MBR_No)) to iResp
                If (iResp <> MBR_Yes) Procedure_Return

                Move 0 to iOk
                For i from 0 to iMax
                    Move aRes[i][0] to iRec
                    Send Find_By_Recnum of oREGISTRO_DD REGISTRO.File_Number iRec
                    If (Found) Begin
                        Set Field_Changed_Value of oREGISTRO_DD Field REGISTRO.REPORTADO_SN to "S"
                        Send Request_Save of oREGISTRO_DD
                        Move (Err) to bErr
                        If (not(bErr)) Increment iOk
                    End
                Loop
                Send Clear of oREGISTRO_DD

                Send AplicarFiltros
                Move "Actividades liquidadas: " to sMsg
                Append sMsg iOk
                Send Info_Box sMsg "Liquidar"
            End_Procedure
        End_Object


        //=====================================================================
        // PESTA¥A 2: ANµLISIS DEL PERÖODO
        //=====================================================================
        Object oTabAnalisis is a dbTabView
            Set Label to "An lisis del per¡odo"

            Object oLblRango is a TextBox
                Set Location to 3 4
                Set Label to "Usa el rango Desde / Hasta de la pesta¤a Buscar (por defecto, el per¡odo abierto). La meta es por per¡odo."
                Set TextColor to clGray
            End_Object

            // Fila 1
            Object oKpiQ is a cBitKpi
                Set Location to 22 4
                Set Label to "Generado (Q)"
                Set Color to C_BIT_VERDE
            End_Object
            Object oKpiPctMeta is a cBitKpi
                Set Location to 22 84
                Set Label to "% de la meta"
                Set Color to clWhite
            End_Object
            Object oKpiFalta is a cBitKpi
                Set Location to 22 164
                Set Label to "Falta para meta (Q)"
                Set Color to C_BIT_SALMON
            End_Object
            Object oKpiProy is a cBitKpi
                Set Location to 22 244
                Set Label to "Proyecci¢n al cierre"
                Set Color to clWhite
            End_Object
            Object oKpiLiquido is a cBitKpi
                Set Location to 22 324
                Set Label to "L¡quido actual (-5%)"
                Set Color to C_BIT_VERDE
            End_Object
            Object oKpiQLiqA is a cBitKpi
                Set Location to 22 404
                Set Label to "Ya liquidado (Q)"
                Set Color to C_BIT_AQUA
            End_Object

            // Fila 2
            Object oKpiDiasTrab is a cBitKpi
                Set Location to 48 4
                Set Label to "D¡as trabajados"
                Set Color to clWhite
            End_Object
            Object oKpiHabRest is a cBitKpi
                Set Location to 48 84
                Set Label to "H biles restantes"
                Set Color to clWhite
            End_Object
            Object oKpiHrsNec is a cBitKpi
                Set Location to 48 164
                Set Label to "HH MM / d¡a necesarias"
                Set Color to C_BIT_AMARILLO
            End_Object
            Object oKpiPromDia is a cBitKpi
                Set Location to 48 244
                Set Label to "Promedio Q / d¡a"
                Set Color to clWhite
            End_Object
            Object oKpiHInv is a cBitKpi
                Set Location to 48 324
                Set Label to "Horas INV"
                Set Color to C_BIT_NARANJA
            End_Object
            Object oKpiPctInv is a cBitKpi
                Set Location to 48 404
                Set Label to "% horas INV"
                Set Color to C_BIT_NARANJA
            End_Object

            Object oBtnActAnalisis is a Button
                Set Size to 14 70
                Set Location to 22 700
                Set Label to "Actualizar"
                Procedure OnClick
                    Send RefrescarAnalisis
                End_Procedure
            End_Object

            Object oLblSemaforo is a TextBox
                Set Auto_Size_State to False
                Set Size to 30 200
                Set Location to 22 490
                Set Label to ""
                Set FontWeight to FW_BOLD
            End_Object

            //--- Por cliente ----------------------------------------------
            Object oLblCli is a TextBox
                Set Location to 66 4
                Set Label to "Por cliente"
                Set FontWeight to FW_BOLD
            End_Object

            Object oGridCli is a cBitGrid
                Set Size to 222 380
                Set Location to 76 4

                Object oColCCli is a cCJGridColumn
                    Set piWidth to 80
                    Set psCaption to "Cliente"
                End_Object
                Object oColCReg is a cCJGridColumn
                    Set piWidth to 50
                    Set psCaption to "Regs."
                End_Object
                Object oColCMM is a cBitColNum
                    Set piWidth to 60
                    Set psCaption to "HH MM"
                End_Object
                Object oColCGG is a cBitColNum
                    Set piWidth to 60
                    Set psCaption to "HH GG"
                End_Object
                Object oColCInv is a cBitColNum
                    Set piWidth to 60
                    Set psCaption to "HH INV"
                End_Object
                Object oColCQ is a cBitColNum
                    Set piWidth to 85
                    Set psCaption to "Valor Q"
                End_Object
                Object oColCPct is a cBitColNum
                    Set piWidth to 55
                    Set psCaption to "% total"
                End_Object
                Object oColCPend is a cBitColNum
                    Set piWidth to 75
                    Set psCaption to "Hrs. sin liquidar"
                    Procedure OnSetDisplayMetrics Handle hoGridItemMetrics Integer iRow String ByRef sValue
                        Forward Send OnSetDisplayMetrics hoGridItemMetrics iRow (&sValue)
                        If (Trim(Replaces("0", Replaces(".", Replaces(",", sValue, ""), ""), "")) <> "") ;
                            Set ComForeColor of hoGridItemMetrics to C_BIT_TXT_NARAN
                    End_Procedure
                End_Object

                Procedure CargarDatos
                    tDataSourceRow[] aData
                    String[][] aRes
                    String     sQ sCond
                    Integer    i iMax cCli cReg cMM cGG cInv cQ cPct cPend
                    Number     nQ nTotQ

                    Get piColumnId of oColCCli  to cCli
                    Get piColumnId of oColCReg  to cReg
                    Get piColumnId of oColCMM   to cMM
                    Get piColumnId of oColCGG   to cGG
                    Get piColumnId of oColCInv  to cInv
                    Get piColumnId of oColCQ    to cQ
                    Get piColumnId of oColCPct  to cPct
                    Get piColumnId of oColCPend to cPend

                    Get fCondFechaDia "D" to sCond
                    Move "SELECT R.CLIENTE, COUNT(*), SUM(R.HH_MM), SUM(R.HH_GG), ISNULL(SUM(X.INV), 0), " to sQ
                    Append sQ "SUM(R.HH_MM * " C_BIT_TARIFA_MM " + R.HH_GG * " C_BIT_TARIFA_GG "), "
                    Append sQ "SUM(CASE WHEN R.REPORTADO_SN = 'N' THEN R.HH_MM + R.HH_GG ELSE 0 END) "
                    Append sQ "FROM REGISTRO R INNER JOIN DIA D ON D.NUMERO = R.DIA "
                    Append sQ "LEFT JOIN (SELECT REGISTRO, SUM(HH_INV) AS INV FROM DETALLE GROUP BY REGISTRO) X ON X.REGISTRO = R.NUMERO "
                    Append sQ "WHERE " sCond " GROUP BY R.CLIENTE ORDER BY 6 DESC"
                    Get fSQLMatriz sQ 7 to aRes

                    Move 0 to nTotQ
                    Move (SizeOfArray(aRes) - 1) to iMax
                    For i from 0 to iMax
                        Move aRes[i][5] to nQ
                        Add nQ to nTotQ
                    Loop
                    For i from 0 to iMax
                        Move aRes[i][5] to nQ
                        Move aRes[i][0] to aData[i].sValue[cCli]
                        Move aRes[i][1] to aData[i].sValue[cReg]
                        Move aRes[i][2] to aData[i].sValue[cMM]
                        Move aRes[i][3] to aData[i].sValue[cGG]
                        Move aRes[i][4] to aData[i].sValue[cInv]
                        Move nQ         to aData[i].sValue[cQ]
                        If (nTotQ > 0) Move ((nQ / nTotQ) * 100) to aData[i].sValue[cPct]
                        Else           Move 0 to aData[i].sValue[cPct]
                        Move aRes[i][6] to aData[i].sValue[cPend]
                    Loop
                    Send ReInitializeData aData False
                End_Procedure
            End_Object

            //--- Por d¡a de la semana -------------------------------------
            Object oLblSem is a TextBox
                Set Location to 66 392
                Set Label to "Por d¡a de la semana (¨qu‚ d¡as rinden m s?)"
                Set FontWeight to FW_BOLD
            End_Object

            Object oGridSem is a cBitGrid
                Set Size to 80 383
                Set Location to 76 392

                Object oColSDia is a cCJGridColumn
                    Set piWidth to 90
                    Set psCaption to "D¡a"
                End_Object
                Object oColSDias is a cCJGridColumn
                    Set piWidth to 70
                    Set psCaption to "D¡as trab."
                End_Object
                Object oColSHoras is a cBitColNum
                    Set piWidth to 80
                    Set psCaption to "Horas total"
                End_Object
                Object oColSProm is a cBitColNum
                    Set piWidth to 90
                    Set psCaption to "Promedio / d¡a"
                End_Object
                Object oColSQ is a cBitColNum
                    Set piWidth to 90
                    Set psCaption to "Valor Q"
                End_Object

                Procedure CargarDatos
                    tDataSourceRow[] aData
                    String[][] aRes
                    String[]   aNombres
                    String     sQ sCond
                    Integer    i iMax iDia iDias cDia cDias cHoras cProm cQ
                    Number     nHoras

                    Move "LUNES"     to aNombres[0]
                    Move "MARTES"    to aNombres[1]
                    Move "MIERCOLES" to aNombres[2]
                    Move "JUEVES"    to aNombres[3]
                    Move "VIERNES"   to aNombres[4]
                    Move "SABADO"    to aNombres[5]
                    Move "DOMINGO"   to aNombres[6]

                    Get piColumnId of oColSDia   to cDia
                    Get piColumnId of oColSDias  to cDias
                    Get piColumnId of oColSHoras to cHoras
                    Get piColumnId of oColSProm  to cProm
                    Get piColumnId of oColSQ     to cQ

                    Get fCondFechaDia "D" to sCond
                    Move "SELECT DATEDIFF(DAY, '19000101', D.FECHA) % 7, COUNT(DISTINCT D.NUMERO), SUM(R.HH_MM + R.HH_GG), " to sQ
                    Append sQ "SUM(R.HH_MM * " C_BIT_TARIFA_MM " + R.HH_GG * " C_BIT_TARIFA_GG ") "
                    Append sQ "FROM DIA D INNER JOIN REGISTRO R ON R.DIA = D.NUMERO "
                    Append sQ "WHERE " sCond " GROUP BY DATEDIFF(DAY, '19000101', D.FECHA) % 7 ORDER BY 1"
                    Get fSQLMatriz sQ 4 to aRes

                    Move (SizeOfArray(aRes) - 1) to iMax
                    For i from 0 to iMax
                        Move aRes[i][0] to iDia
                        Move aRes[i][1] to iDias
                        Move aRes[i][2] to nHoras
                        If ((iDia >= 0) and (iDia <= 6)) Move aNombres[iDia] to aData[i].sValue[cDia]
                        Move iDias  to aData[i].sValue[cDias]
                        Move nHoras to aData[i].sValue[cHoras]
                        If (iDias > 0) Move (nHoras / iDias) to aData[i].sValue[cProm]
                        Else           Move 0 to aData[i].sValue[cProm]
                        Move aRes[i][3] to aData[i].sValue[cQ]
                    Loop
                    Send ReInitializeData aData False
                End_Procedure
            End_Object

            //--- Avance diario acumulado vs meta lineal ---------------------
            Object oLblDiario is a TextBox
                Set Location to 160 392
                Set Label to "Avance diario: acumulado vs meta lineal"
                Set FontWeight to FW_BOLD
            End_Object

            Object oGridDiario is a cBitGrid
                Set Size to 128 383
                Set Location to 170 392

                Object oColXFecha is a cCJGridColumn
                    Set piWidth to 70
                    Set psCaption to "Fecha"
                End_Object
                Object oColXDia is a cCJGridColumn
                    Set piWidth to 75
                    Set psCaption to "D¡a"
                End_Object
                Object oColXQ is a cBitColNum
                    Set piWidth to 70
                    Set psCaption to "Q del d¡a"
                End_Object
                Object oColXAcum is a cBitColNum
                    Set piWidth to 80
                    Set psCaption to "Acumulado"
                End_Object
                Object oColXIdeal is a cBitColNum
                    Set piWidth to 80
                    Set psCaption to "Meta lineal"
                End_Object
                Object oColXDif is a cBitColNum
                    Set piWidth to 70
                    Set psCaption to "Diferencia"
                    Procedure OnSetDisplayMetrics Handle hoGridItemMetrics Integer iRow String ByRef sValue
                        Forward Send OnSetDisplayMetrics hoGridItemMetrics iRow (&sValue)
                        If (Left(Trim(sValue), 1) = "-") Set ComForeColor of hoGridItemMetrics to C_BIT_TXT_ROJO
                        Else Set ComForeColor of hoGridItemMetrics to C_BIT_TXT_VERDE
                    End_Procedure
                End_Object

                Procedure CargarDatos
                    tDataSourceRow[] aData
                    String[][] aRes 
                    String[][] aHab
                    String     sQ sCond sIni sFin sHab
                    Integer    i iMax iHabiles cFecha cDia cQ cAcum cIdeal cDif
                    Number     nQ nAcum nIdeal nPorDia

                    Get piColumnId of oColXFecha to cFecha
                    Get piColumnId of oColXDia   to cDia
                    Get piColumnId of oColXQ     to cQ
                    Get piColumnId of oColXAcum  to cAcum
                    Get piColumnId of oColXIdeal to cIdeal
                    Get piColumnId of oColXDif   to cDif

                    // Meta repartida en partes iguales por d¡a h bil del rango
                    Get psDesde to sIni
                    Get psHasta to sFin
                    Move 0 to iHabiles
                    If ((sIni <> "") and (sFin <> "")) Begin
                        Get fSQLHabiles sIni sFin to sHab
                        Get fSQLMatriz ("SELECT " + sHab) 1 to aHab
                        If (SizeOfArray(aHab) > 0) Move aHab[0][0] to iHabiles
                    End
                    Move 0 to nPorDia
                    If (iHabiles > 0) Move (C_BIT_META_Q / iHabiles) to nPorDia

                    Get fCondFechaDia "D" to sCond
                    Move "SELECT CONVERT(VARCHAR(10), D.FECHA, 103), D.NOMBRE, " to sQ
                    Append sQ "SUM(R.HH_MM * " C_BIT_TARIFA_MM " + R.HH_GG * " C_BIT_TARIFA_GG "), "
                    Append sQ "CASE WHEN DATEDIFF(DAY, '19000101', D.FECHA) % 7 < 5 THEN 1 ELSE 0 END "
                    Append sQ "FROM DIA D INNER JOIN REGISTRO R ON R.DIA = D.NUMERO "
                    Append sQ "WHERE " sCond " GROUP BY D.FECHA, D.NOMBRE ORDER BY D.FECHA"
                    Get fSQLMatriz sQ 4 to aRes

                    Move 0 to nAcum
                    Move 0 to nIdeal
                    Move (SizeOfArray(aRes) - 1) to iMax
                    For i from 0 to iMax
                        Move aRes[i][2] to nQ
                        Add nQ to nAcum
                        If (aRes[i][3] = "1") Move (nIdeal + nPorDia) to nIdeal
                        Move aRes[i][0]       to aData[i].sValue[cFecha]
                        Move aRes[i][1]       to aData[i].sValue[cDia]
                        Move nQ               to aData[i].sValue[cQ]
                        Move nAcum            to aData[i].sValue[cAcum]
                        Move nIdeal           to aData[i].sValue[cIdeal]
                        Move (nAcum - nIdeal) to aData[i].sValue[cDif]
                    Loop
                    Send ReInitializeData aData False
                End_Procedure
            End_Object

            //--- Indicadores ------------------------------------------------
            Procedure CargarIndicadores
                String[][] aRes
                String     sQ sCond sCond2 sIni sFin sHabTot sHabRest
                Number     nMM nGG nQ nQLiq nInv nPct nFalta nProy nPromDia nHrsNec nPctInv
                Integer    iDiasTrab iHabTot iHabRest

                Get fCondFechaDia "D"  to sCond
                Get fCondFechaDia "D2" to sCond2
                Get psDesde to sIni
                Get psHasta to sFin

                Move "0" to sHabTot
                Move "0" to sHabRest
                If ((sIni <> "") and (sFin <> "")) Begin
                    Get fSQLHabiles sIni sFin to sHabTot
                    Get fSQLHabiles "CAST(GETDATE() AS DATE)" sFin to sHabRest
                End

                Move "SELECT ISNULL(SUM(R.HH_MM), 0), ISNULL(SUM(R.HH_GG), 0), " to sQ
                Append sQ "ISNULL(SUM(CASE WHEN R.REPORTADO_SN = 'S' THEN R.HH_MM * " C_BIT_TARIFA_MM " + R.HH_GG * " C_BIT_TARIFA_GG " ELSE 0 END), 0), "
                Append sQ "COUNT(DISTINCT D.NUMERO), "
                Append sQ "ISNULL((SELECT SUM(DT.HH_INV) FROM DETALLE DT INNER JOIN REGISTRO R2 ON R2.NUMERO = DT.REGISTRO "
                Append sQ "INNER JOIN DIA D2 ON D2.NUMERO = R2.DIA WHERE " sCond2 "), 0), "
                Append sQ sHabTot ", " sHabRest " "
                Append sQ "FROM REGISTRO R INNER JOIN DIA D ON D.NUMERO = R.DIA WHERE " sCond
                Get fSQLMatriz sQ 7 to aRes
                If (SizeOfArray(aRes) = 0) Procedure_Return

                Move aRes[0][0] to nMM
                Move aRes[0][1] to nGG
                Move aRes[0][2] to nQLiq
                Move aRes[0][3] to iDiasTrab
                Move aRes[0][4] to nInv
                Move aRes[0][5] to iHabTot
                Move aRes[0][6] to iHabRest

                Move ((nMM * C_BIT_TARIFA_MM) + (nGG * C_BIT_TARIFA_GG)) to nQ
                Move ((nQ / C_BIT_META_Q) * 100) to nPct
                Move (C_BIT_META_Q - nQ) to nFalta
                If (nFalta < 0) Move 0 to nFalta

                Move 0 to nPromDia
                If (iDiasTrab > 0) Move (nQ / iDiasTrab) to nPromDia
                Move (nQ + (nPromDia * iHabRest)) to nProy

                Move 0 to nHrsNec
                If (iHabRest > 0) Move ((nFalta / C_BIT_TARIFA_MM) / iHabRest) to nHrsNec

                Move 0 to nPctInv
                If ((nMM + nGG + nInv) > 0) Move ((nInv / (nMM + nGG + nInv)) * 100) to nPctInv

                Send Mostrar of oKpiQ        nQ                          2
                Send Mostrar of oKpiPctMeta  nPct                        1
                Send Mostrar of oKpiFalta    nFalta                      2
                Send Mostrar of oKpiProy     nProy                       2
                Send Mostrar of oKpiLiquido  (nQ * (1 - C_BIT_IMPUESTO)) 2
                Send Mostrar of oKpiQLiqA    nQLiq                       2
                Send Mostrar of oKpiDiasTrab iDiasTrab                   0
                Send Mostrar of oKpiHabRest  iHabRest                    0
                Send Mostrar of oKpiHrsNec   nHrsNec                     2
                Send Mostrar of oKpiPromDia  nPromDia                    2
                Send Mostrar of oKpiHInv     nInv                        2
                Send Mostrar of oKpiPctInv   nPctInv                     1

                If (nProy >= C_BIT_META_Q) Begin
                    Set Label     of oLblSemaforo to "A este ritmo SÖ llega a la meta."
                    Set TextColor of oLblSemaforo to C_BIT_TXT_VERDE
                    Set Color     of oKpiProy     to C_BIT_VERDE
                End
                Else Begin
                    Set Label     of oLblSemaforo to "A este ritmo NO llega a la meta: suba las horas MM por d¡a."
                    Set TextColor of oLblSemaforo to C_BIT_TXT_ROJO
                    Set Color     of oKpiProy     to C_BIT_SALMON
                End
            End_Procedure

            Procedure RefrescarAnalisis
                Send CargarIndicadores
                Send RefrescarSiVisible of oGridCli
                Send RefrescarSiVisible of oGridSem
                Send RefrescarSiVisible of oGridDiario
            End_Procedure
        End_Object
    End_Object


    //=========================================================================
    // PROCEDIMIENTOS DE NIVEL VISTA
    //=========================================================================
    Procedure RefrescarControl
        Send RefrescarSiVisible of (oGridDias(oTabBuscar(oTabs(Self))))
    End_Procedure

    Procedure AplicarFiltros
        Handle  hoGrid
        Boolean bCreado
        Send Rebuild_Constraints of oREGISTRO_DD
        Move (oGridReg(oTabBuscar(oTabs(Self)))) to hoGrid
        Get IsComObjectCreated of hoGrid to bCreado
        If (bCreado) Send MovetoFirstRow of hoGrid
        Send RefrescarControl
        Send RefrescarAnalisis of (oTabAnalisis(oTabs(Self)))
    End_Procedure

    // Liquida ("S") o revierte ("N") la actividad seleccionada
    Procedure CambiarLiquidacion String sNuevo
        Boolean bHay bErr
        Get HasRecord of oREGISTRO_DD to bHay
        If (not(bHay)) Begin
            Send Info_Box "Seleccione una actividad." "Liquidar"
            Procedure_Return
        End
        If (REGISTRO.REPORTADO_SN = sNuevo) Procedure_Return

        Set Field_Changed_Value of oREGISTRO_DD Field REGISTRO.REPORTADO_SN to sNuevo
        Send Request_Save of oREGISTRO_DD
        Move (Err) to bErr
        If (not(bErr)) Send RefrescarControl
    End_Procedure

Cd_End_Object
