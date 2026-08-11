Use Windows.pkg
Use DFClient.pkg
Use ieframe.pkg
Use REGISTROS_HTML.inc

Deferred_View Activate_RGSTR_MN for ;
Object RGSTR_MN is a dbView

    Set Border_Style to Border_Thick
    Set Size to 200 300
    Set Location to 2 2
    Set Label to "RGSTR_MN"
    
    // ======================== DDOs ========================
    Object oDIA_DD is a DIA_DataDictionary
    End_Object
    Object oREGISTRO_DD is a REGISTRO_DataDictionary
        Set DDO_Server to oDIA_DD
        Set Constrain_file to DIA.File_number
    End_Object
    Object oDETALLE_DD is a DETALLE_DataDictionary
        Set DDO_Server to oREGISTRO_DD
        Set Constrain_file to REGISTRO.File_number
    End_Object
    Set Main_DD to oDIA_DD
    Set Server to oDIA_DD
    
    

    // ========== BROWSER (ocupa toda la vista) ==========
    Object oBrowser is a cComWebBrowser
        Set Size to 380 760
        Set Location to 10 10
        Set peAnchors to anAll

        Procedure OnCreate
            Forward Send OnCreate
            Set ComSilent to True
        End_Procedure

        // HTML completamente cargado -> enviamos datos iniciales
        Procedure OnComDocumentComplete Variant llpDisp Variant llURL
            String sURL
            Move llURL to sURL
            If (Pos("vista_web_registros.html", sURL) > 0) Begin
                Send DoPushStatus of (Parent(Self)) "Conectado" "ok"
                Send DoLoadDays of (Parent(Self))
            End
        End_Procedure
//        Procedure OnComDocumentComplete Variant llpDisp Variant llURL
//            String sUrl
//        
//            Move llURL to sUrl
////            Showln sUrl
//            Send DoLoadDays of (Parent(Self))
//            Procedure_Return
//        End_Procedure

        // Captura comandos vdf:// desde el HTML
        Procedure OnComBeforeNavigate2 Variant llpDisp Variant llURL Variant llFlags ;
            Variant llTargetFrameName Variant llPostData Variant llHeaders Boolean ByRef llCancel
            String sURL
            Move llURL to sURL
            If (Pos("vdf://", sURL) > 0) Begin
                Move True to llCancel
                Send DoProcessCommand of (Parent(Self)) (Trim(sURL))
            End
        End_Procedure
    End_Object

    // ====== HELPERS ======

    Function JSEscape String sIn Returns String
        String sOut
        Move sIn to sOut
        Move (Replace("\", sOut, "\\")) to sOut
        Move (Replace("'", sOut, "\'")) to sOut
        Move (Replace(Character(13), sOut, "")) to sOut
        Move (Replace(Character(10), sOut, " ")) to sOut
        Function_Return sOut
    End_Function

    Procedure DoPushStatus String sMsg String sType
        String sJS sEsc sEscType
        Move (JSEscape(Self, sMsg)) to sEsc
        Move (JSEscape(Self, sType)) to sEscType
        Move ("javascript:dfSetStatus('" + sEsc + "','" + sEscType + "')") to sJS
        Send ComNavigate of oBrowser sJS 0 0 0 0
    End_Procedure

    // Parseo de parametros vdf://
    Procedure DoParseVDF String sQuery String ByRef sId String ByRef sNombre ;
        String ByRef sCliente String ByRef sDesc String ByRef sHoras String ByRef sDia
        String sPair sKey sVal
        Move "" to sId
        Move "" to sNombre
        Move "" to sCliente
        Move "" to sDesc
        Move "" to sHoras
        Move "" to sDia

        While (sQuery <> "")
            If (Pos("&", sQuery) > 0) Begin
                Move (Left(sQuery, (Pos("&", sQuery) - 1))) to sPair
                Move (Right(sQuery, (Length(sQuery) - Pos("&", sQuery)))) to sQuery
            End
            Else Begin
                Move sQuery to sPair
                Move "" to sQuery
            End
            If (Pos("=", sPair) > 0) Begin
                Move (Left(sPair, (Pos("=", sPair) - 1))) to sKey
                Move (Right(sPair, (Length(sPair) - Pos("=", sPair)))) to sVal
                If (sKey = "id")      Move sVal to sId
                Else If (sKey = "nombre")  Move sVal to sNombre
                Else If (sKey = "cliente") Move sVal to sCliente
                Else If (sKey = "desc")    Move sVal to sDesc
                Else If (sKey = "horas")   Move sVal to sHoras
                Else If (sKey = "dia")     Move sVal to sDia
            End
        Loop
    End_Procedure

    // Router de comandos vdf://
    Procedure DoProcessCommand String sURL
        String sCmd sRest sId sNombre sCliente sDesc sHoras sDia
        Move (Replace("vdf://", sURL, "")) to sURL
        If (Pos("?", sURL) > 0) Begin
            Move (Left(sURL, (Pos("?", sURL) - 1))) to sCmd
            Move (Right(sURL, (Length(sURL) - Pos("?", sURL)))) to sRest
        End
        Else Begin
            Move sURL to sCmd
            Move "" to sRest
        End

        If (sCmd = "SeleccionarDia") Begin
            Send DoParseVDF sRest sId sNombre sCliente sDesc sHoras sDia
            Send DoLoadRegistros sId
        End
        Else If (sCmd = "NuevoDia") Begin
            Send DoParseVDF sRest sId sNombre sCliente sDesc sHoras sDia
            Send DoCrearDia sNombre
        End
        Else If (sCmd = "NuevoRegistro") Begin
            Send DoParseVDF sRest sId sNombre sCliente sDesc sHoras sDia
            Send DoCrearRegistro sDia sCliente sDesc sHoras
        End
        Else If (sCmd = "EditarRegistro") Begin
            Send DoParseVDF sRest sId sNombre sCliente sDesc sHoras sDia
            Send DoPushStatus ("EditarRegistro id=" + sId) "ok"
        End
    End_Procedure

    // ====== CARGA DE DATOS HACIA EL HTML ======

    // Sidebar: lista de dias
    Procedure DoLoadDays
        String sSQL sNum sNom sFec sHTML sJS sEsc
        Handle hdbc hstmt
        Integer iArgSize
        
//        Showln "ENTRO A DOLOADDAYS"

        Get_Argument_Size to iArgSize
        If (iArgSize < 500000) Set_Argument_Size 500000

        Move "" to sHTML
        SQLConnect "MSSQLDRV" "RICARDO;trusted_connection=yes;Database=BITACORA;" to hdbc
        If (hdbc <> 0) Begin
            SQLOpen hdbc to hstmt
            Move " SELECT NUMERO, NOMBRE, CONVERT(VARCHAR(10),FECHA,103) FROM DIA ORDER BY FECHA DESC " to sSQL
            SQLExecDirect hstmt sSQL
            Repeat
                SQLFetch hstmt
                If (SQLResult <> 0) Begin
                Get SQLColumnValue of hstmt 1 to sNum
                Get SQLColumnValue of hstmt 2 to sNom
                Get SQLColumnValue of hstmt 3 to sFec
                Append sHTML "<div class='day-item' data-id='" sNum "' onclick='seleccionarDia(" sNum ")'>"
                Append sHTML "<span>" (ToANSI(sNom)) "</span>"
                Append sHTML "<span class='day-badge'>" sFec "</span>"
                Append sHTML "</div>"
                End 
            Until (SQLResult = 0)  
            SQLClose hstmt
            SQLDisconnect hdbc
        End

        Move (JSEscape(Self, sHTML)) to sEsc
        Move ("javascript:dfLoadDays('" + sEsc + "')") to sJS
        Send ComNavigate of oBrowser sJS 0 0 0 0
        
//        Move "javascript:document.title='HOLA';" to sJS
//        Send ComNavigate of oBrowser sJS 0 0 0 0

        Send DoPushStatus "Dias cargados" "ok"
        Set_Argument_Size iArgSize
    End_Procedure

    // Panel derecho: registros del dia seleccionado
    Procedure DoLoadRegistros String sDiaNum
        String sSQL sNum sCli sDes sHrs sTitulo sNom sFec sHTML sJS sEsc sEscTit
        Handle hdbc hstmt
        Integer iRow iArgSize

        Get_Argument_Size to iArgSize
        If (iArgSize < 500000) Set_Argument_Size 500000

        SQLConnect "MSSQLDRV" "RICARDO;trusted_connection=yes;Database=BITACORA;" to hdbc
        If (hdbc <> 0) Begin
            SQLOpen hdbc to hstmt

            // Info del dia
            Move (" SELECT NOMBRE, CONVERT(VARCHAR(10),FECHA,103) FROM DIA WHERE NUMERO = " + sDiaNum) to sSQL
            SQLExecDirect hstmt sSQL
            SQLFetch hstmt
            If (SQLResult <> 0) Begin
                Get SQLColumnValue of hstmt 1 to sNom
                Get SQLColumnValue of hstmt 2 to sFec
                Move (ToANSI(sNom) + " - " + sFec) to sTitulo
            End
            Else Move ("Dia #" + sDiaNum) to sTitulo
            SQLClose hstmt

            // Registros del dia
            SQLOpen hdbc to hstmt
            Move (" SELECT R.NUMERO, R.CLIENTE, R.DESCRIPCION, ISNULL(SUM(D.HH_GG+D.HH_MM),0) " + ;
                   " FROM REGISTRO R LEFT JOIN DETALLE D ON D.REGISTRO = R.NUMERO " + ;
                   " WHERE R.DIA = " + sDiaNum + " GROUP BY R.NUMERO, R.CLIENTE, R.DESCRIPCION ORDER BY R.NUMERO") to sSQL
            SQLExecDirect hstmt sSQL
            Move "" to sHTML
            Move 0 to iRow
            Repeat
                SQLFetch hstmt
                If (SQLResult = 0) Break
                Move (ToOEM(hstmt)) to hstmt
                Get SQLColumnValue of hstmt 1 to sNum
                Get SQLColumnValue of hstmt 2 to sCli
                Get SQLColumnValue of hstmt 3 to sDes
                Get SQLColumnValue of hstmt 4 to sHrs
                Append sHTML "<tr onclick='seleccionarRegistro(" sNum ")'>"
                Append sHTML "<td>" (ToANSI(sCli)) "</td>"
                Append sHTML "<td>" (ToANSI(sDes)) "</td>"
                Append sHTML "<td>" sHrs "</td>"
                Append sHTML "<td style='color:#64748b;font-size:11px'>Click para editar</td>"
                Append sHTML "</tr>"
                Increment iRow
            Until (False)

            If (iRow = 0) Begin
                Append sHTML "<tr><td colspan='4' class='placeholder'>Sin registros para este dia</td></tr>"
            End

            SQLClose hstmt
            SQLDisconnect hdbc
        End
        Else Begin
            Move "Error de conexion SQL" to sTitulo
            Move "<tr><td colspan='4' class='placeholder'>Error de conexion</td></tr>" to sHTML
        End

        // Push registros
        Move (JSEscape(Self, sTitulo)) to sEscTit
        Move (JSEscape(Self, sHTML)) to sEsc
        Move ("javascript:dfLoadRegistros('" + sEscTit + "','" + sEsc + "')") to sJS
        Send ComNavigate of oBrowser sJS 0 0 0 0

        // Highlight dia activo
        Move ("javascript:dfHighlightDay(" + sDiaNum + ")") to sJS
        Send ComNavigate of oBrowser sJS 0 0 0 0

        Send DoPushStatus ("Registros cargados: " + String(iRow)) "ok"
        Set_Argument_Size iArgSize
    End_Procedure

    // ====== CREACION DE REGISTROS ======

    Procedure DoCrearDia String sNombre
        If (Trim(sNombre) = "") Begin
            Send DoPushStatus "Error: nombre requerido" "error"
            Procedure_Return
        End
        Send DoPushStatus "Creando dia: " sNombre "ok"

        Clear DIA
        Move sNombre to DIA.NOMBRE
        Sysdate DIA.FECHA
        Send Request_Save of oDIA_DD

        Send DoLoadDays
    End_Procedure

    Procedure DoCrearRegistro String sDia String sCliente String sDesc String sHoras
        Number nHoras
        If (Trim(sDia) = "" or Trim(sCliente) = "" or Trim(sDesc) = "" or sHoras = "") Begin
            Send DoPushStatus "Error: todos los campos son requeridos" "error"
            Procedure_Return
        End
        Move sHoras to nHoras
        Send DoPushStatus "Creando registro..." "ok"

        // Crear REGISTRO
        Clear REGISTRO
        Move sDia to REGISTRO.DIA
        Move sCliente to REGISTRO.CLIENTE
        Move sDesc to REGISTRO.DESCRIPCION
        Move "N" to REGISTRO.REPORTADO_SN
        Send Request_Save of oREGISTRO_DD

        // Crear DETALLE
        Clear DETALLE
        Move REGISTRO.NUMERO to DETALLE.REGISTRO
        Move nHoras to DETALLE.HH_GG
        Move 0 to DETALLE.HH_MM
        Move sDesc to DETALLE.DESCRIPCION
        Send Request_Save of oDETALLE_DD

        Send DoLoadRegistros sDia
    End_Procedure

    // ====== ACTIVACION ======
    Procedure Activate
        String sFolder sPath
        Forward Send Activate

        Get psHome of (phoWorkspace(ghoApplication)) to sFolder
        If (Right(sFolder, 1) = "\") Move (Left(sFolder, (Length(sFolder) -1))) to sFolder
        Move (sFolder + "\Reportes\vista_web_registros.html") to sPath

        Send GenerarHTMLInterfaz sPath
        Send ComNavigate of oBrowser sPath 0 0 0 0
//        Move ("file:///" + Replace("\", sPath, "/")) to sPath
//        Send ComNavigate of oBrowser sPath 0 0 0 0 OnComBeforeNavigate2
    End_Procedure


Cd_End_Object
