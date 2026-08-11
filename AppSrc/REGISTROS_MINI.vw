Use Windows.pkg
Use DFClient.pkg
Use DIA.dd
Use ieframe.pkg

Deferred_View Activate_REGISTROS_MINI for ;
Object REGISTROS_MINI is a dbView
    Set Size to 200 500
    Set Label to "Mini Editor de Nombre"

    Object oDIA_DD is a DIA_DataDictionary
    End_Object
    Set Main_DD to oDIA_DD
    Set Server to oDIA_DD

    Object oBrowser is a cComWebBrowser
        Set Size to 180 480
        Set Location to 10 10

        Procedure OnCreate
            Forward Send OnCreate
            Set ComSilent to True
        End_Procedure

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

    Procedure DoProcessCommand String sURL
        String sCmd sRest
        Move (Replace("vdf://", sURL, "")) to sURL
        If (Pos("?", sURL) > 0) Begin
            Move (Left(sURL, (Pos("?", sURL) - 1))) to sCmd
            Move (Right(sURL, (Length(sURL) - Pos("?", sURL)))) to sRest
        End
        Else Begin
            Move sURL to sCmd
            Move "" to sRest
        End

        If (sCmd = "GuardarNombre") Begin
            Send DoGuardarNombre sRest
        End
    End_Procedure

    Procedure DoGuardarNombre String sNombre
        Clear DIA
        Move sNombre to DIA.NOMBRE
        Sysdate DIA.FECHA
        Send Request_Save of oDIA_DD
        Send ComNavigate of oBrowser "javascript:alert('Guardado!')" 0 0 0 0
    End_Procedure

    Procedure Activate
        String sFolder sPath
        Forward Send Activate

        Get psHome of (phoWorkspace(ghoApplication)) to sFolder
        If (Right(sFolder, 1) = "\") Move (Left(sFolder, (Length(sFolder) -1))) to sFolder
        Move (sFolder + "\Reportes\mini_nombre.html") to sPath

        Send GenerarHTMLMini sPath
        Send ComNavigate of oBrowser sPath 0 0 0 0
    End_Procedure

    Procedure GenerarHTMLMini String sPath
        Direct_Output sPath
        Writeln "<!DOCTYPE html>"
        Writeln "<html><head><meta charset='UTF-8'>"
        Writeln "<style>body{font-family:Arial;padding:20px}input{padding:8px;width:250px}button{padding:8px 16px;margin-left:8px}</style>"
        Writeln "</head><body>"
        Writeln "<h3>Cambiar Nombre</h3>"
        Writeln "<input id='txtNombre' placeholder='Nuevo nombre...'>"
        Writeln "<button onclick='guardar()'>Guardar</button>"
        Writeln "<script>"
        Writeln "function guardar(){"
        Writeln "  var n = document.getElementById('txtNombre').value;"
        Writeln "  if(!n) return;"
        Writeln "  window.location.href = 'vdf://GuardarNombre?' + encodeURIComponent(n);"
        Writeln "}"
        Writeln "</script>"
        Writeln "</body></html>"
        Close_Output
    End_Procedure

End_Object

Cd_End_Object
