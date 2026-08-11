Use Windows.pkg
Use DFClient.pkg
Use USUARIO.dd
Use DFEntry.pkg

Deferred_View Activate_USUARIOS for ;
Object USUARIOS is a dbView
    Object oUSUARIO_DD is a USUARIO_DataDictionary
    End_Object

    Set Main_DD to oUSUARIO_DD
    Set Server to oUSUARIO_DD

    Set Border_Style to Border_Thick
    Set Size to 83 330
    Set Location to 2 2
    Set Label to "USUARIOS"

    Object oUSUARIO_USUARIO is a dbForm
        Entry_Item USUARIO.USUARIO
        Set Location to 14 97
        Set Size to 13 66
        Set Label to "USUARIO:"
        Set Prompt_Button_Mode to True 
        Set Prompt_Object to usuarios_sl
    End_Object

    Object oUSUARIO_NOMBRE_COMPLETO is a dbForm
        Entry_Item USUARIO.NOMBRE_COMPLETO
        Set Location to 29 97
        Set Size to 13 186
        Set Label to "NOMBRE:"
    End_Object

    Object oUSUARIO_CLAVE is a dbForm
        Entry_Item USUARIO.CLAVE
        Set Location to 44 97
        Set Size to 13 184
        Set Label to "CLAVE:"
    End_Object

Cd_End_Object
