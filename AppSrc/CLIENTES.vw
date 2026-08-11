Use Windows.pkg
Use DFClient.pkg
Use dfTable.pkg
Use CLIENTE.dd
Use ACTIVIDAD.dd

Deferred_View Activate_CLIENTES for ;
Object CLIENTES is a dbView
    Object oCLIENTE_DD is a CLIENTE_DataDictionary
    End_Object

    Object oACTIVIDAD_DD is a ACTIVIDAD_DataDictionary
        Set Constrain_file to CLIENTE.File_number
        Set DDO_Server to oCLIENTE_DD
    End_Object

    Set Main_DD to oCLIENTE_DD
    Set Server to oCLIENTE_DD

    Set Size to 136 355
    Set Location to 2 2
    Set Label to "CLIENTES"
    Set Color to 16772313

    Object oDbContainer3d1 is a dbContainer3d
        Set Size to 117 307
        Set Location to 9 21

        Object oDbGrid1 is a dbGrid
            Set Size to 93 240
            Set Location to 11 22
            Set Wrap_State to True 
            Set CurrentCellColor to clAqua
            Set CurrentRowColor to clYellow

            Begin_Row
                Entry_Item CLIENTE.NUMERO
                Entry_Item CLIENTE.CLAVE
                Entry_Item CLIENTE.NOMBRE
            End_Row

            Set Main_File to CLIENTE.File_Number

            Set Form_Width 0 to 18
            Set Header_Label 0 to "#"
            Set Column_Shadow_State item 0 to True 
            
            Set Form_Width 1 to 60
            Set Header_Label 1 to "CLAVE"
            Set Column_CapsLock_State 1 to True
            Set Form_Width 2 to 150
            Set Header_Label 2 to "NOMBRE"
            Set Column_CapsLock_State 2 to True
        End_Object
    End_Object

Cd_End_Object
