Use Windows.pkg
Use DFClient.pkg
Use dfTable.pkg
Use CLIENTE.dd
Use ACTIVIDAD.dd

Deferred_View Activate_ACTIVIDADES for ;
Object ACTIVIDADES is a dbView
    Object oCLIENTE_DD is a CLIENTE_DataDictionary
    End_Object

    Object oACTIVIDAD_DD is a ACTIVIDAD_DataDictionary
        Set Constrain_file to CLIENTE.File_number
        Set DDO_Server to oCLIENTE_DD
    End_Object

    Set Main_DD to oCLIENTE_DD
    Set Server to oCLIENTE_DD

    Set Size to 233 541
    Set Location to 2 2
    Set Label to "ACTIVIDADES"
    Set Color to 16772313

    Object oDbContainer3d1 is a dbContainer3d
        Set Size to 203 455
        Set Location to 11 17

        Object oDbGrid1 is a dbGrid
            Set Size to 53 156
            Set Location to 5 16
            Set CurrentCellColor to clYellow
            Set CurrentRowColor to clAqua
            Set Wrap_State to True 

            Begin_Row
                Entry_Item CLIENTE.NOMBRE
            End_Row

            Set Form_Width 0 to 148
            Set Header_Label 0 to "CLIENTE"
        End_Object

        Object oDbGrid2 is a dbGrid
            Set Server to oACTIVIDAD_DD
            Set Size to 116 299
            Set Location to 66 84
            Set Wrap_State to True 
            Set CurrentCellColor to clAqua
            Set CurrentRowColor to clYellow

            Begin_Row
                Entry_Item ACTIVIDAD.DESCRIPCION
            End_Row

            Set Main_File to ACTIVIDAD.File_Number
            
            Set Form_Width 0 to 290
            Set Header_Label 0 to "DESCRIPCION"
            Set Column_CapsLock_State 0 to True
        End_Object
    End_Object

Cd_End_Object
