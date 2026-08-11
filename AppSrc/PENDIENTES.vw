Use Windows.pkg
Use DFClient.pkg
Use dfTable.pkg
Use CLIENTE.dd
Use PENDIENTES.dd
Use PENDIENTES_D.dd
Use ACTIVIDAD.dd

Deferred_View Activate_PENDIENTES for ;
Object PENDIENTES is a dbView
    Object oCLIENTE_DD is a CLIENTE_DataDictionary
    End_Object

    Object oACTIVIDAD_DD is a ACTIVIDAD_DataDictionary
        Set Constrain_file to CLIENTE.File_number
        Set DDO_Server to oCLIENTE_DD
    End_Object

    Object oPENDIENTES_DD is a PENDIENTES_DataDictionary
        Set Constrain_file to CLIENTE.File_number
        Set DDO_Server to oCLIENTE_DD
    End_Object

    Object oPENDIENTES_D_DD is a PENDIENTES_D_DataDictionary
        Set Constrain_file to PENDIENTES.File_number
        Set DDO_Server to oPENDIENTES_DD
    End_Object

    Set Main_DD to oCLIENTE_DD
    Set Server to oCLIENTE_DD

    Set Size to 305 512
    Set Location to -7 -4
    Set Label to "PENDIENTES"
    
    Object oDbGrid3 is a dbGrid
        Set Size to 61 226
        Set Location to 4 29
        Set CurrentRowColor to clAqua
        Set CurrentCellColor to clWhite
        Set Border_Style to Border_Normal

        Begin_Row
            Entry_Item CLIENTE.NUMERO
            Entry_Item CLIENTE.NOMBRE
        End_Row

        Set Main_File to CLIENTE.File_Number
        Set Form_Width 0 to 20
        Set Header_Label 0 to "#"
        Set Form_Width 1 to 194
        Set Header_Label 1 to "NOMBRE"
    End_Object

    Object oDbGrid1 is a dbGrid
        Set Server to oPENDIENTES_DD
        Set Size to 100 281
        Set Location to 73 103
        Set CurrentRowColor to clAqua
        Set CurrentCellColor to clYellow
//        Set Wrap_State to True 

        Begin_Row
            Entry_Item PENDIENTES.DESCRIPCION
            Entry_Item PENDIENTES.TERMINADO_SN
        End_Row

        Set Main_File to PENDIENTES.File_Number

        Set Form_Width 0 to 204
        Set Header_Label 0 to "Descripcion"
        Set Form_Width 1 to 60
        Set Header_Label 1 to "Terminado?"
        Set Column_CheckBox_State 1 to True
        Set Border_Style to Border_Normal
    End_Object

    Object oDbGrid2 is a dbGrid
        Set Size to 100 281
        Set Location to 184 212
        Set Entry_msg to Entrada
        Procedure Entrada 
            Send Request_Save of oPENDIENTES_DD PENDIENTES.File_Number PENDIENTES.Recnum
        End_Procedure

        Begin_Row
            Entry_Item PENDIENTES_D.DESCRIPCION
        End_Row

        Set Main_File to PENDIENTES_D.File_Number

        Set Server to oPENDIENTES_D_DD

        Set Form_Width 0 to 267
        Set Header_Label 0 to "Descripcion detalles"

        Set CurrentRowColor to clAqua
        Set CurrentCellColor to clYellow
        Set Wrap_State to True 
        Set Border_Style to Border_Normal
    End_Object

    

Cd_End_Object
