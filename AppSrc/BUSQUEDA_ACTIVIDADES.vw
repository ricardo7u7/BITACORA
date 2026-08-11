Use Windows.pkg
Use DFClient.pkg
Use DIA.dd
Use REGISTRO.dd
Use DETALLE.dd
Use CLIENTE.dd
Use ACTIVIDAD.dd
Use DFEntry.pkg
Use dfTable.pkg

Deferred_View Activate_BUSQUEDA_ACTIVIDADES for ;
Object BUSQUEDA_ACTIVIDADES is a dbView
    Object oCLIENTE_DD is a CLIENTE_DataDictionary
    End_Object

    Object oACTIVIDAD_DD is a ACTIVIDAD_DataDictionary
        Set Constrain_file to CLIENTE.File_number
        Set DDO_Server to oCLIENTE_DD
    End_Object

    Object oDIA_DD is a DIA_DataDictionary
    End_Object

    Object oREGISTRO_DD is a REGISTRO_DataDictionary
        Set DDO_Server to oACTIVIDAD_DD
        Set Constrain_file to ACTIVIDAD.File_number
        Set DDO_Server to oCLIENTE_DD
        Set DDO_Server to oDIA_DD
    End_Object

    Object oDETALLE_DD is a DETALLE_DataDictionary
        Set Constrain_file to REGISTRO.File_number
        Set DDO_Server to oREGISTRO_DD
    End_Object

    Set Main_DD to oCLIENTE_DD
    Set Server to oCLIENTE_DD

    Set Size to 255 538
    Set Location to 2 2
    Set Label to "BUSQUEDA_ACTIVIDADES"
    Set Color to 16765606

    Object oDbContainer3d1 is a dbContainer3d
        Set Size to 230 473
        Set Location to 8 15
        
        Object oDbGrid1 is a dbGrid
            Set Size to 50 200
            Set Location to 7 11
            Set CurrentRowColor to clAqua
            Set CurrentCellColor to clYellow
            Set Read_Only_State to True 

            Begin_Row
                Entry_Item CLIENTE.NOMBRE
            End_Row

            Set Main_File to CLIENTE.File_Number

            Set Form_Width 0 to 200
            Set Header_Label 0 to "Cliente"
        End_Object

        Object oDbGrid2 is a dbGrid
            Set Size to 55 248
            Set Location to 68 52
            Set Read_Only_State to True 

            Begin_Row
                Entry_Item ACTIVIDAD.DESCRIPCION
            End_Row

            Set Main_File to ACTIVIDAD.File_Number

            Set Server to oACTIVIDAD_DD

            Set Form_Width 0 to 1500
            Set Header_Label 0 to "Actividad"
        End_Object

        Object GRID_DETALLE is a dbGrid
            Set Size to 83 338
            Set Location to 132 118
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
    End_Object

Cd_End_Object
