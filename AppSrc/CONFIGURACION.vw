Use Windows.pkg
Use DFClient.pkg
Use dfTable.pkg
Use CONFIG.dd

Deferred_View Activate_CONFIGURACION for ;
Object CONFIGURACION is a dbView
    Object oCONFIG_DD is a CONFIG_DataDictionary
    End_Object

    Set Main_DD to oCONFIG_DD
    Set Server to oCONFIG_DD

    Set Size to 120 509
    Set Location to 2 2
    Set Label to "CONFIGURACION"
    Set Color to 16772313

    Object oDbContainer3d1 is a dbContainer3d
        Set Size to 100 491
        Set Location to 8 6

        Object oDbGrid1 is a dbGrid
            Set Size to 33 470
            Set Location to 51 14
            Set Label_Justification_Mode to JMode_Right

            Begin_Row
                Entry_Item CONFIG.VALOR_HORA_MM
                Entry_Item CONFIG.VALOR_HORA_GG
                Entry_Item CONFIG.VALOR_HORA_CAP
                Entry_Item CONFIG.CANT_MM_MIN
                Entry_Item CONFIG.CANT_GG_MAX
                Entry_Item CONFIG.CANT_CAP_MAX
            End_Row

            Set Main_File to CONFIG.File_Number

            Set Form_Width 0 to 69
            Set Header_Label 0 to "VALOR HORA MM"
            Set Form_Width 1 to 68
            Set Header_Label 1 to "VALOR HORA GG"
            Set Form_Width 2 to 71
            Set Header_Label 2 to "VALOR HORA CAP"
            Set Form_Width 3 to 59
            Set Header_Label 3 to "CANT MM MIN"
            Set Form_Width 4 to 63
            Set Header_Label 4 to "CANT GG MAX"
            Set Form_Width 5 to 74
            Set Header_Label 5 to "CANT CAP MAX"
        End_Object

        Object oTextBox1 is a TextBox
            Set Size to 9 35
            Set Location to 12 19
            Set Label to "C O N F I G U R A C I O N"
            Set FontWeight to fw_Bold
            Set FontItalics to True
        End_Object
    End_Object

Cd_End_Object
