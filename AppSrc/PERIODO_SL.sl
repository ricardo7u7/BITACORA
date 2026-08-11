//**************************************************************
// TableLookup.tpl for Windows application for Spanish 
// translated by Moose Software (www.moose-software.com) 
// 13/07/2010 Revised for VDF 16.0 by Moose Software
// 05/02/2012 Revised for VDF 17.0 by Moose Software
// 13/06/2013 Revised for VDF 17.1 by Moose Software
// 02/05/2014 Revised for VDF 18.0 by Moose Software
//*************************************************************

Use Windows.pkg
Use DFClient.pkg
use DFSellst.pkg
Use PERIODO.dd
Use DFEntry.pkg
Use MonthCalendarPrompt.dg

Object PERIODO_SL is a dbModalPanel
    Object oPERIODO_DD is a PERIODO_DataDictionary
        Property String PS_ESTATUS public ''
        
        Set pbUseDDSQLFilters to True
        Procedure OnConstrain
            Local String sFiltro  sEstatus
            Get PS_ESTATUS to sEstatus
            If (sEstatus ne '') Move (SFormat(" LIQUIDADO_SN = '%1'",sEstatus)) to sFiltro
            Set psSQLFilter to sFiltro 
        End_Procedure
        
    End_Object

    Set Main_DD to oPERIODO_DD
    Set Server to oPERIODO_DD

    Set Size to 106 388
    Set Location to 4 6
    Set Border_Style to Border_Thick
    Set Label to "PERIODO_SL"

    Object oDbList1 is a dbList
        Set Size to 76 243
        Set Location to 6 7

        Begin_Row
            Entry_Item PERIODO.CLAVE
            Entry_Item PERIODO.FECHA_INICIO
            Entry_Item PERIODO.FECHA_FIN
            Entry_Item PERIODO.LIQUIDADO_SN
        End_Row

        Set Main_File to PERIODO.File_Number

        Set Form_Width 0 to 60
        Set Header_Label 0 to "Clave"
        Set Form_Width 1 to 60
        Set Header_Label 1 to "Fecha Inicio"
        Set Form_Width 2 to 60
        Set Header_Label 2 to "Fecha Fin"
        Set Form_Width 3 to 56
        Set Header_Label 3 to "Liquidado?"
    End_Object

    Object oCLAVE is a Form
        Set Location to 11 312
        Set Size to 13 66
        Set Label to "CLAVE:"
        Set Label_Col_Offset to 2
        Set Label_Justification_Mode to JMode_Right
    End_Object

    Object oFECHA_INICIO is a Form
        Set Location to 27 312
        Set Size to 13 66
        Set Label to "FECHA INICIO:"
        Set Prompt_Button_Mode to True 
        Set Prompt_Object to oMonthCalendarPrompt
        Set Label_Col_Offset to 2
        Set Label_Justification_Mode to JMode_Right
    End_Object

    Object oFECHA_FIN is a Form
        Set Location to 43 312
        Set Size to 13 66
        Set Label to "FECHA FIN:"
        Set Prompt_Button_Mode to True 
        Set Prompt_Object to oMonthCalendarPrompt
        Set Label_Col_Offset to 2
        Set Label_Justification_Mode to JMode_Right
    End_Object

    Object oButton1 is a Button
        Set Location to 64 325
        Set Label to "Guardar"
    
        // fires when the button is clicked
        Procedure OnClick
            Local String sQ 
            Local Handle hdbc69 hstmt69
            Local Number nProx 
            
            Move '' to sQ
            Move 0  to nProx
            Append sQ " SELECT MAX(NUMERO) FROM PERIODO " 
            SQLFileConnect PERIODO to hdbc69
            SQLOpen hdbc69 to hstmt69
            SQLExecDirect hstmt69 sQ
            Repeat
               SQLFileFetch hstmt69
               If (SQLResult) Begin
                  Get SQLColumnValue of hstmt69   1 to nProx
               End
            Until (not(SQLResult))
            SQLClose hstmt69
            SQLDisconnect hdbc69
            
            
            
            Clear PERIODO
            Move (nProx+1) to PERIODO.NUMERO
            Move (Value(oCLAVE)) to PERIODO.CLAVE
            Move (Value(oFECHA_INICIO)) to PERIODO.FECHA_INICIO
            Move (VALUE(oFECHA_FIN)) to PERIODO.FECHA_FIN
            SaveRecord  PERIODO
            
            
            Set VALUE of oCLAVE to ''
            Set VALUE of oFECHA_INICIO to ''
            Set VALUE of oFECHA_FIN to ''
            Send Beginning_of_Data to oDbList1 
            Send Activate oDbList1
        End_Procedure
    
    End_Object

    Object oRadioGroup1 is a RadioGroup
        Set Location to 84 9
        Set Size to 17 242
        Set Label to 'Estatus'
    
        Object oRadio1 is a Radio
            Set Label to "Pendientes"
            Set Size to 10 61
            Set Location to 5 68
        End_Object
    
        Object oRadio2 is a Radio
            Set Label to "Liquidados"
            Set Size to 10 61
            Set Location to 5 147
        End_Object
    
        Procedure Notify_Select_State Integer iToItem Integer iFromItem
            Forward Send Notify_Select_State iToItem iFromItem
            If (iToItem eq 0) Begin
               Set PS_ESTATUS of oPERIODO_DD to 'N'
               Send OnConstrain of oPERIODO_DD
               Send Beginning_of_Data to oDbList1
            End
            If (iToItem eq 1) Begin
               Set PS_ESTATUS of oPERIODO_DD to 'S'
               Send OnConstrain of oPERIODO_DD
               Send Beginning_of_Data to oDbList1
            End
        End_Procedure
    
        // If you set Current_Radio, you must set it AFTER the
        // radio objects have been created AND AFTER Notify_Select_State has been
        // created. i.e. Set in bottom-code of object at the end!!
    //    Set Current_Radio to 0
    
    End_Object
    
End_Object

//*********************************************** end of TableLookup.tpl for Spanish ****************

