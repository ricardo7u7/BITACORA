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
Use CLIENTE.dd
Use ACTIVIDAD.dd

Object ACTIVIDADES_SL is a dbModalPanel
    Object oCLIENTE_DD is a CLIENTE_DataDictionary
    End_Object

    Object oACTIVIDAD_DD is a ACTIVIDAD_DataDictionary
        Set DDO_Server to oCLIENTE_DD
    End_Object

    Set Main_DD to oACTIVIDAD_DD
    Set Server to oACTIVIDAD_DD

    Set Size to 116 309
    Set Location     to 4 5
    Set Border_Style to Border_Thick
    Set Label to "ACTIVIDADES"

    Object oDbList1 is a dbList
        Set Size to 100 290
        Set Location to 7 9

        Begin_Row
            Entry_Item CLIENTE.NOMBRE
            Entry_Item ACTIVIDAD.NUMERO
            Entry_Item ACTIVIDAD.DESCRIPCION
        End_Row

        Set Main_File to ACTIVIDAD.File_Number

        Set Form_Width 0 to 71
        Set Header_Label 0 to "Cliente"
        Set Form_Width 2 to 190
        Set Header_Label 2 to "Actividad"
        Set Form_Width 1 to 22
        Set Header_Label 1 to "#"
        Set Initial_Column to 2
        Set Export_Column to 1
    End_Object


End_Object

//*********************************************** end of TableLookup.tpl for Spanish ****************

