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
Use USUARIO.dd
Use DFEntry.pkg

Object usuarios_sl is a dbModalPanel
    Object oUSUARIO_DD is a USUARIO_DataDictionary
    End_Object

    Set Main_DD to oUSUARIO_DD
    Set Server to oUSUARIO_DD

    Set Size to 115 277
    Set Location     to 4 5
    Set Border_Style to Border_Thick
    Set Label to "usuarios_sl"

    Object oDbList1 is a dbList
        Set Size to 100 251
        Set Location to 5 12

        Begin_Row
            Entry_Item USUARIO.USUARIO
            Entry_Item USUARIO.NOMBRE_COMPLETO
        End_Row

        Set Main_File to USUARIO.File_Number

        Set Form_Width 0 to 60
        Set Header_Label 0 to "USUARIO"
        Set Form_Width 1 to 180
        Set Header_Label 1 to "NOMBRE COMPLETO"
    End_Object


End_Object

//*********************************************** end of TableLookup.tpl for Spanish ****************

