VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptDpFormular"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "clsRptDpFormular"

Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1

Private C_HEAD_FILE_FORMAT As String
Private COLUMN_FORMAT  As String
Private COLUMN_FORMAT2  As String
Private DETAIL_FORMAT As String
Private DETAIL_FORMAT_ADJ As String
Private ADJUST_HEIGHT As Integer
   
Private Enum DCOL
   C_RATE_CODE
   C_DESCRIPTION
   C_DCOUNT
End Enum

Public Sub PrintHeaderFormular(mvsp As SVSP)
On Error GoTo ErrHandle

   Dim pcol() As Long
   Dim tbdTemp As TableBorderSettings
   Dim strprint  As String
   Dim sTableHead As String
   Dim i As Long
   Dim newLineSysbol As String
   
   newLineSysbol = mvsp.newlineSymbol
   mvsp.newlineSymbol = ";"
   With mvsp
        .FontName = G_FONTNAMEHEADER
        .FontSize = G_FONTSIZEHEADER + 2
        .FontBold = False
        tbdTemp = .TableBorder
        .TableBorder = tbNone
   
        strprint = "การคิดค่าเสื่อมราคาสินทรัพย์|"
        Call .AddTable_MAdj("<100|", strprint, pcol(), "")
        
        .FontBold = True
        .TableBorder = tbAll
        
        strprint = "|รหัสบัญชี" & vbCrLf & "อัตราค่าเสื่อม" & "|วิธีการคิดค่าเสื่อมราคาสินทรัพย์"
        Call .AddTable_MAdj(COLUMN_FORMAT, strprint, pcol(), "")

   End With
   mvsp.newlineSymbol = newLineSysbol

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintHeaderFormular")
   Err.Raise gErrhandler.LastErrNo, "PrintHeaderFormular", gErrhandler.LastErrMsg
End Sub

Public Sub PrintDeprecFormular(ByRef mblnPrintFormular As Boolean, mvsp As SVSP, mCArrayData As CgrdArray)
On Error GoTo ErrHandle
   Dim i As Long
   Dim strprint As String
   Dim pcol() As Long
   
   Dim sRateCode As String
   Dim dblTextHieght As Double
   Dim dblTmpLine As Double
   Dim strPrintLast As String
   Dim newLineSysbol As String
   
'   newLineSysbol = mvsp.newlineSymbol
'   mvsp.newlineSymbol = ";"
   mblnPrintFormular = True
   With mvsp
     
      .FontName = G_FONTNAMEDETAIL
      .FontSize = G_FONTSIZEDETAIL + 2
      .FontBold = G_FONTBOLDDETAIL
      .TableBorder = tbColumns
      .FontBold = False
      
      sRateCode = ""
      For i = 1 To mCArrayData.ItemCount
            If sRateCode <> mCArrayData(i, DCOL.C_RATE_CODE) Then
              Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 3)
               sRateCode = mCArrayData(i, DCOL.C_RATE_CODE)
            Else
               sRateCode = ""
            End If
         
            strprint = "|" & sRateCode & "|" & mCArrayData(i, DCOL.C_DESCRIPTION)
            dblTextHieght = 0
            Call CalTable(mvsp, pcol, DETAIL_FORMAT, strprint, dblTextHieght, DETAIL_FORMAT_ADJ)
            If (.currentY + dblTextHieght + ADJUST_HEIGHT) > (.PageHeight - .MarginBottom) Then
               Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 3)
               .NewPage
            ElseIf i + 1 = mCArrayData.ItemCount Then
               'Cal 2 last for new page
               strPrintLast = "|" & mCArrayData(i + 1, DCOL.C_RATE_CODE) & "|" & mCArrayData(i + 1, DCOL.C_DESCRIPTION)
               Call CalTable(mvsp, pcol, DETAIL_FORMAT, strPrintLast & ";", dblTextHieght, DETAIL_FORMAT_ADJ)
               If (.currentY + dblTextHieght + ADJUST_HEIGHT) > (.PageHeight - .MarginBottom) Then
                  Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 3)
                  .NewPage
               End If
            End If
                  
            Call .AddTable_MAdj(DETAIL_FORMAT, strprint, pcol, DETAIL_FORMAT_ADJ)
                  
            sRateCode = mCArrayData(i, DCOL.C_RATE_CODE)
            dblTmpLine = .currentY
            
      Next i
      
      .currentY = dblTmpLine
      Call DrawLineHorizonSpecial(mvsp, pcol, DETAIL_FORMAT, 1, 3)

   End With
   'mvsp.newlineSymbol = newLineSysbol

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDeprecFormular")
   Err.Raise gErrhandler.LastErrNo, "PrintDeprecFormular", gErrhandler.LastErrMsg
End Sub

Private Sub Class_Initialize()
On Error GoTo ErrHandle

   C_HEAD_FILE_FORMAT = "^100|;" & VSP_NEW_LINE
   COLUMN_FORMAT = "^!0|^8|^!92;" & VSP_NEW_LINE
   DETAIL_FORMAT = "^!0|^8|<!92;" & VSP_NEW_LINE
   DETAIL_FORMAT_ADJ = "0|0|0.96"
   ADJUST_HEIGHT = 200
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDeprecFormular")
   Err.Raise gErrhandler.LastErrNo, "PrintDeprecFormular", gErrhandler.LastErrMsg
   
End Sub
