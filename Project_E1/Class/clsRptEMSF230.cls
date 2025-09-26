VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsRptEMSF230"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Option Base 1
Implements clsReport
Private Const MODULE_NAME = "clsRptEMSF230"
Private Const SCREEN_ID = "EMSF230"
Private Const TITLE_NAME = "ÀÒ¾ãº¤ÙèÁ×Í¨´·ÐàºÕÂ¹Ã¶"
Private Const C_ORIENTATION = orPortrait

Private mBorderWidth  As Double
Private mBorderHeight As Double
Private WithEvents mvsp As SVSP
Attribute mvsp.VB_VarHelpID = -1
Private mParam As New Collection
Private m_PWidth As Long
Private m_LWidth As Long

Private mFileID As String
Private mFileType As String
Private mPic_width As String
Private mPic_height As String

Private Property Set clsReport_CGridArray(RHS As CgrdArray)
   
End Property

Private Property Let clsReport_CGridArrayIndex(RHS As Long)

End Property

Private Property Set clsReport_VSPrinter(RHS As SVSP)
On Error GoTo ErrHandle
   Set mvsp = RHS
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropSet_clsReport_VSPrinter")
   Err.Raise gErrhandler.LastErrNo, "PropSet_clsReport_VSPrinter", gErrhandler.LastErrMsg
End Property

Private Function clsReport_Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Previews = Previews(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Previews")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Previews", gErrhandler.LastErrMsg
End Function

Private Function clsReport_Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   If mvsp Is Nothing Then Exit Function
   clsReport_Prints = Prints(errCode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "clsReport_Prints")
   Err.Raise gErrhandler.LastErrNo, "clsReport_Prints", gErrhandler.LastErrMsg
End Function

Private Function clsReport_ExcelPrint(errCode As Long) As Boolean

End Function

Private Sub clsReport_AddParam(ByVal varItem As Variant, ByVal strName As String)
On Error GoTo ErrHandle
    Call mParam.Add(varItem, strName)
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError("MODULE_NAME", "clsReport_AddParam")
    Err.Raise gErrhandler.LastErrNo, "clsReport_AddParam", gErrhandler.LastErrMsg
End Sub

Private Sub clsReport_ClearParam()
On Error GoTo ErrHandle
    Dim i As Integer
    For i = 1 To mParam.count
        mParam.Remove 1
    Next i
    Set mParam = Nothing
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "ClearParam")
    Err.Raise gErrhandler.LastErrNo, "ClearParam", gErrhandler.LastErrMsg
End Sub

Public Function Prints(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Prints = True
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Prints")
   Err.Raise gErrhandler.LastErrNo, "Prints", gErrhandler.LastErrMsg
End Function

Public Function Previews(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Previews = False

   Call PrintDetail
   
   Previews = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Previews")
   Err.Raise gErrhandler.LastErrNo, "Previews", gErrhandler.LastErrMsg
End Function

Private Sub PrintDetail()
On Error GoTo ErrHandle
   Dim pic As IPictureDisp
   Dim errCode As Long

   With mvsp
      .Orientation = C_ORIENTATION
      .MarginTop = 0 ' G_MARGINTOP
      .MarginBottom = 0 '400
      .MarginLeft = G_MARGINLEFT
      .MarginRight = G_MARGINRIGHT
      
      mBorderWidth = .PageWidth - .MarginLeft - .MarginRight
      mBorderHeight = mvsp.PageHeight '3800
      
      m_PWidth = mvsp.PageWidth
      m_LWidth = m_PWidth - mvsp.MarginLeft - mvsp.MarginRight
      
      .StartDoc (True)
      
      mFileID = mParam("FILE_ID")
      mFileType = mParam("FILE_TYPE")
      
      If mFileID <> "" Then
         If Not Get_Picture(errCode) Then
            GoTo BEFORE_EXIT
         End If
         
         Set pic = VB.LoadPicture(gAppPathSmtis & mFileID & "." & mFileType)
         Call PictureDrawTopCenter(mvsp, pic, .currentY, .currentX, mPic_height, mPic_width, mBorderHeight, mBorderWidth)
      End If
      
      .EndDoc
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintDetail")
   Err.Raise gErrhandler.LastErrNo, "PrintDetail", gErrhandler.LastErrMsg
End Sub

Private Function Get_Picture(errCode As Long) As Boolean
On Error GoTo ErrHandle
   Get_Picture = False
   
   Dim mSmtis As clsSmtis
   Dim sPathFile As String, sFileName As String
   Dim FileID As Long
   Dim RetPicWidth As String
   Dim RetPicHeight As String
   Dim adjPIC As Double

   Set mSmtis = New clsSmtis
   
   If mFileType <> "" And mFileID <> "" Then
      sPathFile = gAppPathSmtis
      sFileName = mFileID & "." & mFileType
      FileID = mFileID
      
      If Not mSmtis.Connect(frmEMSS230.SmartTisC, gSmtisConnectType.Register) Then GoTo BEFORE_EXIT
      If Not mSmtis.RecvFile(frmEMSS230.SmartTisC, sPathFile, sFileName, FileID) Then GoTo BEFORE_EXIT
      
      adjPIC = 1
      mPic_width = VB.LoadPicture(sPathFile & sFileName).Width * adjPIC
      mPic_height = VB.LoadPicture(sPathFile & sFileName).Height * adjPIC
      
      Call PictureResize(mPic_height, mPic_width, mBorderHeight * adjPIC, mBorderWidth * adjPIC, RetPicHeight, RetPicWidth)

      mPic_height = RetPicHeight
      mPic_width = RetPicWidth
      
      Call mSmtis.DisConnect(frmEMSS230.SmartTisC)
   End If

   Get_Picture = True
BEFORE_EXIT:
    If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
    If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "Get_Picture")
   Err.Raise gErrhandler.LastErrNo, "Get_Picture", gErrhandler.LastErrMsg
End Function
