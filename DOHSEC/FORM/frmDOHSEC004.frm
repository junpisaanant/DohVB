VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC004 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00D5F8FB&
   BorderStyle     =   0  'None
   Caption         =   "จัดการสิทธิ์ผู้ใช้"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   8175
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin SmartUI.SUIFrame SUIFrame1 
      Height          =   1290
      Left            =   6300
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   1260
      Width           =   5205
      _ExtentX        =   9181
      _ExtentY        =   2275
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   " อธิบายสัญลักณ์ "
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   0
      bordercolor1    =   4210752
      bordercolor2    =   8421504
      bordercolor3    =   14737632
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.Image Image1 
         Height          =   240
         Index           =   0
         Left            =   225
         Picture         =   "frmDOHSEC004.frx":0000
         Top             =   405
         Width           =   240
      End
      Begin VB.Image Image1 
         Height          =   240
         Index           =   1
         Left            =   2790
         Picture         =   "frmDOHSEC004.frx":04A4
         Top             =   720
         Width           =   240
      End
      Begin VB.Image Image1 
         Height          =   240
         Index           =   2
         Left            =   2790
         Picture         =   "frmDOHSEC004.frx":0948
         Top             =   405
         Width           =   240
      End
      Begin VB.Image Image1 
         Height          =   240
         Index           =   3
         Left            =   225
         Picture         =   "frmDOHSEC004.frx":0E8C
         Top             =   720
         Width           =   240
      End
      Begin VB.Label Label1 
         Caption         =   "สิทธิ์ตามกลุ่ม"
         Height          =   285
         Index           =   0
         Left            =   540
         TabIndex        =   14
         Top             =   405
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "สิทธิ์ตามผู้ใช้"
         Height          =   285
         Index           =   1
         Left            =   3105
         TabIndex        =   13
         Top             =   405
         Width           =   2040
      End
      Begin VB.Label Label1 
         Caption         =   "มีสิทธิ์หลายประเภท(Object)"
         Height          =   285
         Index           =   2
         Left            =   540
         TabIndex        =   12
         Top             =   720
         Width           =   2175
      End
      Begin VB.Label Label1 
         Caption         =   "ยกเลิกสิทธิ์"
         Height          =   285
         Index           =   3
         Left            =   3105
         TabIndex        =   11
         Top             =   720
         Width           =   2040
      End
   End
   Begin SmartUI.SUIFrame SUIFrame2 
      Height          =   1290
      Left            =   405
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   1260
      Width           =   5520
      _ExtentX        =   9737
      _ExtentY        =   2275
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   0
      bordercolor1    =   4210752
      bordercolor2    =   8421504
      bordercolor3    =   14737632
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.CommandButton cmdUser 
         Appearance      =   0  'Flat
         Caption         =   "..."
         Height          =   345
         Left            =   4920
         MaskColor       =   &H80000012&
         TabIndex        =   2
         Top             =   705
         WhatsThisHelpID =   2
         Width           =   360
      End
      Begin SmartUI.SUITextCtrl txtUser 
         Height          =   345
         Left            =   180
         TabIndex        =   1
         Top             =   705
         Width           =   4740
         _ExtentX        =   8361
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "ผู้ใช้ :"
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin DOHSEC.ucrLookupApp usrApp 
         Height          =   375
         Left            =   45
         TabIndex        =   0
         Top             =   315
         Width           =   5280
         _ExtentX        =   9313
         _ExtentY        =   661
         clr_bk          =   16777215
         caption         =   "ชื่อระบบงาน :"
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFF8F1&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   960
      Left            =   435
      Picture         =   "frmDOHSEC004.frx":1330
      ScaleHeight     =   960
      ScaleWidth      =   4920
      TabIndex        =   7
      Top             =   210
      Width           =   4920
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จัดการสิทธิ์ผู้ใช้"
         BeginProperty Font 
            Name            =   "CordiaUPC"
            Size            =   21.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   1065
         TabIndex        =   8
         Top             =   270
         Width           =   1995
      End
   End
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      Caption         =   "หน้าหลัก"
      Height          =   360
      Left            =   10305
      MaskColor       =   &H80000012&
      TabIndex        =   6
      Top             =   7650
      WhatsThisHelpID =   1
      Width           =   1170
   End
   Begin VB.CommandButton cmdPerm 
      Appearance      =   0  'Flat
      Caption         =   "ปรับปรุง"
      Enabled         =   0   'False
      Height          =   360
      Left            =   6300
      MaskColor       =   &H80000012&
      TabIndex        =   5
      Top             =   7650
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4845
      Left            =   405
      TabIndex        =   3
      Top             =   2745
      Width           =   5520
      _ExtentX        =   9737
      _ExtentY        =   8546
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmDOHSEC004.frx":46C6
      Column(2)       =   "frmDOHSEC004.frx":478E
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDOHSEC004.frx":4832
      FormatStyle(2)  =   "frmDOHSEC004.frx":48EE
      FormatStyle(3)  =   "frmDOHSEC004.frx":4A4A
      FormatStyle(4)  =   "frmDOHSEC004.frx":4AFA
      FormatStyle(5)  =   "frmDOHSEC004.frx":4BAE
      FormatStyle(6)  =   "frmDOHSEC004.frx":4C86
      ImageCount      =   0
      PrinterProperties=   "frmDOHSEC004.frx":4D3E
   End
   Begin MSComctlLib.TreeView tvObjSvc 
      Height          =   4485
      Left            =   6345
      TabIndex        =   4
      Top             =   3060
      Width           =   5115
      _ExtentX        =   9022
      _ExtentY        =   7911
      _Version        =   393217
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      ImageList       =   "ImageList1"
      BorderStyle     =   1
      Appearance      =   1
   End
   Begin SmartUI.SUITabCtrl tabPerm 
      Height          =   4845
      Left            =   6300
      TabIndex        =   15
      Top             =   2745
      Width           =   5205
      _ExtentX        =   9181
      _ExtentY        =   8546
      enabled         =   "True"
      bordercolor     =   "0"
      backcolor       =   "16777215"
      captioncolor    =   "0"
      tabinactivecolor=   16438923
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   0
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   255
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   8
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC004.frx":4F16
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC004.frx":53CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC004.frx":591E
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC004.frx":5DD2
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC004.frx":6286
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC004.frx":673A
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC004.frx":6C8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC004.frx":7142
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmDOHSEC004"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME$ = "frmDOHSEC004"
Private Const OBJECT_CODE$ = "SECS005"

Private Const PERM_TYPE_USER$ = "1"
Private Const PERM_TYPE_GROUP$ = "2"

Private Const PERM_EMPTY& = 1
Private Const PERM_ENABLE& = 2
Private Const PERM_MIXED& = 3
Private Const PERM_DISABLE& = 4


Private Const OBJ_OBJ_ID& = 0
Private Const OBJ_APP_ID& = 1
Private Const OBJ_OBJ_CODE& = 2
Private Const OBJ_OBJ_NAME& = 3
Private Const OBJ_CREATE_USER& = 4
Private Const OBJ_CREATE_DATETIME& = 5
Private Const OBJ_UPDATE_USER& = 6
Private Const OBJ_UPDATE_DATETIME& = 7
Private Const OBJ_COL_COUNT& = 8

Private Const SVC_SVC_ID& = 0
Private Const SVC_OBJ_ID& = 1
Private Const SVC_SVC_CODE& = 2
Private Const SVC_SVC_NAME& = 3
Private Const SVC_CREATE_USER& = 4
Private Const SVC_CREATE_DATETIME& = 5
Private Const SVC_UPDATE_USER& = 6
Private Const SVC_UPDATE_DATETIME& = 7
Private Const SVC_STATUS& = 8
Private Const SVC_COL_COUNT& = 9

Private Const PERM_PERM_TYPE& = 0
Private Const PERM_SERVICE_ID& = 1
Private Const PERM_OBJ_ID& = 2
Private Const PERM_GROUP_ID& = 3
Private Const PERM_STATUS& = 4
Private Const PERM_COL_COUNT = 5

Private Const CN_GROUP_NAME& = 0
Private Const CN_GROUP_ID& = 1
Private Const CN_COL_COUNT& = 2

Private mLock As clsLockUI
Private m_arr As CgrdArray
Private WithEvents m_grd As CGridEX
Attribute m_grd.VB_VarHelpID = -1

Private m_APP_ID As String
Private m_APP_CODE As String
Private m_GROUP_ID As String
Private m_USER_ID As String
Private m_obj As CgrdArray
Private m_svc As CgrdArray
Private m_perm As CgrdArray
Private m_BaseIcon As Long




Private Function Assign_Permission(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   Dim s As String
   Dim Service As String
   
   Assign_Permission = False
         
   'Prepair service input
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", g_UserInfo.AppID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function
   
   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
      If Not SASC_AddValue("APP_ID", g_UserInfo.AppID, ErrMsg) Then Exit Function
      If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
      Service = "SEC_GetPermission"
   Else
      Service = "SEC_GetAdminPerm"
   End If
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService(Service, ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      Select Case g_SASC.GetValue("SERVICE_CODE", i)
'         Case "SEARCH"
'            usrApp.Tag = val(g_SASC.GetValue("STATUS", i))
'            usrApp.Enabled = usrApp.Tag
'            cmdUser.Tag = usrApp.Tag
'            cmdUser.Enabled = cmdUser.Tag
            
         Case "EDIT-USER-PERM"
            cmdPerm.Tag = val(g_SASC.GetValue("STATUS", i))
            cmdPerm.Enabled = cmdPerm.Tag
      End Select
   Next i
   
   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
      'cmdApp.Enabled = True
      usrApp.Enabled = True
   Else
      If g_LkAdminForApp.Count = 1 Then
         'cmdApp.Enabled = False
         usrApp.Enabled = False
         m_APP_ID = g_LkAdminForApp.ValueEx(0, "APP_ID")
         m_APP_CODE = g_LkAdminForApp.ValueEx(0, "APP_CODE")
         If Not usrApp.GetApp(s, m_APP_ID) Then
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         End If
      Else
         'cmdApp.Enabled = True
         usrApp.Enabled = True
      End If
   End If
   
   Assign_Permission = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Assign_Permission")
   Err.Raise gErrhandler.LastErrNo, "Assign_Permission", gErrhandler.LastErrMsg
End Function

Private Sub RefreshTree()
On Error GoTo ErrHandle
   Dim i As Long, n As Long, img As Long
   Dim nodex As MSComctlLib.Node, cnode As MSComctlLib.Node
   
   'Clear Old Permission
   If tabPerm.SelectItem <> 3 Then
      For i = 0 To tvObjSvc.Nodes.Count - 1
         tvObjSvc.Nodes(i + 1).Image = PERM_EMPTY + m_BaseIcon
      Next i
   Else
      For i = 0 To tvObjSvc.Nodes.Count - 1
         tvObjSvc.Nodes(i + 1).Image = PERM_DISABLE + m_BaseIcon
      Next i
   End If
   'Refresh New Permission
   If (tabPerm.SelectItem = 0) Then 'By User
      For i = 0 To m_svc.ItemCount - 1
         Set nodex = tvObjSvc.Nodes("S" & m_svc(i + 1, SVC_SVC_ID))
         nodex.Image = val(m_svc(val(nodex.Tag), SVC_STATUS)) + m_BaseIcon
      Next i
   ElseIf (tabPerm.SelectItem = 1) Then 'By Current Group
      If Len(m_GROUP_ID) > 0 Then
         For i = 0 To m_perm.ItemCount - 1
            If m_perm(i + 1, PERM_GROUP_ID) = m_GROUP_ID And (m_perm(i + 1, PERM_PERM_TYPE) = PERM_TYPE_GROUP) And (val(m_perm(i + 1, PERM_STATUS)) = 1) Then
               Set nodex = tvObjSvc.Nodes("S" & m_perm(i + 1, PERM_SERVICE_ID))
               nodex.Image = IIf(m_perm(i + 1, PERM_STATUS) = SERVICE_ENABLE, PERM_ENABLE, PERM_DISABLE) + m_BaseIcon
            End If
         Next i
      End If
   ElseIf (tabPerm.SelectItem = 2) Then 'By All Group
      If m_arr.ItemCount > 0 Then
         For i = 0 To m_perm.ItemCount - 1
            If (m_perm(i + 1, PERM_PERM_TYPE) = PERM_TYPE_GROUP) And (val(m_perm(i + 1, PERM_STATUS)) = 1) Then
               Set nodex = tvObjSvc.Nodes("S" & m_perm(i + 1, PERM_SERVICE_ID))
               nodex.Image = IIf(m_perm(i + 1, PERM_STATUS) = SERVICE_ENABLE, PERM_ENABLE, PERM_DISABLE) + m_BaseIcon
            End If
         Next i
      End If
   ElseIf (tabPerm.SelectItem = 3) Then 'By All
      'All Group
      If m_arr.ItemCount > 0 Then
         For i = 0 To m_perm.ItemCount - 1
            If (m_perm(i + 1, PERM_PERM_TYPE) = PERM_TYPE_GROUP) And (val(m_perm(i + 1, PERM_STATUS)) = 1) Then
               Set nodex = tvObjSvc.Nodes("S" & m_perm(i + 1, PERM_SERVICE_ID))
               nodex.Image = IIf(m_perm(i + 1, PERM_STATUS) = SERVICE_ENABLE, PERM_ENABLE, PERM_DISABLE) + m_BaseIcon
            End If
         Next i
      End If
      'By User
      For i = 0 To m_svc.ItemCount - 1
         If val(m_svc(i + 1, SVC_STATUS)) <> PERM_EMPTY Then
            Set nodex = tvObjSvc.Nodes("S" & m_svc(i + 1, SVC_SVC_ID))
            nodex.Image = val(m_svc(i + 1, SVC_STATUS)) + m_BaseIcon
         End If
      Next i
   End If
      
   For i = 0 To m_obj.ItemCount - 1
      Set nodex = tvObjSvc.Nodes("O" & m_obj(i + 1, OBJ_OBJ_ID))
      If nodex.Children > 0 Then
         Set cnode = nodex.Child.FirstSibling
         img = cnode.Image
         n = 0
         Do While True
            If img <> cnode.Image Then
               n = 1
               Exit Do
            End If
            If cnode.Index = cnode.LastSibling.Index Then Exit Do
            Set cnode = cnode.Next
         Loop
         nodex.Image = IIf(n > 0, PERM_MIXED + m_BaseIcon, img)
      End If
   Next i
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshTree")
   Err.Raise gErrhandler.LastErrNo, "RefreshTree", gErrhandler.LastErrMsg
End Sub

Private Function SEC_LstObjSvc(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   Dim arr() As String
   Dim nodex As MSComctlLib.Node
   Dim ctrl As Control
   
   SEC_LstObjSvc = False
   
   'Call Service SEC_LstObj
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstObj", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   '
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   tvObjSvc.Nodes.Clear
   m_obj.Clear
   ReDim arr(0 To OBJ_COL_COUNT - 1)
   For i = 0 To n - 1
      arr(OBJ_OBJ_ID) = g_SASC.GetValue("OBJ_ID", i)
      arr(OBJ_APP_ID) = g_SASC.GetValue("APP_ID", i)
      arr(OBJ_OBJ_CODE) = g_SASC.GetValue("OBJ_CODE", i)
      arr(OBJ_OBJ_NAME) = g_SASC.GetValue("OBJ_NAME", i)
      arr(OBJ_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
      arr(OBJ_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(OBJ_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
      arr(OBJ_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      
      m_obj.Add arr
      
      Set nodex = tvObjSvc.Nodes.Add(, , "O" & arr(OBJ_OBJ_ID), arr(OBJ_OBJ_NAME), PERM_EMPTY)
      nodex.Tag = m_obj.ItemCount
      nodex.Bold = True
   Next i
   
   'Call Service SEC_LstService
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstService", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'Fetch data to grid buffer
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   m_svc.Clear
   ReDim arr(0 To SVC_COL_COUNT - 1)
   For i = 0 To n - 1
      arr(SVC_SVC_ID) = g_SASC.GetValue("SERVICE_ID", i)
      arr(SVC_OBJ_ID) = g_SASC.GetValue("OBJ_ID", i)
      arr(SVC_SVC_CODE) = g_SASC.GetValue("SERVICE_CODE", i)
      arr(SVC_SVC_NAME) = g_SASC.GetValue("SERVICE_NAME", i)
      arr(SVC_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
      arr(SVC_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(SVC_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
      arr(SVC_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      arr(SVC_STATUS) = PERM_EMPTY
      m_svc.Add arr
      
      Set nodex = tvObjSvc.Nodes.Add("O" & arr(SVC_OBJ_ID), tvwChild, "S" & arr(SVC_SVC_ID), arr(SVC_SVC_NAME), PERM_EMPTY)
      nodex.Tag = m_svc.ItemCount
   Next i
   
   
   SEC_LstObjSvc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstObjSvc")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstObjSvc", gErrhandler.LastErrMsg
End Function
Private Function SEC_LstUserGroup(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   Dim arr(0 To CN_COL_COUNT - 1) As String
   Dim nodex As MSComctlLib.Node
   Dim ctrl As Control
   
   SEC_LstUserGroup = False
   
   'Call Service SEC_LstObj
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("PERM_USER_ID", m_USER_ID, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstUserGroup", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   '
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   m_arr.Clear
   For i = 0 To n - 1
      arr(CN_GROUP_NAME) = g_SASC.GetValue("GROUP_NAME", i)
      arr(CN_GROUP_ID) = g_SASC.GetValue("GROUP_ID", i)
            
      m_arr.Add arr
   Next i
   
   m_grd.Rebind
   If n = 0 Then
      m_GROUP_ID = ""
   Else
      m_GROUP_ID = m_arr(1, CN_GROUP_ID)
   End If
   SEC_LstUserGroup = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstUserGroup")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstUserGroup", gErrhandler.LastErrMsg
End Function

   
Private Function SEC_LstPermission(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long, img As Long
   Dim arr(0 To PERM_COL_COUNT - 1) As String
   Dim nodex As MSComctlLib.Node
   
   
   SEC_LstPermission = False
   
   'Clear Old Permission
   For i = 0 To m_svc.ItemCount - 1
      m_svc(i + 1, SVC_STATUS) = PERM_EMPTY
   Next i

   'Call Service SEC_LstObj
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("PERM_USER_ID", m_USER_ID, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstPermission", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      arr(PERM_PERM_TYPE) = g_SASC.GetValue("PERM_TYPE", i)
      arr(PERM_SERVICE_ID) = g_SASC.GetValue("SERVICE_ID", i)
      arr(PERM_OBJ_ID) = g_SASC.GetValue("OBJ_ID", i)
      arr(PERM_GROUP_ID) = g_SASC.GetValue("GROUP_ID", i)
      arr(PERM_STATUS) = g_SASC.GetValue("STATUS", i)
      
      m_perm.Add arr
      
      If (arr(PERM_PERM_TYPE) = PERM_TYPE_USER) Then
         Set nodex = tvObjSvc.Nodes("S" & arr(PERM_SERVICE_ID))
         m_svc(val(nodex.Tag), SVC_STATUS) = IIf(arr(PERM_STATUS) = SERVICE_ENABLE, PERM_ENABLE, PERM_DISABLE)
      End If
   Next i
   
   Call RefreshTree

   SEC_LstPermission = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstPermission")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstPermission", gErrhandler.LastErrMsg
End Function

Private Function SEC_InsUserPerm(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long, Row As Long
   Dim arr(0 To PERM_COL_COUNT - 1) As String
   Dim nodex As MSComctlLib.Node
   Dim ctrl As Control
   
   SEC_InsUserPerm = False
   
   'Call Service SEC_LstObj
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("PERM_USER_ID", m_USER_ID, ErrMsg) Then Exit Function
   n = 0
   For i = 0 To m_svc.ItemCount - 1
      If val(m_svc(i + 1, SVC_STATUS)) <> PERM_EMPTY Then
         If Not SASC_AddValue("SERVICE_ID", m_svc(i + 1, SVC_SVC_ID), ErrMsg, n) Then Exit Function
         If val(m_svc(i + 1, SVC_STATUS)) = PERM_ENABLE Then
            If Not SASC_AddValue("STATUS", CODE_STATUS_E, ErrMsg, n) Then Exit Function
         Else
            If Not SASC_AddValue("STATUS", CODE_STATUS_D, ErrMsg, n) Then Exit Function
         End If
         n = n + 1
      End If
   Next i
   If Not SASC_AddValue("RECORD_COUNT", CStr(n), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_InsUserPerm", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   
   SEC_InsUserPerm = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_InsUserPerm")
   Err.Raise gErrhandler.LastErrNo, "SEC_InsUserPerm", gErrhandler.LastErrMsg
End Function





Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property

Private Sub Init_Control()
On Error GoTo ErrHandle
   Dim col As JSColumn
   Dim i As Long
   Dim arr(0 To 3) As String

   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = False
   
   GridEX1.Columns.Clear
   Set col = GridEX1.Columns.Add("ชื่อกลุ่มผู้ใช้", jgexText, jgexEditTextBox)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
      
   Set m_arr = New CgrdArray
   m_arr.Init CN_COL_COUNT
   Set m_grd = New CGridEX
   Call m_grd.InitObject(GridEX1, m_arr, , True)
   Theme_SetGrid m_grd

   m_grd.Rebind

   arr(0) = "ผู้ใช้"
   arr(1) = "กลุ่มที่เลือก"
   arr(2) = "กลุ่มทั้งหมด"
   arr(3) = "สรุป"
   tabPerm.InitTAB arr
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Control")
   Err.Raise gErrhandler.LastErrNo, "Init_Control", gErrhandler.LastErrMsg
End Sub


Private Sub cmdApp_Click()
'On Error GoTo ErrHandle
'   Dim frm As frmLookup
'   Dim s As String
'
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   Set frm = New frmLookup
'   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
'      frm.Init "ชื่อระบบงาน ", g_LkApp, "รหัสระบบงาน|ชื่อระบบงาน", "APP_CODE|APP_NAME"
'   Else
'      frm.Init "ชื่อระบบงาน ", g_LkAdminForApp, "รหัสระบบงาน|ชื่อระบบงาน", "APP_CODE|APP_NAME"
'   End If
'   frm.Show vbModal
'   If frm.RetVal = ev_RET_CANCEL Then
'      Unload frm
'      mLock.UnlockUI
'      Exit Sub
'   End If
'   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
'      txtApp.Text = g_LkApp.ValueEx(frm.RetRow - 1, "APP_NAME")
'      m_APP_ID = g_LkApp.ValueEx(frm.RetRow - 1, "APP_ID")
'      m_APP_CODE = g_LkApp.ValueEx(frm.RetRow - 1, "APP_CODE")
'   Else
'      txtApp.Text = g_LkAdminForApp.ValueEx(frm.RetRow - 1, "APP_NAME")
'      m_APP_ID = g_LkAdminForApp.ValueEx(frm.RetRow - 1, "APP_ID")
'      m_APP_CODE = g_LkAdminForApp.ValueEx(frm.RetRow - 1, "APP_CODE")
'   End If
'   Unload frm
'
'
'
'
'   Screen.MousePointer = vbHourglass
'
'   m_GROUP_ID = ""
'   m_USER_ID = ""
'   txtUser.Text = ""
'   m_obj.Clear
'   m_svc.Clear
'   m_perm.Clear
'   m_arr.Clear
'   m_grd.Rebind
'   If Not SEC_LstObjSvc(s) Then
'      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
'   End If
'
'BEFORE_EXIT:
'   mLock.UnlockUI
'
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "cmdApp_Click")
'   MsgBox gErrhandler.LastErrMsg
'   mLock.UnlockUI
'   If Not (frm Is Nothing) Then
'      Unload frm
'   End If
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
End Sub


Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPerm_Click()
On Error GoTo ErrHandle
   Dim s As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   If Len(m_APP_ID) = 0 Then
      ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0031, "ระบบงาน"), vbInformation
      mLock.UnlockUI
      usrApp.SetFocus
      Exit Sub
   End If
   
   If Len(m_USER_ID) = 0 Then
      ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0031, "ผู้ใช้"), vbInformation
      mLock.UnlockUI
      cmdUser.SetFocus
      Exit Sub
   End If
   
   If SEC_InsUserPerm(s) Then
      ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0032, "สิทธิ์"), vbInformation
   Else
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPerm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdUser_Click()
On Error GoTo ErrHandle
   Dim frm As frmUserList
   Dim s As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Len(m_APP_ID) = 0 Then
      ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0031, "ระบบงาน"), vbInformation
      mLock.UnlockUI
      usrApp.SetFocus
      Exit Sub
   End If
   
   Set frm = New frmUserList
   frm.Mode = 2
   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") <> "1" Then
      frm.APP_ID = m_APP_ID
   End If
   frm.Show vbModal
   If frm.RetVal = ev_RET_OK Then
      m_USER_ID = frm.UserID(0)
      txtUser.Text = frm.UserName(0)
      Unload frm
      
      If Not SEC_LstUserGroup(s) Then
         ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
      End If
      
      
      If Not SEC_LstPermission(s) Then
         ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
      End If
      
   Else
      Unload frm
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdUser_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim s As String
   
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   
   Set m_obj = New CgrdArray
   m_obj.Init OBJ_COL_COUNT
   
   Set m_svc = New CgrdArray
   m_svc.Init SVC_COL_COUNT
   
   Set m_perm = New CgrdArray
   m_perm.Init PERM_COL_COUNT
   
   Call Init_Control
   
   If Not Assign_Permission(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set m_arr = Nothing
   Set m_grd = Nothing
   Set m_obj = Nothing
   Set m_svc = Nothing
   Set m_perm = Nothing
   Set mLock = Nothing
   RestoreStatus
   Set frmDOHSEC004 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub








Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   Dim Row As Long
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row = 0 Then
      m_GROUP_ID = ""
   Else
      m_GROUP_ID = m_arr(Row, CN_GROUP_ID)
   End If
   If tabPerm.SelectItem = 1 Then
      Call RefreshTree
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub tabPerm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If tabPerm.SelectItem = 0 Then
      m_BaseIcon = 0
   Else
      m_BaseIcon = 4
   End If
   
   Call RefreshTree
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tabPerm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub tvObjSvc_NodeClick(ByVal Node As MSComctlLib.Node)
On Error GoTo ErrHandle
   Dim cnode As MSComctlLib.Node
   Dim rimg As Long, n As Long
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Len(m_USER_ID) = 0 Then GoTo BEFORE_EXIT
   If tabPerm.SelectItem <> 0 Then GoTo BEFORE_EXIT
   Select Case Node.Image - m_BaseIcon
      Case PERM_EMPTY
         rimg = PERM_ENABLE + m_BaseIcon
      Case PERM_ENABLE
         rimg = PERM_DISABLE + m_BaseIcon
      Case PERM_DISABLE
         rimg = PERM_EMPTY + m_BaseIcon
      Case PERM_MIXED
         rimg = PERM_ENABLE + m_BaseIcon
   End Select
   
   If Left(Node.Key, 1) = "O" Then
      Node.Image = rimg
      If Node.Children > 0 Then
         Set cnode = Node.Child.FirstSibling
         Do While True
            cnode.Image = rimg
            m_svc(val(cnode.Tag), SVC_STATUS) = rimg
            If cnode.Index = cnode.LastSibling.Index Then Exit Do
            Set cnode = cnode.Next
         Loop
      End If
   Else
      n = 0
      Node.Image = rimg
      m_svc(val(Node.Tag), SVC_STATUS) = rimg
      Set cnode = Node.FirstSibling
      Do While True
         If cnode.Image <> rimg Then n = n + 1
         If cnode.Index = cnode.LastSibling.Index Then Exit Do
         Set cnode = cnode.Next
      Loop
      Node.Parent.Image = IIf(n > 0, PERM_MIXED + m_BaseIcon, rimg)
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tvObjSvc_NodeClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub usrApp_CodeChange()
On Error GoTo ErrHandle
   Dim s As String

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   m_GROUP_ID = ""
   m_USER_ID = ""
   txtUser.Text = ""
   m_obj.Clear
   m_svc.Clear
   m_perm.Clear
   m_arr.Clear
   m_grd.Rebind
      
   If usrApp.isValidCode And Len(usrApp.APP_CODE) > 0 Then
      m_APP_ID = usrApp.APP_ID
      m_APP_CODE = usrApp.APP_CODE

      If Not SEC_LstObjSvc(s) Then
         ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Else
      m_APP_ID = ""
      m_APP_CODE = ""
      
      tvObjSvc.Nodes.Clear
      m_obj.Clear
      m_svc.Clear
   End If
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "usrApp_CodeChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub usrApp_Validate(Cancel As Boolean)
   If Len(usrApp.Text) = 0 Then
      usrApp.Clear
      m_APP_ID = ""
   End If
End Sub



