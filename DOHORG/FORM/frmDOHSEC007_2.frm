VERSION 5.00
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC007_2 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลจังหวัด"
   ClientHeight    =   3090
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7830
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3090
   ScaleWidth      =   7830
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   1
      Left            =   4013
      MaskColor       =   &H80000012&
      TabIndex        =   7
      Top             =   2535
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Index           =   0
      Left            =   2648
      MaskColor       =   &H80000012&
      TabIndex        =   6
      Top             =   2535
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin SmartUI.SUIFrame SUIFrame2 
      Height          =   2265
      Left            =   195
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   135
      Width           =   7425
      _ExtentX        =   13097
      _ExtentY        =   3995
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   8421504
      bordercolor1    =   8421504
      bordercolor2    =   14737632
      bordercolor3    =   8421504
      backcolor       =   -2147483633
      backstyle       =   1
      Begin VB.ComboBox cboRegion 
         Height          =   315
         ItemData        =   "frmDOHSEC007_2.frx":0000
         Left            =   1815
         List            =   "frmDOHSEC007_2.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   1005
         Width           =   4860
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         ItemData        =   "frmDOHSEC007_2.frx":0004
         Left            =   1800
         List            =   "frmDOHSEC007_2.frx":0006
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   1665
         Width           =   1320
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   0
         Left            =   585
         TabIndex        =   0
         Top             =   300
         Width           =   1950
         _ExtentX        =   3440
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "5"
         inputstyle      =   "7"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "รหัส :"
         captioncolor    =   16711680
         backcolor       =   16777215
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
         textdisablebkcolor=   12648447
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   3
         Left            =   585
         TabIndex        =   9
         Top             =   1005
         Width           =   4320
         _ExtentX        =   7620
         _ExtentY        =   609
         enabled         =   "False"
         maxlength       =   "0"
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
         caption         =   "ภาค :"
         captioncolor    =   16711680
         backcolor       =   16777215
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
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   4
         Left            =   585
         TabIndex        =   4
         Top             =   1320
         Width           =   6120
         _ExtentX        =   10795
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
         caption         =   "หมายเหตุ :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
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
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   1
         Left            =   2505
         TabIndex        =   1
         Top             =   300
         Width           =   4200
         _ExtentX        =   7408
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1000"
         caption         =   "ชื่อ   ไทย :"
         captioncolor    =   16711680
         backcolor       =   16777215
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
         textdisablebkcolor=   12648447
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   2
         Left            =   585
         TabIndex        =   10
         Top             =   1665
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   609
         enabled         =   "False"
         maxlength       =   "0"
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
         caption         =   "สถานะ :"
         captioncolor    =   16711680
         backcolor       =   16777215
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
         textalignment   =   2
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   5
         Left            =   2505
         TabIndex        =   2
         Top             =   645
         Width           =   4200
         _ExtentX        =   7408
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1000"
         caption         =   "อังกฤษ :"
         captioncolor    =   0
         backcolor       =   16777215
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
         textdisablebkcolor=   12648447
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
   End
End
Attribute VB_Name = "frmDOHSEC007_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmDOHSEC007_2"

Private mLock As clsLockUI
Private m_OldMP As Long
Public RetVal As eRetValue

Public PRV_CODE As String
Public PRV_NAME As String
Public PRV_NAME_EN As String
Public REGION_CODE As String
Public Remark As String
Public Status As String

Private Function Validate_Data(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle

   Validate_Data = False
   PRV_CODE = Trim(txtPrv(0).Text)
   If Len(PRV_CODE) = 0 Then
      Set ctrl = txtPrv(0)
      ErrMsg = MSG_ORG_ERR_0048
      Exit Function
   End If
   
   PRV_NAME = Trim(txtPrv(1).Text)
   If Len(PRV_NAME) = 0 Then
      Set ctrl = txtPrv(1)
      ErrMsg = MSG_ORG_ERR_0049
      Exit Function
   End If
   PRV_NAME_EN = Trim(txtPrv(5).Text)
   
   If cboRegion.Text = "" Then
      Set ctrl = cboRegion
      ErrMsg = MSG_ORG_ERR_0023
      Exit Function
   End If
   Remark = txtPrv(4).Text
   
   If Len(Status) = 0 Then
      Set ctrl = cboStatus
      ErrMsg = MSG_ORG_ERR_0025
      Exit Function
   End If
   
   Validate_Data = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub cboRegion_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If cboRegion.ListIndex = -1 Then
      REGION_CODE = ""
   Else
      REGION_CODE = g_LkRegion.ValueEx(cboRegion.ItemData(cboRegion.ListIndex), "REGION_CODE")
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRegion_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If cboStatus.ListIndex = -1 Then
      Status = ""
   Else
      Status = g_lkStatus.ValueEx(cboStatus.ItemData(cboStatus.ListIndex), "CODE")
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim s As String
   Dim ctrl As Control

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'OK
         
         If Not Validate_Data(s, ctrl) Then
            ShowMsg s, vbInformation
            mLock.UnlockUI
            
            If Not (ctrl Is Nothing) Then
               ctrl.SetFocus
            End If
            
            Exit Sub
            
         End If
         RetVal = ev_RET_OK
      Case 1 'Cancel
         RetVal = ev_RET_CANCEL
   End Select
   Me.Hide
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   'txtPrv(0).SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim i As Long
   
   Set mLock = New clsLockUI
   txtPrv(0).MaxLength = 5
   txtPrv(0).Text = PRV_CODE
   txtPrv(1).Text = PRV_NAME
   txtPrv(5).Text = PRV_NAME_EN
   cboRegion.Clear
   For i = 0 To g_LkRegion.Count - 1
      cboRegion.AddItem g_LkRegion.ValueEx(i, "REGION_NAME")
      cboRegion.ItemData(cboRegion.NewIndex) = i
      If g_LkRegion.ValueEx(i, "REGION_CODE") = REGION_CODE Then
         cboRegion.ListIndex = cboRegion.NewIndex
      End If
   Next i
   txtPrv(4).Text = Remark
   cboStatus.Clear
   For i = 0 To g_lkStatus.Count - 1
      cboStatus.AddItem g_lkStatus.ValueEx(i, "DESC")
       cboStatus.ItemData(cboStatus.NewIndex) = i
      If g_lkStatus.ValueEx(i, "CODE") = Status Then
         cboStatus.ListIndex = cboStatus.NewIndex
      End If
   Next i
   If Len(Status) = 0 Then
      cboStatus.ListIndex = 0
      cboStatus.Locked = True
      cboStatus.BackColor = &HFEF8EB
   End If
         
   m_OldMP = Screen.MousePointer
   Theme_SetForm Me
   Screen.MousePointer = vbDefault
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
   Screen.MousePointer = m_OldMP
   Set mLock = Nothing
   Set frmDOHSEC007_2 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


