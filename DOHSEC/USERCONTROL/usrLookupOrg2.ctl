VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Begin VB.UserControl usrLookupOrg2 
   AutoRedraw      =   -1  'True
   ClientHeight    =   375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2145
   ClipControls    =   0   'False
   ScaleHeight     =   375
   ScaleWidth      =   2145
   Begin MSMask.MaskEdBox mskOrgCode 
      Height          =   300
      Left            =   1330
      TabIndex        =   0
      Top             =   30
      Width           =   750
      _ExtentX        =   1323
      _ExtentY        =   529
      _Version        =   393216
      MaxLength       =   5
      PromptChar      =   "_"
   End
   Begin VB.Label lblCaption 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "หน่วยงาน :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   225
      Left            =   0
      TabIndex        =   1
      Top             =   30
      Width           =   1300
   End
End
Attribute VB_Name = "usrLookupOrg2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_clr_bk As OLE_COLOR
Private m_clr_txt As OLE_COLOR
Private m_clr_cap As OLE_COLOR
Private m_isEnabled As Boolean

Private m_sOrgCode As String

Public Sub Clear()
   m_sOrgCode = ""
   mskOrgCode.Text = ""
End Sub


Public Property Get Text() As String
   Text = mskOrgCode.Text
End Property




Private Sub mskOrgCode_GotFocus()
   If Not UserControl.Ambient.UserMode Then Exit Sub
   mskOrgCode.SelStart = 0
   mskOrgCode.SelLength = Len(mskOrgCode.Text)
End Sub

Private Sub mskOrgCode_KeyPress(KeyAscii As Integer)
On Error GoTo ERR_HANDLER
   Dim s As String
   
   If Not UserControl.Ambient.UserMode Then Exit Sub
   
   If KeyAscii = vbKeyReturn Then
      KeyAscii = 0
      SendKeys "{TAB}"
   ElseIf KeyAscii >= 97 And KeyAscii <= 122 Then
      KeyAscii = KeyAscii - 32
   End If
   
   Exit Sub
ERR_HANDLER:
   Screen.MousePointer = vbDefault
   UserControl.Parent.Enabled = True
End Sub

Private Sub UserControl_ExitFocus()
   On Error Resume Next
   Dim s As String
   If Not UserControl.Ambient.UserMode Then Exit Sub
   s = Format$(Trim$(mskOrgCode.Text), "000")
   If Len(s) > 0 Then
      mskOrgCode.Text = s
   Else
      m_sOrgCode = ""
   End If
End Sub

Private Sub UserControl_InitProperties()
   m_clr_bk = vbButtonFace
   m_clr_txt = vbWindowText
   m_clr_cap = vbWindowText
   m_isEnabled = True
   
   Me.BackColor = m_clr_bk
   Me.TextColor = m_clr_txt
   lblCaption.ForeColor = m_clr_cap
   UserControl.Height = 375
   UserControl.Width = 6180
   
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
   m_clr_bk = PropBag.ReadProperty("clr_bk", vbButtonFace)
   UserControl.BackColor = m_clr_bk
      
   m_clr_txt = PropBag.ReadProperty("clr_txt", vbWindowText)
   mskOrgCode.ForeColor = m_clr_txt
   
   m_clr_cap = PropBag.ReadProperty("clr_cap", vbWindowText)
   lblCaption.ForeColor = m_clr_cap
   
   lblCaption.Caption = PropBag.ReadProperty("caption", "หน่วยงาน :")
   
   m_isEnabled = PropBag.ReadProperty("enabled", True)
   mskOrgCode.Enabled = m_isEnabled
End Sub


Private Sub UserControl_Resize()
   UserControl.Width = 2095 '2475
   UserControl.Height = 375
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
   PropBag.WriteProperty "clr_bk", m_clr_bk, vbButtonFace
   PropBag.WriteProperty "clr_txt", m_clr_txt, vbWindowText
   PropBag.WriteProperty "clr_cap", m_clr_cap, vbWindowText
   PropBag.WriteProperty "caption", lblCaption.Caption, ""
   PropBag.WriteProperty "enabled", m_isEnabled, True
End Sub

Public Property Get BackColor() As OLE_COLOR
   BackColor = m_clr_bk
End Property

Public Property Let BackColor(ByVal c As OLE_COLOR)
   m_clr_bk = c
   UserControl.BackColor = m_clr_bk
   PropertyChanged "clr_bk"
End Property

Public Property Get TextColor() As OLE_COLOR
   TextColor = m_clr_txt
End Property

Public Property Let TextColor(ByVal c As OLE_COLOR)
   m_clr_txt = c
   mskOrgCode.ForeColor = m_clr_txt
   PropertyChanged "clr_txt"
End Property

Public Property Get CaptionColor() As OLE_COLOR
   CaptionColor = m_clr_cap
End Property

Public Property Let CaptionColor(ByVal c As OLE_COLOR)
   m_clr_cap = c
   lblCaption.ForeColor = m_clr_cap
   PropertyChanged "clr_txt"
End Property

Public Property Get Enabled() As Boolean
   Enabled = m_isEnabled
End Property

Public Property Let Enabled(ByVal B As Boolean)
   m_isEnabled = B
   mskOrgCode.Enabled = m_isEnabled
   PropertyChanged "enabled"
End Property

Public Property Get Caption() As String
   Caption = lblCaption.Caption
End Property

Public Property Let Caption(ByVal s As String)
   lblCaption.Caption = s
   PropertyChanged "caption"
End Property


Public Property Get ORG_CODE() As String
   ORG_CODE = m_sOrgCode
End Property


Public Property Get isValidCode() As Boolean
   Dim s As String
      
   s = Format$(Trim$(mskOrgCode.Text), "000")
   If s <> m_sOrgCode Then
      If Len(s) = 0 Then
         isValidCode = True 'Code is Empty
      Else
         isValidCode = False
      End If
   Else
      isValidCode = True
   End If
End Property

   
   
Public Function GetOrg(ByRef ErrMsg As String) As Boolean
   Dim s As String
   Dim n As Long
   
   GetOrg = False
   
   s = Format$(Trim$(mskOrgCode.Text), "000")
   If Len(s) = 0 Then
      m_sOrgCode = ""
      mskOrgCode.Text = ""
      GetOrg = True
      Exit Function
   End If
   mskOrgCode.Text = s
         
   If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORG_CODE", s, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORG_STATUS", CODE_STATUS_E, ErrMsg) Then Exit Function
   'Call service
   If Not g_SASC.CallService("ORG_GetOrg", g_lTOSearch) Then
      ErrMsg = g_SASC.ErrMsg
      Exit Function
   End If
   
   If g_SASC.ReturnCode <> rcOK Then
      ErrMsg = g_SASC.fmtErrMsg
      Exit Function
   End If
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   If n > 0 Then
      m_sOrgCode = g_SASC.GetValue("ORG_CODE")
      mskOrgCode.Text = Format(m_sOrgCode, "000")
      GetOrg = True
   Else
       m_sOrgCode = ""
       ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0036, "หน่วยงาน")
   End If
End Function



Public Function AssignByOrgCode(ByVal OrgCode As String, ByRef ErrMsg As String) As Boolean
   mskOrgCode.Text = OrgCode
   If Not GetOrg(ErrMsg) Then Exit Function
   AssignByOrgCode = True
End Function

Public Property Get RawCode() As String
   RawCode = mskOrgCode.Text
End Property

Public Sub AssignRawCode(ByVal code As String)
   mskOrgCode.Text = code
End Sub

