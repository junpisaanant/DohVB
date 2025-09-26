VERSION 5.00
Begin VB.Form frmPreviewDialog 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "รายงาน"
   ClientHeight    =   7200
   ClientLeft      =   870
   ClientTop       =   1980
   ClientWidth     =   11715
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   11715
   ShowInTaskbar   =   0   'False
   Begin EMS.SVSP mSVSP 
      Height          =   6555
      Left            =   60
      TabIndex        =   1
      Top             =   90
      Width           =   11565
      _ExtentX        =   20399
      _ExtentY        =   11562
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10155
      TabIndex        =   0
      Top             =   6705
      Width           =   1425
   End
   Begin VB.Shape ShapControl 
      Height          =   435
      Left            =   165
      Top             =   210
      Width           =   11415
   End
End
Attribute VB_Name = "frmPreviewDialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmPreviewDialog"
Private Const FORM_TITLE = "รายงาน"

Private Const CONST_SHAPE_TOP = 210
Private Const CONST_SHAPE_LEFT = 165
Private Const CONST_SHAPE_WIDTH = 11415
Private Const CONST_SHAPE_HEIGHT = 435

Private Const CONST_CONTROL_TOP = 90
Private Const CONST_CONTROL_LEFT = 60
Private Const CONST_CONTROL_WIDTH = 11565
Private Const CONST_CONTROL_HEIGHT = 6555

Private Const CONST_BUTTON_TOP = 6705
Private Const CONST_BUTTON_LEFT = 10155
Private Const CONST_BUTTON_WIDTH = 1425
Private Const CONST_BUTTON_HEIGHT = 375
Private mLock As clsLockUI

'Property Let Document(vdata As Object)
'On Error GoTo ErrHandle
'
''   Set m_ObjPrint = vdata
''   VSPrint.Device = m_ObjPrint.Device
''   If m_ObjPrint.Paper <> 0 Then
''      VSPrint.PaperSize = m_ObjPrint.Paper
''   End If
''   m_ObjPrint.SetVp = VSPrint
'
'BEFORE_EXIT:
'   Exit Property
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "PropSet_Document")
'   Err.Raise gErrhandler.LastErrNo, "PropSet_Document", gErrhandler.LastErrMsg
'End Property
'
'Public Sub ShowReport()
'On Error GoTo ErrHandle
''   m_ObjPrint.ViewDoc
''   If Me.MousePointer <> vbDefault Then
''      Me.MousePointer = vbDefault
''   End If
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "ShowReport")
'   Err.Raise gErrhandler.LastErrNo, "ShowReport", gErrhandler.LastErrMsg
'End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SETUI()
On Error GoTo ErrHandle

ShapControl.Top = CONST_SHAPE_TOP
ShapControl.Left = CONST_SHAPE_LEFT
ShapControl.Width = CONST_SHAPE_WIDTH
ShapControl.Height = CONST_SHAPE_HEIGHT

mSVSP.Top = CONST_CONTROL_TOP
mSVSP.Left = CONST_CONTROL_LEFT
mSVSP.Width = CONST_CONTROL_WIDTH
mSVSP.Height = CONST_CONTROL_HEIGHT


cmdClose.Top = CONST_BUTTON_TOP
cmdClose.Left = CONST_BUTTON_LEFT
cmdClose.Width = CONST_BUTTON_WIDTH
cmdClose.Height = CONST_BUTTON_HEIGHT


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   Err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Call InitForm_Style(Me, True, True)
   Call SETUI
   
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



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Sub InitForm_Style(frm As Form, Optional ByVal blnSetGrid As Boolean = False, Optional ByVal blnSetCommand As Boolean = False, Optional ByVal blnSetOptionButton As Boolean = False)
On Error GoTo ErrHandle
Dim color As Variant
Dim color1 As Variant
Dim color2 As Variant
Dim color3 As Variant
Dim blnGetPMErr As Boolean 'Get Permission

Dim ctrl As control
   
   color = &HE0FCF7
   color1 = &H903030
   color2 = &H43BF2B
   color3 = &H43BF2B
   
   'Frm.Icon = LoadResPicture("SEARCH", vbResIcon)
   frm.Icon = LoadResPicture(103, vbResIcon)
   
'------------- Permission -------------------------------------
   If CHECK_PERMISSION Then
      If Not gSaSc Is Nothing Then
         If gSaSc.State = STATE_READY And (frm.Name <> "frmMsgBox" And frm.Name <> "frmMain") Then
            If Not SetTagPermission(frm, , False) Then
               blnGetPMErr = True
            End If
         End If
      End If
   End If
'--------------------------------------------------------------
   
   For Each ctrl In frm.Controls
      If TypeOf ctrl Is OptionButton Then
      
        If blnSetOptionButton Then
            ctrl.BackColor = vbWhite
        End If
        
      ElseIf TypeOf ctrl Is GridEX Then
      
        If blnSetGrid Then
            ctrl.BackColorHeader = COLOR_HEAD_GRID
            ctrl.ForeColorHeader = COLOR_FORE_HEAD_GRID
        End If
        
      ElseIf TypeOf ctrl Is CommandButton Then


        ' If Trim$(ctrl.Caption) = "" Then
        '    ctrl.Caption = "..."
        '    ctrl.ButtonStyle = 0
         'Else
         '   ctrl.BackColor = &H8000000F
          '   ctrl.ButtonStyle = 0
        ' End If
            
           ' ctrl.BackColor = color3
            'ctrl.ForeColor = color1
             ctrl.MousePointer = 99
             'ctrl.MouseIcon = LoadResPicture("HAND", vbResIcon)
             ctrl.MouseIcon = LoadResPicture(102, vbResIcon)
             
'------------- Permission -------------------------------------
      If CHECK_PERMISSION Then
         
         
         If Not blnGetPMErr Then
            ctrl.enabled = cBoolTag(ctrl.tag)
         End If
      End If
'--------------------------------------------------------------
             
             
      End If
   Next ctrl
   
   Exit Sub
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitForm_Style")
   Err.Raise gErrhandler.LastErrNo, "InitForm_Style", gErrhandler.LastErrMsg
End Sub

