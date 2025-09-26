VERSION 5.00
Begin VB.Form frmSelectNumType 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เลือก รูปแบบตัวเลข"
   ClientHeight    =   1785
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   3345
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1785
   ScaleWidth      =   3345
   StartUpPosition =   1  'CenterOwner
   Begin VB.OptionButton optArabicNum 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ตัวเลขอารบิก"
      Height          =   525
      Left            =   1050
      TabIndex        =   4
      Top             =   690
      Width           =   1245
   End
   Begin VB.OptionButton optThaiNum 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ตัวเลขไทย"
      Height          =   525
      Left            =   1050
      TabIndex        =   3
      Top             =   300
      Width           =   1245
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1125
      Left            =   90
      TabIndex        =   2
      Top             =   150
      Width           =   3105
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   315
      Left            =   1950
      TabIndex        =   1
      Top             =   1380
      Width           =   1245
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   315
      Left            =   90
      TabIndex        =   0
      Top             =   1380
      Width           =   1245
   End
End
Attribute VB_Name = "frmSelectNumType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmSelectNumType"

Private mSelected As Boolean
Private mNumTypeThai As Boolean
Private mLock As clsLockUI

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_NUM_TYPE_THAI() As Boolean
   P_NUM_TYPE_THAI = mNumTypeThai
End Property

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   
   If optThaiNum.value Then
      mNumTypeThai = True
   ElseIf optArabicNum.value Then
      mNumTypeThai = False
   End If
   
   mSelected = True
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   mSelected = False
   mNumTypeThai = True

   optThaiNum.value = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
