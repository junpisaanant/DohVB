VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS303_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลการลงบัญชี"
   ClientHeight    =   5535
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10140
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5535
   ScaleWidth      =   10140
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5415
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   10035
      Begin VB.CommandButton cmdExit 
         Caption         =   "ปิด"
         Height          =   375
         Left            =   8520
         TabIndex        =   2
         Top             =   4950
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   180
         TabIndex        =   1
         Top             =   4950
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtJournalDesc 
         Height          =   735
         Left            =   1920
         TabIndex        =   3
         Top             =   4050
         Width           =   7935
         _ExtentX        =   3836
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
         MultiLine       =   -1  'True
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3735
         Left            =   180
         TabIndex        =   4
         Top             =   90
         Width           =   9645
         _ExtentX        =   17013
         _ExtentY        =   6588
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS303_1.frx":0000
         FormatStyle(2)  =   "frmACCS303_1.frx":015C
         FormatStyle(3)  =   "frmACCS303_1.frx":020C
         FormatStyle(4)  =   "frmACCS303_1.frx":02C0
         FormatStyle(5)  =   "frmACCS303_1.frx":0398
         FormatStyle(6)  =   "frmACCS303_1.frx":0450
         FormatStyle(7)  =   "frmACCS303_1.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS303_1.frx":0550
      End
      Begin VB.Label lblJournalDesc 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการลงบัญชี"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   4050
         Width           =   1590
      End
   End
End
Attribute VB_Name = "frmACCS303_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS303_1"
Private Const SCREEN_ID = "ACCS303_1"
Private Const TITLE_NAME = "ข้อมูลการลงบัญชี"

Private Enum GCOL
   C_JOURNAL_DESC
   C_
   C_COUNT
End Enum

Private mCArray As CgrdArray
Private mCGridEX As CGridEX

'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

'###############################################
'##                                Command Button Event                                    ##
'###############################################

'###############################################
'##                                     Common Event                                               ##
'###############################################

'###############################################
'##                                         Sub & Function                                            ##
'###############################################





