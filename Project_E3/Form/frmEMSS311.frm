VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{29961412-F89C-4F6C-8F23-EC11A54A81F5}#2.0#0"; "EMS_Control.ocx"
Begin VB.Form frmEMSS311 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS311.frx":0000
   ClientHeight    =   6990
   ClientLeft      =   2085
   ClientTop       =   2370
   ClientWidth     =   11925
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6990
   ScaleWidth      =   11925
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10560
      TabIndex        =   29
      Top             =   6600
      Width           =   1100
   End
   Begin VB.Frame fraBB 
      BackColor       =   &H00FFFFFF&
      Height          =   4035
      Left            =   0
      TabIndex        =   17
      Top             =   2520
      Width           =   11655
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   10440
         TabIndex        =   28
         Top             =   3660
         Width           =   1100
      End
      Begin EMS_Control.SmartTab SmartTab1 
         Height          =   375
         Left            =   2760
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   480
         Width           =   8295
         _ExtentX        =   14631
         _ExtentY        =   661
         CaptionColor    =   4210752
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         FocusLineColor  =   0
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   300
         Left            =   9330
         TabIndex        =   27
         Top             =   3660
         Width           =   1100
      End
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ล้าง"
         Height          =   300
         Left            =   1230
         TabIndex        =   26
         Top             =   3660
         Width           =   1100
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   300
         Left            =   120
         TabIndex        =   25
         Top             =   3660
         Width           =   1100
      End
      Begin VB.ComboBox cboDetailID 
         Height          =   315
         ItemData        =   "frmEMSS311.frx":0005
         Left            =   1080
         List            =   "frmEMSS311.frx":0027
         Style           =   2  'Dropdown List
         TabIndex        =   18
         Top             =   480
         Width           =   735
      End
      Begin VB.Frame fra2 
         BackColor       =   &H00E8EFE0&
         Height          =   2775
         Left            =   150
         TabIndex        =   21
         Top             =   840
         Width           =   11415
         Begin GridEX20.GridEX grdData2 
            Height          =   2295
            Left            =   120
            TabIndex        =   22
            Top             =   120
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   4048
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmEMSS311.frx":004F
            Column(2)       =   "frmEMSS311.frx":0173
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS311.frx":02BB
            FormatStyle(2)  =   "frmEMSS311.frx":039B
            FormatStyle(3)  =   "frmEMSS311.frx":04F7
            FormatStyle(4)  =   "frmEMSS311.frx":05A7
            FormatStyle(5)  =   "frmEMSS311.frx":065B
            FormatStyle(6)  =   "frmEMSS311.frx":0733
            ImageCount      =   0
            PrinterProperties=   "frmEMSS311.frx":07EB
         End
         Begin VB.Label Label6 
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   120
            TabIndex        =   69
            Top             =   2490
            Width           =   825
         End
         Begin VB.Label Label5 
            BackStyle       =   0  'Transparent
            Caption         =   "กรอกเฉพาะรายการที่ไม่มีในรหัสบริการก่อน"
            Height          =   255
            Left            =   870
            TabIndex        =   68
            Top             =   2490
            Width           =   3165
         End
      End
      Begin VB.Frame fra3 
         BackColor       =   &H00E8EFE0&
         Height          =   2715
         Left            =   150
         TabIndex        =   23
         Top             =   840
         Width           =   11415
         Begin VB.Frame fraPP 
            BackColor       =   &H00E8EFE0&
            Caption         =   "รายการอะไหล่ที่ใช้"
            Height          =   2595
            Left            =   90
            TabIndex        =   24
            Top             =   60
            Width           =   11175
            Begin VB.Frame fraPPEdit 
               BackColor       =   &H00E8EFE0&
               BorderStyle     =   0  'None
               Height          =   705
               Left            =   60
               TabIndex        =   50
               Top             =   1800
               Width           =   11025
               Begin VB.CommandButton cmdAddParts 
                  Caption         =   "เพิ่มรายการ"
                  Height          =   300
                  Left            =   8700
                  TabIndex        =   55
                  Top             =   30
                  Width           =   1100
               End
               Begin VB.CommandButton cmdPartsCode 
                  Caption         =   "..."
                  Height          =   300
                  Left            =   3720
                  TabIndex        =   54
                  TabStop         =   0   'False
                  Top             =   30
                  Width           =   300
               End
               Begin VB.OptionButton optE 
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "สำหรับเครื่องจักรกล"
                  Height          =   315
                  Left            =   4500
                  TabIndex        =   52
                  Top             =   390
                  Value           =   -1  'True
                  Width           =   1815
               End
               Begin VB.OptionButton optT 
                  BackColor       =   &H00E8EFE0&
                  Caption         =   "สำหรับอุปกรณ์ติดรถ"
                  Height          =   315
                  Left            =   6780
                  TabIndex        =   53
                  Top             =   390
                  Width           =   1815
               End
               Begin VB.CommandButton cmdOKParts 
                  Caption         =   "ตกลง"
                  Height          =   300
                  Left            =   8700
                  TabIndex        =   58
                  Top             =   390
                  Width           =   1100
               End
               Begin EMS.SmartTextBox txtPartsCode 
                  Height          =   315
                  Left            =   1260
                  TabIndex        =   57
                  TabStop         =   0   'False
                  Top             =   30
                  Width           =   2415
                  _ExtentX        =   4260
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  MaxValue        =   0
                  MaxLength       =   9
                  ScrollBars      =   0
                  TabOnEnter      =   0   'False
                  Text            =   ""
                  ForeColor       =   -2147483630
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
               Begin EMS.SmartTextBox txtAmount 
                  Height          =   315
                  Left            =   1260
                  TabIndex        =   51
                  Top             =   390
                  Width           =   975
                  _ExtentX        =   1720
                  _ExtentY        =   556
                  Alignment       =   1
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
                  DisableForeColor=   0
                  InputStyle      =   1
                  MaxValue        =   0
                  MaxLength       =   6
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
               Begin EMS.SmartTextBox txtPartsName 
                  Height          =   315
                  Left            =   4500
                  TabIndex        =   59
                  TabStop         =   0   'False
                  Top             =   30
                  Width           =   4095
                  _ExtentX        =   7223
                  _ExtentY        =   556
                  BorderStyle     =   0
                  BorderColor     =   0
                  DisableBackColor=   14936298
                  DisableForeColor=   0
                  Enabled         =   0   'False
                  MaxValue        =   0
                  MaxLength       =   0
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
               Begin VB.CommandButton cmdEditParts 
                  Caption         =   "แก้ไขรายการ"
                  Height          =   300
                  Left            =   9840
                  TabIndex        =   56
                  Top             =   30
                  Width           =   1185
               End
               Begin VB.CommandButton cmdCancelParts 
                  Caption         =   "ยกเลิกรายการ"
                  Height          =   300
                  Left            =   9840
                  TabIndex        =   60
                  Top             =   390
                  Width           =   1185
               End
               Begin VB.CommandButton cmdDeleteParts 
                  Caption         =   "ลบรายการ"
                  Height          =   300
                  Left            =   9840
                  TabIndex        =   65
                  Top             =   390
                  Width           =   1185
               End
               Begin VB.Label Label7 
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "จำนวนที่ขอเบิก"
                  ForeColor       =   &H00FF0000&
                  Height          =   375
                  Left            =   60
                  TabIndex        =   64
                  Top             =   390
                  Width           =   1455
               End
               Begin VB.Label lblPartsCode 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หมายเลขอะไหล่"
                  ForeColor       =   &H00FF0000&
                  Height          =   375
                  Left            =   -60
                  TabIndex        =   63
                  Top             =   30
                  Width           =   1215
               End
               Begin VB.Label Label4 
                  Alignment       =   1  'Right Justify
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "ชื่อ"
                  Height          =   375
                  Left            =   4020
                  TabIndex        =   62
                  Top             =   30
                  Width           =   375
               End
               Begin VB.Label Label3 
                  BackColor       =   &H00FFFFFF&
                  BackStyle       =   0  'Transparent
                  Caption         =   "หน่วย"
                  Height          =   375
                  Left            =   2340
                  TabIndex        =   61
                  Top             =   390
                  Width           =   735
               End
            End
            Begin GridEX20.GridEX grdData3 
               Height          =   1155
               Left            =   120
               TabIndex        =   49
               Top             =   240
               Width           =   10935
               _ExtentX        =   19288
               _ExtentY        =   2037
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               MethodHoldFields=   -1  'True
               GroupByBoxVisible=   0   'False
               DataMode        =   99
               ColumnHeaderHeight=   285
               IntProp1        =   0
               IntProp2        =   0
               IntProp7        =   0
               ColumnsCount    =   7
               Column(1)       =   "frmEMSS311.frx":09C3
               Column(2)       =   "frmEMSS311.frx":0AE7
               Column(3)       =   "frmEMSS311.frx":0BEB
               Column(4)       =   "frmEMSS311.frx":0CF3
               Column(5)       =   "frmEMSS311.frx":0DEB
               Column(6)       =   "frmEMSS311.frx":0EEB
               Column(7)       =   "frmEMSS311.frx":0FEB
               FormatStylesCount=   6
               FormatStyle(1)  =   "frmEMSS311.frx":10F7
               FormatStyle(2)  =   "frmEMSS311.frx":11D7
               FormatStyle(3)  =   "frmEMSS311.frx":1333
               FormatStyle(4)  =   "frmEMSS311.frx":13E3
               FormatStyle(5)  =   "frmEMSS311.frx":1497
               FormatStyle(6)  =   "frmEMSS311.frx":156F
               ImageCount      =   0
               PrinterProperties=   "frmEMSS311.frx":1627
            End
            Begin VB.Label Label11 
               BackStyle       =   0  'Transparent
               Caption         =   "กรอกเฉพาะรายการที่ไม่มีในรหัสบริการก่อน"
               Height          =   255
               Left            =   870
               TabIndex        =   71
               Top             =   1470
               Width           =   3165
            End
            Begin VB.Label Label8 
               BackStyle       =   0  'Transparent
               Caption         =   "หมายเหตุ"
               ForeColor       =   &H000000FF&
               Height          =   255
               Left            =   120
               TabIndex        =   70
               Top             =   1470
               Width           =   825
            End
         End
      End
      Begin VB.Frame fra1 
         BackColor       =   &H00E8EFE0&
         Height          =   2775
         Left            =   150
         TabIndex        =   19
         Top             =   840
         Width           =   11415
         Begin GridEX20.GridEX grdData1 
            Height          =   2295
            Left            =   120
            TabIndex        =   20
            Top             =   120
            Width           =   11175
            _ExtentX        =   19711
            _ExtentY        =   4048
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   2
            Column(1)       =   "frmEMSS311.frx":17FF
            Column(2)       =   "frmEMSS311.frx":1923
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS311.frx":1A6B
            FormatStyle(2)  =   "frmEMSS311.frx":1B4B
            FormatStyle(3)  =   "frmEMSS311.frx":1CA7
            FormatStyle(4)  =   "frmEMSS311.frx":1D57
            FormatStyle(5)  =   "frmEMSS311.frx":1E0B
            FormatStyle(6)  =   "frmEMSS311.frx":1EE3
            ImageCount      =   0
            PrinterProperties=   "frmEMSS311.frx":1F9B
         End
         Begin VB.Label Label2 
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H000000FF&
            Height          =   255
            Left            =   120
            TabIndex        =   67
            Top             =   2490
            Width           =   825
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "กรอกเฉพาะรายการที่ไม่มีในรหัสบริการก่อน"
            Height          =   255
            Left            =   870
            TabIndex        =   66
            Top             =   2490
            Width           =   3165
         End
      End
      Begin VB.Label Label10 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "กำหนดรหัสบริการ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   120
         TabIndex        =   32
         Top             =   120
         Width           =   1575
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสบริการ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   480
         Width           =   855
      End
   End
   Begin VB.Frame fraHH 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   2475
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin VB.CheckBox chkStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้"
         Height          =   255
         Left            =   9840
         TabIndex        =   8
         Top             =   1380
         Value           =   1  'Checked
         Width           =   615
      End
      Begin VB.ComboBox cboModelType 
         Height          =   315
         ItemData        =   "frmEMSS311.frx":2173
         Left            =   8640
         List            =   "frmEMSS311.frx":2175
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   630
         Width           =   2955
      End
      Begin VB.CommandButton cmdSp1 
         Caption         =   "สำเนารูปแบบบริการ"
         Height          =   300
         Left            =   5880
         TabIndex        =   14
         Top             =   2100
         Width           =   1815
      End
      Begin VB.CommandButton cmdHSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   3600
         TabIndex        =   12
         Top             =   2100
         Width           =   1100
      End
      Begin VB.CommandButton cmdHPrint 
         Caption         =   "พิมพ์"
         Height          =   300
         Left            =   4740
         TabIndex        =   13
         Top             =   2100
         Width           =   1100
      End
      Begin VB.CommandButton cmdHAdd 
         Caption         =   "เพิ่ม"
         Height          =   300
         Left            =   180
         TabIndex        =   9
         Top             =   2100
         Width           =   1100
      End
      Begin VB.CommandButton cmdHEdit 
         Caption         =   "แก้ไข"
         Height          =   300
         Left            =   1320
         TabIndex        =   10
         Top             =   2100
         Width           =   1100
      End
      Begin VB.CommandButton cmdHDelete 
         Caption         =   "ลบ"
         Height          =   300
         Left            =   2460
         TabIndex        =   11
         Top             =   2100
         Width           =   1100
      End
      Begin VB.CommandButton cmdHSave 
         Caption         =   "บันทึก"
         Height          =   300
         Left            =   9360
         TabIndex        =   15
         Top             =   2100
         Width           =   1100
      End
      Begin VB.CommandButton cmdHCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   10500
         TabIndex        =   16
         Top             =   2100
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9840
         TabIndex        =   33
         TabStop         =   0   'False
         Top             =   1740
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtUpdater 
         Height          =   315
         Left            =   7200
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   1740
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtCreateDate 
         Height          =   315
         Left            =   4800
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   1740
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtCreater 
         Height          =   315
         Left            =   2100
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   1740
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtNote 
         Height          =   315
         Left            =   2100
         TabIndex        =   7
         Top             =   1380
         Width           =   7440
         _ExtentX        =   16510
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
         MultiLine       =   -1  'True
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtModelCycle 
         Height          =   315
         Left            =   2100
         TabIndex        =   5
         Top             =   960
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   9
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
      Begin EMS.SmartTextBox txtModelCode 
         Height          =   315
         Left            =   540
         TabIndex        =   1
         Top             =   600
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   10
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
      Begin EMS.SmartTextBox txtModelName 
         Height          =   315
         Left            =   2100
         TabIndex        =   3
         Top             =   600
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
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
      Begin EMS.SmartTextBox txtFuel 
         Height          =   315
         Left            =   6300
         TabIndex        =   6
         Top             =   960
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   3
         MaxValue        =   0
         MaxLength       =   8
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
      Begin VB.CommandButton cmdModelID 
         Caption         =   "..."
         Height          =   300
         Left            =   1200
         TabIndex        =   2
         Top             =   600
         Width           =   300
      End
      Begin VB.Label lblFuel2 
         BackStyle       =   0  'Transparent
         Caption         =   "(กม./ชม./วัน ต่อลิตร)"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   7260
         TabIndex        =   48
         Top             =   1020
         Width           =   1815
      End
      Begin VB.Label lblFuel1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ค่ามาตรฐานการใช้น้ำมัน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   4380
         TabIndex        =   47
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label lblModelCycle 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "รอบบริการ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1320
         TabIndex        =   46
         Top             =   1020
         Width           =   735
      End
      Begin VB.Label lblModelID 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "รหัส"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   120
         TabIndex        =   45
         Top             =   600
         Width           =   375
      End
      Begin VB.Label lblModelType 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิดเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   7290
         TabIndex        =   44
         Top             =   660
         Width           =   1275
      End
      Begin VB.Label lblModelName 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อ"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1800
         TabIndex        =   43
         Top             =   600
         Width           =   255
      End
      Begin VB.Label lblNote 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   375
         Left            =   1200
         TabIndex        =   42
         Top             =   1320
         Width           =   855
      End
      Begin VB.Label Label9 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "กำหนดรูปแบบบริการ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   90
         TabIndex        =   41
         Top             =   180
         Width           =   1695
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   375
         Left            =   1560
         TabIndex        =   40
         Top             =   1740
         Width           =   495
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   4020
         TabIndex        =   39
         Top             =   1740
         Width           =   735
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8820
         TabIndex        =   38
         Top             =   1740
         Width           =   975
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   6420
         TabIndex        =   37
         Top             =   1740
         Width           =   735
      End
   End
End
Attribute VB_Name = "frmEMSS311"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mCArray1 As CgrdArray
Private mCGridEx1 As CGridEX
Private mCArray2 As CgrdArray
Private mCGridEx2 As CGridEX
Private mCArray3 As CgrdArray
Private mCGridEx3 As CGridEX

Private Const CONST_DESC_MAX_LENGTH = 200

Private Const CONST_COL_COUNT_E = 2
Private Const CONST_E_NO = 0
Private Const CONST_E_SERVICE_DESC = 1

Private Const CONST_COL_COUNT_T = 2
Private Const CONST_T_NO = 0
Private Const CONST_T_SERVICE_DESC = 1

Private Const CONST_COL_COUNT_P = 11
Private Const CONST_PART_NO = 0
Private Const CONST_MAKE_CODE = 2 '1
Private Const CONST_PART_CODE = 3 '2
Private Const CONST_PART_NAME = 4 '3
Private Const CONST_PART_TYPE_CODE = 7 '4
Private Const CONST_UNIT_SHORT_NAME = 5 '5
Private Const CONST_DETAIL_TYPE_SHOW = 1 '6
Private Const CONST_AMOUNT = 6 '7

Private Const CONST_PART_ID = 8
Private Const CONST_DETAIL_TYPE = 9
Private Const CONST_UNIT_CODE = 10

Private Const DETAIL_TYPE_EQUIPMENT = "เครื่องจักรกล"
Private Const DETAIL_TYPE_TOOL = "อุปกรณ์ติดรถ"
Private Const DETAIL_TYPE_EQUIPMENT_FLAG = "E"
Private Const DETAIL_TYPE_TOOL_FLAG = "T"

Private mLastModelCode As String
Private mClearGrid As Boolean

Private mPartID As String
Private mMakeCode As String
Private mPartCode As String
Private mPartName As String
Private mPartTypeCode As String
Private mUnitCode As String
Private mUnitShortName As String

Private mRowUpdateSum As Long

Private mLoad As Boolean
Private mCanEditModelType As Boolean
Private mModelID As String
Private mMode As Enum_ScrMode
Private mHMode As Enum_ScrMode
Private mPMode As Enum_ScrMode

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS311"
Private mLock As New clsLockUI
Private Const FORM_TITLE = "กำหนดรูปแบบบริการหล่อลื่น"

Private Sub cboDetailID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not mLoad Then
      GoTo BEFORE_EXIT
   End If

   If Not RefreshModelDetail Then
      GoTo BEFORE_EXIT
   End If
   
   If cboDetailID.enabled And fraBB.enabled Then
      cboDetailID.SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDetailID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboModelType_Click()
On Error GoTo ErrHandle

   If cboModelType.listindex = 1 Then
      lblFuel1.Visible = False
      lblFuel2.Visible = False
      txtFuel.Visible = False
      txtFuel.Text = ""
   Else
      lblFuel1.Visible = True
      lblFuel2.Visible = True
      txtFuel.Visible = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboModelType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddParts_Click()
On Error GoTo ErrHandle

   mPMode = Add
   Call SetModeP

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddParts_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelParts_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray3.ItemCount > 0 Then
      mPMode = Ready
   Else
      mPMode = Initial
   End If
   Call SetLocalMode
   Call FillData3
   'Call SetModeP
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelParts_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, "รหัสบริการ " & cboDetailID.Text & " ทั้งหมด"), vbDefaultButton2 + vbQuestion + vbYesNo, MSG_TITLE_QUESTION, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   mClearGrid = True
   Call Clear1
   Call Clear2
   Call Clear3
   
   If Not UpdateModelDetail Then
      GoTo BEFORE_EXIT
   End If
   
   If Not RefreshModelDetail Then
      GoTo BEFORE_EXIT
   End If

   If cmdEdit.enabled Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   If cmdDelete.enabled And cmdDelete.Visible Then
      cmdDelete.SetFocus
   End If
   
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Clear1()
On Error GoTo ErrHandle

   mCArray1.Clear
   mCGridEx1.Rebind
   grdData1.ColumnAutoResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear1")
   err.Raise gErrhandler.LastErrNo, "Clear1", gErrhandler.LastErrMsg
End Sub

Private Sub Clear2()
On Error GoTo ErrHandle

   mCArray2.Clear
   mCGridEx2.Rebind
   grdData2.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear2")
   err.Raise gErrhandler.LastErrNo, "Clear2", gErrhandler.LastErrMsg
End Sub

Private Sub Clear3()
On Error GoTo ErrHandle

   mCArray3.Clear
   mCGridEx3.Rebind
   grdData3.ColumnAutoResize = True
   txtAmount.Text = ""
   txtPartsCode.Text = ""
   txtPartsName.Text = ""
   optE.value = False
   optT.value = False
   mPartID = ""
   mPartCode = ""
   mMakeCode = ""
   mPartName = ""
   mPartTypeCode = ""
   mUnitCode = ""
   mUnitShortName = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Clear3")
   err.Raise gErrhandler.LastErrNo, "Clear3", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDeleteParts_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim lngRow As Long

   If grdData3.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   lngRow = grdData3.RowIndex(grdData3.row)
   mCArray3.Remove lngRow
   Call RefreshGridNo3
   grdData3.row = lngRow
   
   If mCArray3.ItemCount > 0 Then
      mPMode = Ready
   Else
      mPMode = Initial
   End If
   Call SetModeP

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   If cmdDeleteParts.enabled And cmdDeleteParts.Visible Then
      cmdDeleteParts.SetFocus
   End If
   
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteParts_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditParts_Click()
On Error GoTo ErrHandle

   If mCArray3.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   If Not ValidateData_P Then
      GoTo BEFORE_EXIT
   End If
   Call EditModelDetail_P
   Call FillData3
   'mPMode = Edit
   'Call SetModeP

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditParts_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub EditModelDetail_P()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
      
   Dim strDetailType As String
   Dim strDetailTypeFlag As String
   
   If optE.value Then
      strDetailTypeFlag = DETAIL_TYPE_EQUIPMENT_FLAG
      strDetailType = DETAIL_TYPE_EQUIPMENT
   ElseIf optT.value Then
      strDetailTypeFlag = DETAIL_TYPE_TOOL_FLAG
      strDetailType = DETAIL_TYPE_TOOL
   End If
      
   mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_PART_ID) = mPartID
   mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_MAKE_CODE) = mMakeCode
   mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_PART_CODE) = txtPartsCode.Text
   mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_PART_NAME) = mPartName
   mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_PART_TYPE_CODE) = mPartTypeCode
   mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_UNIT_SHORT_NAME) = mUnitShortName
   mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_DETAIL_TYPE) = strDetailTypeFlag
   mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_DETAIL_TYPE_SHOW) = strDetailType
   
   mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_AMOUNT) = CStr(val(txtAmount.Text))
   
   grdData3.RefreshRowIndex (grdData3.RowIndex(grdData3.row))

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "EditModelDetail_P")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdHDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If MsgBox(GetMsg(Delete_Data_Confirm, "รูปแบบบริการรหัส " & txtModelCode.Text & " "), vbDefaultButton2 + vbQuestion + vbYesNo, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeleteModel Then
      GoTo BEFORE_EXIT
   End If
   
   mMode = Initial
   Call SetHMode(mMode)
   
   txtModelCode.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   If txtModelCode.enabled And txtModelCode.Visible Then
      txtModelCode.SetFocus
   End If
   
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdHDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function DeleteModel() As Boolean
On Error GoTo ErrHandle
   
   Dim strServiceName As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strRetMsg As String
   
   DeleteModel = False
   
   strServiceName = "E3_DelModel"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MODEL_ID", mModelID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteModel = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteModel")
   err.Raise gErrhandler.LastErrNo, "DeleteModel", gErrhandler.LastErrMsg
End Function

Private Function PrintReport(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSR315
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
   
   Call clsReport.AddParam(Trim$(txtModelCode.Text), "MODEL_CODE")

   If Not clsReport.Prints(Errcode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdHPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Errcode As Long

   If Not PrintReport(Errcode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hwnd, True)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdHPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdHSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectModel Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdHSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdModelID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectModel Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdModelID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectModel() As Boolean
On Error GoTo ErrHandle

   Dim strID As String
   Dim strCode As String
   Dim blnSelect As Boolean

   SelectModel = False

   frmEMSS_304.show vbModal
      blnSelect = frmEMSS_304.Get_Select
      strCode = frmEMSS_304.Get_ModelCode
      strID = frmEMSS_304.Get_ModelID
   Unload frmEMSS_304
   
   If blnSelect Then
      txtModelCode.Text = strCode
      mModelID = strCode
      If Not GetModel Then
         GoTo BEFORE_EXIT
      End If
      mHMode = Ready
   End If
   mMode = Initial
   Call SetHMode(mHMode)
   
   Me.enabled = True
   If txtModelCode.enabled Then
      txtModelCode.SetFocus
   End If

   SelectModel = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectModel")
   err.Raise gErrhandler.LastErrNo, "SelectModel", gErrhandler.LastErrMsg
End Function

Private Sub cmdOKParts_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData_P Then
      GoTo BEFORE_EXIT
   End If

   Call AddModelDeatil_P

   mPMode = Add
   Call SetModeP

'   If grdData3.ItemCount > 0 Then
'      mPMode = Ready
'   Else
'      mPMode = Initial
'   End If
'   Call SetModeP
'
'   If mMode = Add Then
'      If grdData3.ItemCount > 0 Then
'         grdData3.Row = grdData3.ItemCount
'      End If
'   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOKParts_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub AddModelDeatil_P()
On Error GoTo ErrHandle

   Dim pData3() As String

   ReDim pData3(CONST_COL_COUNT_P - 1) As String
 
   pData3(CONST_PART_NO) = grdData3.ItemCount + 1
   pData3(CONST_MAKE_CODE) = mMakeCode
   pData3(CONST_PART_CODE) = txtPartsCode.Text
   pData3(CONST_PART_NAME) = mPartName
   pData3(CONST_PART_TYPE_CODE) = mPartTypeCode
   pData3(CONST_UNIT_SHORT_NAME) = mUnitShortName
   
   If optE.value Then
      pData3(CONST_DETAIL_TYPE) = DETAIL_TYPE_EQUIPMENT_FLAG
      pData3(CONST_DETAIL_TYPE_SHOW) = DETAIL_TYPE_EQUIPMENT
   ElseIf optT.value Then
      pData3(CONST_DETAIL_TYPE) = DETAIL_TYPE_TOOL_FLAG
      pData3(CONST_DETAIL_TYPE_SHOW) = DETAIL_TYPE_TOOL
   End If
   
   pData3(CONST_AMOUNT) = CStr(val(txtAmount.Text))
   pData3(CONST_PART_ID) = mPartID
   
   If Not mCArray3.Add(pData3) Then
      GoTo BEFORE_EXIT
   End If
   
   mCGridEx3.Rebind
   grdData3.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddModelDeatil_P")
   err.Raise gErrhandler.LastErrNo, "AddModelDeatil_P", gErrhandler.LastErrMsg
End Sub

Private Function CheckDupModelDetail_P() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim strID1 As String
   Dim strID2 As String
   Dim strDT1 As String
   Dim strDT2 As String

   CheckDupModelDetail_P = False

   lngRow = grdData3.ItemCount
   strID1 = mPartID
   If optE.value Then
      strDT1 = DETAIL_TYPE_EQUIPMENT_FLAG
   ElseIf optT.value Then
      strDT1 = DETAIL_TYPE_TOOL_FLAG
   End If
   For i = 1 To lngRow
      strID2 = mCArray3.Data(grdData3.RowIndex(i), CONST_PART_ID)
      strDT2 = mCArray3.Data(grdData3.RowIndex(i), CONST_DETAIL_TYPE)
      If strID1 = strID2 And strDT1 = strDT2 Then
         If mPMode <> Add And i <> grdData3.row Then
            MsgBox GetMsg(Duplicate_Data, "รายการอะไหล่ที่ใช้"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.enabled = True
            If cmdPartsCode.enabled Then
               cmdPartsCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         ElseIf mPMode = Add Then
            MsgBox GetMsg(Duplicate_Data, "รายการอะไหล่ที่ใช้"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.enabled = True
            If cmdPartsCode.enabled Then
               cmdPartsCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   Next i
   
   CheckDupModelDetail_P = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDupModelDetail_P")
   err.Raise gErrhandler.LastErrNo, "CheckDupModelDetail_P", gErrhandler.LastErrMsg
End Function

Private Sub cmdPartsCode_Click()
On Error GoTo ErrHandle

   Dim col As Collection
   Set col = New Collection

   frmEMSS635.lSTATUS = "Y"
   frmEMSS635.show vbModal
   If frmEMSS635.Choose Then
      Set col = frmEMSS635.ColClsPart
      mPartID = CStr(col.Item(1).PartID)
      mPartCode = col.Item(1).PartCode
      mMakeCode = col.Item(1).MakeCode
      mPartName = col.Item(1).PartName
      mPartTypeCode = col.Item(1).PartTypeCode
      mUnitCode = col.Item(1).UnitCode
      mUnitShortName = col.Item(1).UnitName
      txtPartsCode.Text = mPartCode
      txtPartsName.Text = mPartName
      If txtAmount.enabled Then
         txtAmount.SetFocus
      End If
   End If
   Unload frmEMSS635
   
BEFORE_EXIT:
   Set col = Nothing
   Exit Sub
ErrHandle:
   Set col = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "cmdPartsCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSp1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not CopyModelDatail Then
      GoTo BEFORE_EXIT
   End If
   
   If Not RefreshModelDetail Then
      GoTo BEFORE_EXIT
   End If
   
   Me.enabled = True
   If cboDetailID.enabled And fraBB.enabled Then
      cboDetailID.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSp1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CopyModelDatail() As Boolean
On Error GoTo ErrHandle
   
   Dim strID As String
   Dim strCode As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   
   CopyModelDatail = False
   
   If mHMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
   
   'frmEMSS311a.Show vbModal
   frmEMSS_304.show vbModal
   strCode = frmEMSS_304.Get_ModelCode
   strID = frmEMSS_304.Get_ModelID
   Unload frmEMSS_304
   If Len(strID) > 0 Then
   
'------------------------------------------------
   
      strServiceName = "E3_CopModelDetail"
      
      lngSin = gSASc.SASDAlloc
      
      If Not SASDClear(gSASc, lngSin) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDAddVar(gSASc, lngSin, "SRC_MODEL", strID) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "DES_MODEL", mModelID) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      If Not SASDShow_Return_None(gSASc, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
 '------------------------------------------------
      
   End If
   
   mMode = Ready
   'Call SetMode(Me, mMode)
   Call SetLocalMode
   
   CopyModelDatail = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CopyModelDatail")
   err.Raise gErrhandler.LastErrNo, "CopyModelDatail", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE

   Call Refresh_Tab_Control(Me)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetHMode(pMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Dim i As Long

   Select Case pMode
      Case Enum_ScrMode.Initial
         
         'txtModelCode.Text = "" 'text change แล้ว mode = init
         txtModelName.Text = ""
         txtModelCycle.Text = ""
         txtFuel.Text = ""
         chkStatus.value = 0
         txtNote.Text = ""
         cboModelType.listindex = -1
         
         txtCreateDate.Text = ""
         txtCreater.Text = ""
         txtUpdateDate.Text = ""
         txtUpdater.Text = ""
         
         cmdHAdd.enabled = cBoolTag(cmdHAdd.tag)
         cmdHEdit.enabled = cBoolTag(cmdHEdit.tag)
         
         cmdHAdd.Visible = True
         cmdHSearch.Visible = True
 
         txtModelCycle.Locked = True
         txtModelName.Locked = True
         txtFuel.Locked = True
         txtNote.Locked = True
         
         cboModelType.enabled = False
         chkStatus.enabled = False
         cmdModelID.enabled = cBoolTag(cmdModelID.tag)
      
         cmdHEdit.Visible = False
         cmdHDelete.Visible = False
         cmdHPrint.Visible = False
         cmdSp1.Visible = False
         fraBB.enabled = False
        
         cmdHSave.Visible = False
         cmdHCancel.Visible = False
         If Not cmdCancel.Visible Then
            cmdExit.Visible = True
         End If
      
      Case Enum_ScrMode.Ready
      
         cmdHAdd.enabled = cBoolTag(cmdHAdd.tag)
         cmdHEdit.enabled = cBoolTag(cmdHEdit.tag)
         
         cmdHAdd.Visible = True
         cmdHSearch.Visible = True
  
         txtModelCycle.Locked = True
         txtModelName.Locked = True
         txtFuel.Locked = True
         txtNote.Locked = True
         
         cboModelType.enabled = False
         chkStatus.enabled = False
         cmdModelID.enabled = cBoolTag(cmdModelID.tag)
         If mCanEditModelType Then
            cmdSp1.enabled = cBoolTag(cmdSp1.tag)
            cmdHDelete.enabled = cBoolTag(cmdHDelete.tag) 'Dont delete if there are details (Add Coun)
         Else
            cmdSp1.enabled = False
            cmdHDelete.enabled = False 'Dont delete if there are details (Add Coun)
         End If
         
         If mMode = Initial Then
            cboDetailID.Clear
            For i = 1 To 9
               cboDetailID.AddItem (CStr(cboModelType.listindex + 1) & CStr(i))
            Next i
            If cboDetailID.ListCount > 0 Then
               cboDetailID.listindex = 0
            End If
            
            If Not RefreshModelDetail Then
               GoTo BEFORE_EXIT
            End If
            
         End If
         
         cmdHEdit.Visible = True
         cmdHDelete.Visible = True
         cmdHPrint.Visible = True
         cmdSp1.Visible = True
         fraBB.enabled = True
         
         cmdHSave.Visible = False
         cmdHCancel.Visible = False
         If Not cmdCancel.Visible Then
            cmdExit.Visible = True
         End If
      
      Case Enum_ScrMode.Add
      
         txtModelCode.Text = ""
         txtModelName.Text = ""
         txtModelCycle.Text = ""
         txtFuel.Text = ""
         If cboModelType.ListCount > 0 Then
            cboModelType.listindex = 0
         End If
         chkStatus.value = 1
         txtNote.Text = ""
         
         txtCreateDate.Text = ""
         txtCreater.Text = ""
         txtUpdateDate.Text = ""
         txtUpdater.Text = ""
         
         txtModelCycle.Locked = False
         txtModelName.Locked = False
         txtFuel.Locked = False
         txtNote.Locked = False
         
         cboModelType.enabled = True
         chkStatus.enabled = True
         cmdModelID.enabled = False
         fraBB.enabled = False
         
         cmdHAdd.enabled = False
         cmdHAdd.Visible = True
         cmdHEdit.Visible = False
         cmdHDelete.Visible = False
         cmdHSearch.Visible = False
         cmdHPrint.Visible = False
         cmdSp1.Visible = False
         cmdHSave.Visible = True
         cmdHCancel.Visible = True
         
         cmdExit.Visible = False
      
         Me.enabled = True
         txtModelCode.SetFocus
      
      Case Enum_ScrMode.Edit
         
         'txtUpdateDate.Text = ""
         'txtUpdater.Text = ""
         
         txtModelCycle.Locked = False
         txtModelName.Locked = False
         txtFuel.Locked = False
         txtNote.Locked = False
         
         If mCanEditModelType Then
            cboModelType.enabled = True
         Else
            cboModelType.enabled = False
         End If
         chkStatus.enabled = True
         cmdModelID.enabled = False
         fraBB.enabled = False
         
         cmdHEdit.enabled = False
         cmdHAdd.Visible = False
         cmdHEdit.Visible = True
         cmdHDelete.Visible = False
         cmdHSearch.Visible = False
         cmdHPrint.Visible = False
         cmdSp1.Visible = False
         cmdHSave.Visible = True
         cmdHCancel.Visible = True
         
         cmdExit.Visible = False
         
         Me.enabled = True
         txtModelCode.SetFocus
      
   End Select
   
   txtModelCycle.TabStop = Not txtModelCycle.Locked
   txtModelName.TabStop = Not txtModelName.Locked
   txtFuel.TabStop = Not txtFuel.Locked
   txtNote.TabStop = Not txtNote.Locked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetHMode")
   err.Raise gErrhandler.LastErrNo, "SetHMode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdHAdd_Click()
On Error GoTo ErrHandle

   mHMode = Add
   mMode = Initial
   mPMode = Initial
   Call SetHMode(mHMode)
   Call SetLocalMode
   Call SetModeP
   mCArray1.Clear
   mCGridEx1.Rebind
   mCArray2.Clear
   mCGridEx2.Rebind
   mCArray3.Clear
   mCGridEx3.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdHAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdHCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mHMode = Edit Then
      txtModelCode.Text = mLastModelCode
      If Not RefreshModel Then
         GoTo BEFORE_EXIT
      End If

      Me.enabled = True
      If cboDetailID.enabled And cboDetailID.Visible Then
         cboDetailID.SetFocus
      End If
      
   ElseIf mHMode = Add Then
      
      txtModelCode.Text = ""
      Me.enabled = True
      If txtModelCode.enabled Then
         txtModelCode.SetFocus
      End If
      
      mHMode = Initial
      mMode = Initial
      Call SetHMode(mHMode)
      
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdHCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdHEdit_Click()
On Error GoTo ErrHandle

   mHMode = Edit
   Call SetHMode(mHMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdHEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdHSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateHData Then
      GoTo BEFORE_EXIT
   End If

   If mHMode = Add Then
      If Not InsertModel Then
         GoTo BEFORE_EXIT
      End If
   ElseIf mHMode = Edit Then
      If Not UpdateModel Then
         GoTo BEFORE_EXIT
      End If
   End If

   If Not RefreshModel Then
      GoTo BEFORE_EXIT
   End If
   
   Me.enabled = True
   If cboDetailID.enabled And cboDetailID.Visible Then
      cboDetailID.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdHSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdateModel() As Boolean
On Error GoTo ErrHandle
   
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String

   UpdateModel = False

   strServiceName = "E3_UpdModel"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MODEL_ID", mModelID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SP_ID", CStr(cboModelType.listindex + 1)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MODEL_CODE", Trim$(txtModelCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MODEL_NAME", Trim$(txtModelName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "LUBRICATE_CYCLE", Trim$(txtModelCycle.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FULE_CONSUMTION", Format$(txtFuel.Text, "0.0000")) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtNote.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If chkStatus = 1 Then
      strStatus = "Y"
   Else
      strStatus = "N"
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateModel = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateModel")
   err.Raise gErrhandler.LastErrNo, "UpdateModel", gErrhandler.LastErrMsg
End Function

Private Function InsertModel() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String

   InsertModel = False
   
   strServiceName = "E3_InsModel"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MODEL_CODE", Trim$(txtModelCode.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SP_ID", CStr(cboModelType.listindex + 1)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MODEL_NAME", Trim$(txtModelName.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "LUBRICATE_CYCLE", Trim$(txtModelCycle.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "FULE_CONSUMTION", Format$(txtFuel.Text, "0.0000")) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtNote.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If chkStatus = 1 Then
      strStatus = "Y"
   Else
      strStatus = "N"
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   InsertModel = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertModel")
   err.Raise gErrhandler.LastErrNo, "InsertModel", gErrhandler.LastErrMsg
End Function

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   Select Case mMode
   
      Case Initial
         Call mCGridEx1.Prompt_Clear
         Call mCGridEx1.Rebind
         grdData1.ColumnAutoResize = True
         
         Call mCGridEx2.Prompt_Clear
         Call mCGridEx2.Rebind
         grdData2.ColumnAutoResize = True
         
         fraPPEdit.enabled = False
         
         cmdEdit.Visible = True
         cmdEdit.enabled = False
         cmdDelete.Visible = True
         cmdDelete.enabled = False
         cmdSave.Visible = False
         cmdSave.enabled = True
         cmdCancel.Visible = False
         cmdCancel.enabled = True
         cboDetailID.enabled = True

         If Not cmdHCancel.Visible Then
            cmdExit.Visible = True
         End If
         fraHH.enabled = True

         cboDetailID.Clear
         Call Clear1
         Call Clear2
         Call Clear3
         
      Case Ready
      
         Call mCGridEx1.Prompt_Clear
         Call mCGridEx1.Rebind
         grdData1.ColumnAutoResize = True

         Call mCGridEx2.Prompt_Clear
         Call mCGridEx2.Rebind
         grdData2.ColumnAutoResize = True
         
         fraPPEdit.enabled = False
         
         cmdEdit.Visible = True
         cmdEdit.enabled = cBoolTag(cmdHEdit.tag)
         cmdDelete.Visible = True
         cmdDelete.enabled = cBoolTag(cmdHEdit.tag)
         cmdSave.Visible = False
         cmdSave.enabled = True
         cmdCancel.Visible = False
         cmdCancel.enabled = True
         cboDetailID.enabled = True
         If Not cmdHCancel.Visible Then
            cmdExit.Visible = True
         End If
         fraHH.enabled = True
      
         If grdData3.ItemCount > 0 Then
            mPMode = Ready
         Else
            mPMode = Initial
         End If
         Call SetModeP
         
      Case Edit
         Call mCGridEx1.Prompt_Clear
         Call mCGridEx1.Prompt_Add(CONST_E_SERVICE_DESC + 1)
         Call mCGridEx1.Rebind
         grdData1.ColumnAutoResize = True
         Call mCGridEx2.Prompt_Clear
         Call mCGridEx2.Prompt_Add(CONST_T_SERVICE_DESC + 1)
         Call mCGridEx2.Rebind
         grdData2.ColumnAutoResize = True
         Call MoveRowSelect
         fraPPEdit.enabled = True
         
         'cmdEdit.Enabled = cBoolTag(cmdHEdit.Tag)
         'cmdDelete.Enabled = cBoolTag(cmdHEdit.Tag)
         
         cmdEdit.Visible = True
         cmdEdit.enabled = False
         cmdDelete.Visible = False
         cmdDelete.enabled = cBoolTag(cmdHEdit.tag)
         cmdSave.Visible = True
         cmdSave.enabled = True
         cmdCancel.Visible = True
         cmdCancel.enabled = True
         cboDetailID.enabled = False
         
         cmdExit.Visible = False
         fraHH.enabled = False
         
         If grdData3.ItemCount > 0 Then
            mPMode = Ready
         Else
            mPMode = Initial
         End If
         Call SetModeP
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetModeP()
On Error GoTo ErrHandle

   Dim blnfraPPEdit_Enabled As Boolean
   Me.enabled = True
   blnfraPPEdit_Enabled = fraPPEdit.enabled

   If mPMode = Add Then
      cmdPartsCode.enabled = True
      cmdPartsCode.Visible = True
      optT.enabled = True
      optE.enabled = True
      
      cmdAddParts.enabled = False
      cmdAddParts.Visible = True
      cmdEditParts.enabled = False
      cmdEditParts.Visible = False
      cmdDeleteParts.enabled = False
      cmdDeleteParts.Visible = False
      cmdOKParts.Visible = True
      cmdCancelParts.Visible = True
      
      'cmdSave.Enabled = False
      'cmdCancel.Enabled = False
      
      grdData3.enabled = False

      txtAmount.Locked = False
      
      Me.enabled = True
      cmdPartsCode.SetFocus
      
      txtPartsCode.Text = ""
      txtPartsName.Text = ""
      txtAmount.Text = ""
      optE.value = False
      optT.value = False
      
   ElseIf mPMode = Edit Then
      cmdPartsCode.enabled = True
      cmdPartsCode.Visible = True
      optT.enabled = True
      optE.enabled = True
   
      cmdAddParts.enabled = False
      cmdAddParts.Visible = False
      cmdEditParts.enabled = False
      cmdEditParts.Visible = True
      cmdDeleteParts.enabled = False
      cmdDeleteParts.Visible = False
      cmdOKParts.Visible = True
      cmdCancelParts.Visible = True
      
      'cmdSave.Enabled = False
      'cmdCancel.Enabled = False

      txtAmount.Locked = False
      
   ElseIf mPMode = Initial Then
      cmdPartsCode.enabled = False
      cmdPartsCode.Visible = True
      optT.enabled = False
      optE.enabled = False
   
      cmdAddParts.enabled = (True And blnfraPPEdit_Enabled)
      cmdAddParts.Visible = True
      cmdEditParts.enabled = False
      cmdEditParts.Visible = False
      cmdDeleteParts.enabled = False
      cmdDeleteParts.Visible = False
      cmdOKParts.Visible = False
      cmdCancelParts.Visible = False
      grdData3.enabled = False
      
      'cmdSave.Enabled = True
      'cmdCancel.Enabled = True

      txtAmount.Locked = True
      
      txtPartsCode.Text = ""
      txtPartsName.Text = ""
      txtAmount.Text = ""
      optE.value = False
      optT.value = False
      
   ElseIf mPMode = Ready Then
      cmdPartsCode.enabled = (True And blnfraPPEdit_Enabled)
      cmdPartsCode.Visible = True
      optT.enabled = (True And blnfraPPEdit_Enabled)
      optE.enabled = (True And blnfraPPEdit_Enabled)
   
      cmdAddParts.enabled = (True And blnfraPPEdit_Enabled)
      cmdAddParts.Visible = True
      cmdEditParts.enabled = (True And blnfraPPEdit_Enabled)
      cmdEditParts.Visible = True
      cmdDeleteParts.enabled = (True And blnfraPPEdit_Enabled)
      cmdDeleteParts.Visible = True
      cmdOKParts.Visible = False
      cmdCancelParts.Visible = False
      grdData3.enabled = True
      
      'cmdSave.Enabled = (True And blnfraPPEdit_Enabled)
      'cmdCancel.Enabled = True
      
      txtAmount.Locked = False
      
   End If
   
   txtAmount.TabStop = Not txtAmount.Locked

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeP")
   err.Raise gErrhandler.LastErrNo, "SetModeP", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'If Len(txtModelName.Text) > 0 Then
   If Not RefreshModelDetail Then
      GoTo BEFORE_EXIT
   End If
   
   Call MoveRowSelect

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   mMode = Edit
   'Call SetMode(Me, mMode)
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   If cmdSave.Visible Or cmdHSave.Visible Then
      'msgbox ""
      GoTo BEFORE_EXIT
   End If
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mMode = Edit Then
   
      If Not ValidateData_E Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateData_T Then
         GoTo BEFORE_EXIT
      End If

      If Not UpdateModelDetail Then
         GoTo BEFORE_EXIT
      End If
      
      If Not RefreshModelDetail Then
         GoTo BEFORE_EXIT
      End If
      
      Call MoveRowSelect
      
   End If
   
   Me.enabled = True
   If cboDetailID.enabled And fraBB.enabled Then
      cboDetailID.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdateModelDetail() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String

   UpdateModelDetail = False

   strServiceName = "E3_UpdModelDetail"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "MODEL_ID", mModelID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_CODE", cboDetailID.List(cboDetailID.listindex)) Then
      GoTo BEFORE_EXIT
   End If
   
   mRowUpdateSum = 0
   
   If Not AddVar_E(lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not AddVar_T(lngSin) Then
      GoTo BEFORE_EXIT
   End If
   If Not AddVar_P(lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not mClearGrid Then
      If mRowUpdateSum <= 0 Then
         MsgBox GetMsg(Missing_Data, "ในตาราง"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If
   mClearGrid = False
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateModelDetail = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateModelDetail")
   err.Raise gErrhandler.LastErrNo, "UpdateModelDetail", gErrhandler.LastErrMsg
End Function

Private Function AddVar_E(pSin As Long) As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim strData As String
   Dim lngRow As Long
   
   AddVar_E = False

   For i = 1 To grdData1.ItemCount
      strData = Trim$(mCArray1.Data(grdData1.RowIndex(i), CONST_E_SERVICE_DESC))
      If Len(strData) > 0 Then
         If Not SASDAddVar_Array(gSASc, pSin, "E_SERVICE_DESC ", strData, lngRow) Then
            GoTo BEFORE_EXIT
         End If
         lngRow = lngRow + 1
      End If
   Next i
   If Not SASDAddVar(gSASc, pSin, "E_COUNT", lngRow) Then
      GoTo BEFORE_EXIT
   End If
   mRowUpdateSum = mRowUpdateSum + lngRow
   
   AddVar_E = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_E")
   err.Raise gErrhandler.LastErrNo, "AddVar_E", gErrhandler.LastErrMsg
End Function

Private Function AddVar_T(pSin As Long) As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim strData As String
   Dim lngRow As Long
   
   AddVar_T = False
   
   For i = 1 To grdData2.ItemCount
      strData = Trim$(mCArray2.Data(grdData2.RowIndex(i), CONST_T_SERVICE_DESC))
      If Len(strData) > 0 Then
         If Not SASDAddVar_Array(gSASc, pSin, "T_SERVICE_DESC ", strData, lngRow) Then
            GoTo BEFORE_EXIT
         End If
         lngRow = lngRow + 1
      End If
   Next i
   If Not SASDAddVar(gSASc, pSin, "T_COUNT", lngRow) Then
      GoTo BEFORE_EXIT
   End If
   mRowUpdateSum = mRowUpdateSum + lngRow
   
   AddVar_T = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_T")
   err.Raise gErrhandler.LastErrNo, "AddVar_T", gErrhandler.LastErrMsg
End Function

Private Function AddVar_P(pSin As Long) As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim strData As String

   AddVar_P = False
   
   lngRow = grdData3.ItemCount
   If Not SASDAddVar(gSASc, pSin, "P_COUNT", lngRow) Then
      GoTo BEFORE_EXIT
   End If
   For i = 1 To lngRow
      strData = mCArray3.Data(grdData3.RowIndex(i), CONST_PART_ID)
      If Not SASDAddVar_Array(gSASc, pSin, "PART_ID", strData, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      strData = mCArray3.Data(grdData3.RowIndex(i), CONST_DETAIL_TYPE)
      If Not SASDAddVar_Array(gSASc, pSin, "DETAIL_TYPE", strData, i - 1) Then
         GoTo BEFORE_EXIT
      End If
      strData = mCArray3.Data(grdData3.RowIndex(i), CONST_AMOUNT)
      If Not SASDAddVar_Array(gSASc, pSin, "AMOUNT", strData, i - 1) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   mRowUpdateSum = mRowUpdateSum + lngRow
   
   AddVar_P = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar_P")
   err.Raise gErrhandler.LastErrNo, "AddVar_P", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-C"
   Me.tag = mScreenNo
   cmdHAdd.tag = "ADD"
   cmdHEdit.tag = "EDIT"
   cmdHDelete.tag = "DELETE"
   cmdHSearch.tag = "SEARCH"
   cmdModelID.tag = "SEARCH"
   cmdHPrint.tag = "PRINT"
   cmdSp1.tag = "MODEL-COPY"
   
   Call InitForm_Style(Me)
   Call InitGrid1
   Call InitGrid2
   Call InitGrid3
   
   fra2.Top = fra1.Top
   fra2.Left = fra1.Left
   fra3.Top = fra1.Top
   fra3.Left = fra1.Left
'   shpFra1.Top = 0
'   shpFra2.Top = 0
'   shpFra3.Top = 0
   
   SmartTab1.AddMenu ("รายการตรวจสอบส่วนเครื่องจักรกล")
   SmartTab1.AddMenu ("รายการตรวจสอบอุปกรณ์ติดรถ")
   SmartTab1.AddMenu ("รายการอะไหล่")
   SmartTab1.ShowMenu
   SmartTab1.Selected(0) = True
   
   cboModelType.Clear
   cboModelType.AddItem SP_DESC1
   cboModelType.AddItem SP_DESC2
   cboModelType.AddItem SP_DESC3
  
   mPMode = Initial
   Call SetModeP
  
   mMode = Initial
   'Call SetMode(Me, mMode)
   Call SetLocalMode
   
   mHMode = Initial
   Call SetHMode(mHMode)
   
   mLoad = True
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid1()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx1 = New CGridEX
   Set mCArray1 = New CgrdArray

   Call Grid_Init_Default(grdData1, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "รายการที่ตรวจสอบ/ปรับเปลี่ยน ส่วนเครื่องจักรกล", 18, jgexAlignLeft)
   
   m_TotalWidth = 19

   Call CrateGrid(grdData1, m_GXColumns, m_TotalWidth)
   Call mCArray1.init(CONST_COL_COUNT_E)
   Call mCGridEx1.InitObject(grdData1, mCArray1, , False)
   
   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = False
   grdData1.ColumnAutoResize = True
   grdData1.AllowAddNew = True
   grdData1.Columns(CONST_E_SERVICE_DESC + 1).MaxLength = CONST_DESC_MAX_LENGTH
   
   Call mCGridEx1.Prompt_Add(CONST_E_SERVICE_DESC + 1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid1")
   err.Raise gErrhandler.LastErrNo, "InitGrid1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx2 = New CGridEX
   Set mCArray2 = New CgrdArray

   Call Grid_Init_Default(grdData2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "รายการที่ตรวจสอบ/ปรับเปลี่ยน ส่วนอุปกรณ์ติดรถ", 18, jgexAlignLeft)
   
   m_TotalWidth = 19

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)
   Call mCArray2.init(CONST_COL_COUNT_T)
   Call mCGridEx2.InitObject(grdData2, mCArray2, , False)
   
   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = False
   grdData2.ColumnAutoResize = True
   grdData2.AllowAddNew = True
   grdData2.Columns(CONST_T_SERVICE_DESC + 1).MaxLength = CONST_DESC_MAX_LENGTH
   
   Call mCGridEx2.Prompt_Add(CONST_T_SERVICE_DESC + 1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   err.Raise gErrhandler.LastErrNo, "InitGrid2", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid3()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx3 = New CGridEX
   Set mCArray3 = New CgrdArray

   Call Grid_Init_Default(grdData3, False, True, True)
'ลำดับที่, ประเภท, รหัสยี่ห้อ, หมายเลขอะไหล่, ชื่อ, หน่วยนับ, จำนวน, รหัสประเภท
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขอะไหล่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภท", 2, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DETAIL_TYPE", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignLeft, , , False)

   m_TotalWidth = 18

   Call CrateGrid(grdData3, m_GXColumns, m_TotalWidth)
   Call mCArray3.init(CONST_COL_COUNT_P)
   Call mCGridEx3.InitObject(grdData3, mCArray3, , False)

   mCGridEx3.AutoSortColumn = False
   mCGridEx3.NotColumnResize = False
   grdData3.ColumnAutoResize = True
   grdData3.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid3")
   err.Raise gErrhandler.LastErrNo, "InitGrid3", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Call SmartTab1.UsrTabTerminate_EX
   Set mLock = Nothing
   Set frmEMSS311 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData1_AfterUpdate()
On Error GoTo ErrHandle
   
   mCArray1.Data(grdData1.RowIndex(grdData1.row), CONST_E_NO) = grdData1.row
   Call mCGridEx1.RefreshRowIndex(grdData1.row)
   'grdData1.ColumnAutoResize = True

'On Error Resume Next
   'Call mCGridEx1.PromptForEdit(grdData1.RowIndex(grdData1.Row + 1), CONST_E_SERVICE_DESC + 1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_AfterUpdate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData1_Validate(Cancel As Boolean)
On Error GoTo ErrHandle

   grdData1.Update

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_Validate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData2_AfterUpdate()
On Error GoTo ErrHandle

   mCArray2.Data(grdData2.RowIndex(grdData2.row), CONST_T_NO) = grdData2.row
   Call mCGridEx2.RefreshRowIndex(grdData2.row)
   'grdData2.ColumnAutoResize = True

'On Error Resume Next
   'Call mCGridEx2.PromptForEdit(grdData2.RowIndex(grdData2.Row + 1), CONST_T_SERVICE_DESC + 1)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_AfterUpdate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData2_Validate(Cancel As Boolean)
On Error GoTo ErrHandle

   grdData2.Update

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_Validate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData3_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call FillData3

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData3_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData3()
On Error GoTo ErrHandle

   If grdData3.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   mPartID = mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_PART_ID)
   txtPartsCode.Text = mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_PART_CODE)
   txtPartsName.Text = mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_PART_NAME)
   txtAmount.Text = mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_AMOUNT)
   If mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_DETAIL_TYPE) = DETAIL_TYPE_EQUIPMENT_FLAG Then
      optE.value = True
   ElseIf mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_DETAIL_TYPE) = DETAIL_TYPE_TOOL_FLAG Then
      optT.value = True
   End If
   
   mPartCode = mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_PART_CODE)
   mMakeCode = mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_MAKE_CODE)
   mPartName = mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_PART_NAME)
   mPartTypeCode = mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_PART_TYPE_CODE)
   mUnitShortName = mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_UNIT_SHORT_NAME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData3")
   err.Raise gErrhandler.LastErrNo, "FillData3", gErrhandler.LastErrMsg
End Sub

Private Sub grdData3_Validate(Cancel As Boolean)
On Error GoTo ErrHandle

   grdData3.Update

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData3_Validate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SmartTab1_Click(index As Integer)
On Error GoTo ErrHandle

   If index = 0 Then
       fra1.Visible = True
       fra2.Visible = False
       fra3.Visible = False
   ElseIf index = 1 Then
       fra1.Visible = False
       fra2.Visible = True
       fra3.Visible = False
   ElseIf index = 2 Then
       fra1.Visible = False
       fra2.Visible = False
       fra3.Visible = True
   End If

   'If Not RefreshModelDetail Then
   '   GoTo BEFORE_EXIT
   'End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SmartTab1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function RefreshModelDetail() As Boolean
On Error GoTo ErrHandle
   
   RefreshModelDetail = False
   
   If Not GetModelDetail Then
      GoTo BEFORE_EXIT
   End If
   
   mMode = Ready
   'Call SetMode(Me, mMode)
   Call SetLocalMode
   Call SetHMode(mHMode)
   
   RefreshModelDetail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshModelDetail")
   err.Raise gErrhandler.LastErrNo, "RefreshModelDetail", gErrhandler.LastErrMsg
End Function

Private Sub txtAmount_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtAmount)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAmount_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFuel_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtFuel)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFuel_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFuel_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   
   KeyAscii = FloatKey(KeyAscii, txtFuel.Text)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFuel_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModelCode_Change()
On Error GoTo ErrHandle

   If mHMode = Ready Then
      mHMode = Initial
      Call SetHMode(mHMode)
      mMode = Initial
      Call SetLocalMode
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModelCode_Change")
   err.Raise gErrhandler.LastErrNo, "txtModelCode_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtModelCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If mHMode <> Initial And mHMode <> Ready Then
      GoTo BEFORE_EXIT
   End If
      
   txtModelCode.Text = Trim$(txtModelCode.Text)
   If Len(txtModelCode.Text) = 0 Then
      GoTo BEFORE_EXIT
   End If
      
   If Not CheckKeyPress_Permission(cmdModelID.tag, KeyAscii) Then
      GoTo BEFORE_EXIT
   End If
         
   If Not RefreshModel Then
      GoTo BEFORE_EXIT
   End If
   Me.enabled = True
   If txtModelCode.enabled Then
      Call SetHighLightTextBox(txtModelCode)
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtModelCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function RefreshModel() As Boolean
On Error GoTo ErrHandle

   RefreshModel = False

   txtModelCode.Text = Trim$(txtModelCode.Text)
   If Len(txtModelCode.Text) > 0 Then
      'mModelID = txtModelCode.Text
      If Not GetModel Then
         GoTo BEFORE_EXIT
      End If
      mHMode = Ready
   Else
      mHMode = Initial
   End If
   mMode = Initial
   Call SetHMode(mHMode)
      
   RefreshModel = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshModel")
   err.Raise gErrhandler.LastErrNo, "RefreshModel", gErrhandler.LastErrMsg
End Function

Private Sub txtModelCycle_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtModelCycle)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModelCycle_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModelCode_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtModelCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModelCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetModel() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim lngModelType As Long

   GetModel = False
   
   strServiceName = "E3_GetModel"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

'   If Not SASDAddVar(gSASc, lngSin, "MODEL_ID", mModelID) Then
'      GoTo BEFORE_EXIT
'   End If

   If Not SASDAddVar(gSASc, lngSin, "MODEL_CODE", Trim$(txtModelCode.Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "รูปแบบบริการ") Then
      GoTo BEFORE_EXIT
   End If

   mModelID = gSASc.SASDGetValue(lngSout, "MODEL_ID")
   mLastModelCode = txtModelCode.Text
   txtModelName.Text = gSASc.SASDGetValue(lngSout, "MODEL_NAME")
   txtModelCycle.Text = gSASc.SASDGetValue(lngSout, "LUBRICATE_CYCLE")
   txtFuel.Text = Format$(gSASc.SASDGetValue(lngSout, "FULE_CONSUMTION"), "0.0000")
   txtNote.Text = gSASc.SASDGetValue(lngSout, "REMARK")
   strStatus = gSASc.SASDGetValue(lngSout, "STATUS")
   
   lngModelType = val(gSASc.SASDGetValue(lngSout, "SP_ID"))
   If cboModelType.ListCount > lngModelType - 1 Then
      cboModelType.listindex = lngModelType - 1
   End If
   
   If strStatus = "Y" Then
      chkStatus.value = 1
   ElseIf strStatus = "N" Then
      chkStatus.value = 0
   End If
   txtCreater.Text = gSASc.SASDGetValue(lngSout, "CREATE_USER")
   txtCreateDate.Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "CREATE_DATETIME"))
   txtUpdater.Text = gSASc.SASDGetValue(lngSout, "UPDATE_USER")
   txtUpdateDate.Text = UserDateToThai(gSASc.SASDGetValue(lngSout, "UPDATE_DATETIME"))

   GetModel = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetModel")
   err.Raise gErrhandler.LastErrNo, "GetModel", gErrhandler.LastErrMsg
End Function

Private Function GetModelDetail() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim lngModelType As Long
   Dim pData1() As String 'E
   Dim pData2() As String 'T
   Dim pData3() As String 'P
   Dim lngE_Count As Long
   Dim lngT_Count As Long
   Dim lngP_Count As Long
   Dim lngDetailCount As Long

   GetModelDetail = False
   
   strServiceName = "E3_GetModelDetail"

   mCArray1.Clear
   mCArray2.Clear
   mCArray3.Clear
   mCGridEx1.DataClear
   mCGridEx2.DataClear
   mCGridEx3.DataClear

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "MODEL_ID", mModelID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_CODE", cboDetailID.List(cboDetailID.listindex)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, , , False) Then
      GoTo BEFORE_EXIT
   End If

   ReDim pData1(CONST_COL_COUNT_E - 1) As String
   ReDim pData2(CONST_COL_COUNT_T - 1) As String
   ReDim pData3(CONST_COL_COUNT_P - 1) As String

   lngE_Count = val(gSASc.SASDGetValue(lngSout, "E_COUNT"))
   lngT_Count = val(gSASc.SASDGetValue(lngSout, "T_COUNT"))
   lngP_Count = val(gSASc.SASDGetValue(lngSout, "P_COUNT"))
   lngDetailCount = val(gSASc.SASDGetValue(lngSout, "DETAIL_COUNT"))
   
'   If lngE_Count + lngT_Count + lngP_Count > 0 Then
'      mCanEditModelType = False
'   Else
'      mCanEditModelType = True
'   End If
   
   If lngDetailCount > 0 Then
      mCanEditModelType = False
   Else
      mCanEditModelType = True
   End If

   For i = 1 To lngE_Count
   
      lngRow = i - 1
      pData1(CONST_E_NO) = CStr(i)
      pData1(CONST_E_SERVICE_DESC) = SASDGetValue_Array(gSASc, lngSout, "E_SERVICE_DESC", lngRow)
      
      If Not mCArray1.Add(pData1) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   For i = 1 To lngT_Count
   
      lngRow = i - 1
      pData2(CONST_T_NO) = CStr(i)
      pData2(CONST_T_SERVICE_DESC) = SASDGetValue_Array(gSASc, lngSout, "T_SERVICE_DESC", lngRow)
      
      If Not mCArray2.Add(pData2) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   For i = 1 To lngP_Count
   
      lngRow = i - 1
      pData3(CONST_PART_NO) = CStr(i)
      pData3(CONST_MAKE_CODE) = SASDGetValue_Array(gSASc, lngSout, "MAKE_CODE", lngRow)
      pData3(CONST_PART_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_CODE", lngRow)
      pData3(CONST_PART_NAME) = SASDGetValue_Array(gSASc, lngSout, "PART_NAME", lngRow)
      pData3(CONST_PART_TYPE_CODE) = SASDGetValue_Array(gSASc, lngSout, "PART_TYPE_CODE", lngRow)
      pData3(CONST_UNIT_SHORT_NAME) = SASDGetValue_Array(gSASc, lngSout, "UNIT_SHORTNAME", lngRow)
      pData3(CONST_UNIT_CODE) = SASDGetValue_Array(gSASc, lngSout, "UNIT_CODE", lngRow)
      pData3(CONST_DETAIL_TYPE) = SASDGetValue_Array(gSASc, lngSout, "DETAIL_TYPE", lngRow)
      If pData3(CONST_DETAIL_TYPE) = DETAIL_TYPE_EQUIPMENT_FLAG Then
         pData3(CONST_DETAIL_TYPE_SHOW) = DETAIL_TYPE_EQUIPMENT
      ElseIf pData3(CONST_DETAIL_TYPE) = DETAIL_TYPE_TOOL_FLAG Then
         pData3(CONST_DETAIL_TYPE_SHOW) = DETAIL_TYPE_TOOL
      End If
      
      pData3(CONST_AMOUNT) = SASDGetValue_Array(gSASc, lngSout, "AMOUNT", lngRow)
      
      pData3(CONST_PART_ID) = SASDGetValue_Array(gSASc, lngSout, "PART_ID", lngRow)
      
      If Not mCArray3.Add(pData3) Then
         GoTo BEFORE_EXIT
      End If
   
   Next i
   
   mCGridEx1.Rebind
   grdData1.ColumnAutoResize = True
   mCGridEx2.Rebind
   grdData2.ColumnAutoResize = True
   mCGridEx3.Rebind
   grdData3.ColumnAutoResize = True
   
   GetModelDetail = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetModelDetail")
   err.Raise gErrhandler.LastErrNo, "GetModelDetail", gErrhandler.LastErrMsg
End Function


Private Sub txtModelName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtModelName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModelName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtNote_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtNote)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtNote_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateHData() As Boolean
On Error GoTo ErrHandle

   ValidateHData = False
   
   If Len(Trim$(txtModelCode.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัส"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtModelCode.enabled Then
         txtModelCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtModelName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtModelName.enabled Then
         txtModelName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtModelCycle.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รอบบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtModelCycle.enabled Then
         txtModelCycle.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If val(txtModelCycle.Text) <= 0 Then
      MsgBox GetMsg(Invalid_Data, "รอบบริการ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtModelCycle.enabled Then
         txtModelCycle.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboModelType.listindex <> 1 Then
      If Len(Trim$(txtFuel.Text)) = 0 Then
         MsgBox GetMsg(Missing_Data, "ค่ามาตรฐานการใช้น้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtFuel.enabled Then
            txtFuel.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If val(txtFuel.Text) <= 0 Or val(txtFuel.Text) > 999 Then
         MsgBox GetMsg(Invalid_Data, "ค่ามาตรฐานการใช้น้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtFuel.enabled Then
            txtFuel.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   Else
      txtFuel.Text = "0"
   End If

   ValidateHData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateHData")
   err.Raise gErrhandler.LastErrNo, "ValidateHData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData_E() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim strData1 As String
   Dim strData2 As String
   Dim lngRowCount As Long
   
   ValidateData_E = False
   
   lngRowCount = grdData1.ItemCount
   For i = 1 To lngRowCount
      strData1 = mCArray1.Data(grdData1.RowIndex(i), CONST_E_SERVICE_DESC)
      If Len(strData1) > 0 Then
      
         For j = 1 To lngRowCount
            strData2 = mCArray1.Data(grdData1.RowIndex(j), CONST_E_SERVICE_DESC)
            If strData1 = strData2 And i <> j Then
               MsgBox GetMsg(Duplicate_Data, "รายการส่วนเครื่องจักรกล") & _
                  vbCrLf & " (ลำดับที่ " & CStr(i) & " กับ " & CStr(j) & ")", _
                  vbExclamation, MSG_TITLE_EXCLAMATION
               SmartTab1.Selected(0) = True
               grdData1.row = j
On Error Resume Next
               Me.enabled = True
               grdData1.SetFocus
On Error GoTo ErrHandle
               GoTo BEFORE_EXIT
            End If
         Next j
      
      Else
      
         'MsgBox GetMsg(Missing_Data, "รายการส่วนเครื่องจักรกล") & _
         'vbCrLf & " (ลำดับที่ " & CStr(i) & ")", vbExclamation, MSG_TITLE_EXCLAMATION
         'grdData1.Row = i
         'GoTo BEFORE_EXIT
      
      End If
   Next i
   
   ValidateData_E = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_E")
   err.Raise gErrhandler.LastErrNo, "ValidateData_E", gErrhandler.LastErrMsg
End Function

Private Function ValidateData_T() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim strData1 As String
   Dim strData2 As String
   Dim lngRowCount As Long

   ValidateData_T = False
   
   lngRowCount = grdData2.ItemCount
   For i = 1 To lngRowCount
      strData1 = mCArray2.Data(grdData2.RowIndex(i), CONST_T_SERVICE_DESC)
      If Len(strData1) > 0 Then
      
         For j = 1 To lngRowCount
            strData2 = mCArray2.Data(grdData2.RowIndex(j), CONST_T_SERVICE_DESC)
            If strData1 = strData2 And i <> j Then
               MsgBox GetMsg(Duplicate_Data, "รายการส่วนอุปกรณ์ติดรถ") & _
                  vbCrLf & " (ลำดับที่ " & CStr(i) & " กับ " & CStr(j) & ")", _
                  vbExclamation, MSG_TITLE_EXCLAMATION
               SmartTab1.Selected(1) = True
               grdData2.row = j
On Error Resume Next
               Me.enabled = True
               grdData2.SetFocus
On Error GoTo ErrHandle
               GoTo BEFORE_EXIT
            End If
         Next j
      
      Else
      
         'MsgBox GetMsg(Missing_Data, "รายการส่วนอุปกรณ์ติดรถ") & _
         'vbCrLf & "(ลำดับที่ " & CStr(i) & ")", vbExclamation, MSG_TITLE_EXCLAMATION
         'grdData2.Row = i
         'GoTo BEFORE_EXIT
      
      End If
   Next i

   ValidateData_T = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_T")
   err.Raise gErrhandler.LastErrNo, "ValidateData_T", gErrhandler.LastErrMsg
End Function

Private Function ValidateData_P() As Boolean
On Error GoTo ErrHandle

   Dim i As Long

   ValidateData_P = False
   
   If Len(Trim$(txtPartsCode.Text)) = 0 Or Len(mPartID) = 0 Or Len(txtPartsName.Text) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเลขอะไหล่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If cmdPartsCode.enabled Then
         cmdPartsCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtAmount.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "จำนวนที่ขอเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtAmount.enabled Then
         txtAmount.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If val(txtAmount.Text) <= 0 Then
      MsgBox GetMsg(Invalid_Data, "จำนวนที่ขอเบิก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtAmount.enabled Then
         txtAmount.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not optE.value And Not optT.value Then
      MsgBox GetMsg(Reguire_OptionButton, "สำหรับ เครื่องจักรกล หรือสำหรับอุปกรณ์ติดรถยนตร์"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If optE.enabled Then
         optE.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDupModelDetail_P Then
      GoTo BEFORE_EXIT
   End If
   
   ValidateData_P = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_P")
   err.Raise gErrhandler.LastErrNo, "ValidateData_P", gErrhandler.LastErrMsg
End Function

Private Sub RefreshGridNo3()
On Error GoTo ErrHandle

   Dim i As Long
   
   For i = 1 To mCArray3.ItemCount
      mCArray3.Data(grdData3.RowIndex(grdData3.row), CONST_PART_NO) = CStr(i)
   Next i
   
   mCGridEx3.Rebind
   grdData3.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RefreshGridNo3")
   err.Raise gErrhandler.LastErrNo, "RefreshGridNo3", gErrhandler.LastErrMsg
End Sub

Private Sub MoveRowSelect()
On Error GoTo ErrHandle

   Dim lngRow As Long

   lngRow = grdData1.RowIndex(grdData1.row)
   grdData1.row = grdData1.ItemCount
   grdData1.row = lngRow
   
   lngRow = grdData2.RowIndex(grdData2.row)
   grdData2.row = grdData2.ItemCount
   grdData2.row = lngRow
   
   lngRow = grdData3.RowIndex(grdData3.row)
   grdData3.row = grdData3.ItemCount
   grdData3.row = lngRow
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MoveRowSelect")
   err.Raise gErrhandler.LastErrNo, "MoveRowSelect", gErrhandler.LastErrMsg
End Sub
