VERSION 4.00
Begin VB.Form frmKonvDok 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Konverterar dokument..."
   ClientHeight    =   3132
   ClientLeft      =   876
   ClientTop       =   1524
   ClientWidth     =   4968
   ControlBox      =   0   'False
   Height          =   3552
   Left            =   828
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3132
   ScaleWidth      =   4968
   ShowInTaskbar   =   0   'False
   Top             =   1152
   Width           =   5064
   Begin VB.TextBox txtInfo 
      Height          =   1092
      Left            =   240
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   1200
      Width           =   4452
   End
   Begin VB.CommandButton Command1 
      Cancel          =   -1  'True
      Caption         =   "Avbryt"
      Default         =   -1  'True
      Height          =   372
      Left            =   1920
      TabIndex        =   1
      Top             =   2520
      Width           =   1092
   End
   Begin Threed.SSPanel sspProgress 
      Height          =   372
      Left            =   240
      TabIndex        =   0
      Top             =   600
      Width           =   4452
      _version        =   65536
      _extentx        =   7853
      _extenty        =   656
      _stockprops     =   15
      backcolor       =   12632256
      bevelouter      =   1
      floodtype       =   1
   End
   Begin VB.Label lblInfo 
      AutoSize        =   -1  'True
      Height          =   192
      Left            =   240
      TabIndex        =   3
      Top             =   240
      Width           =   4452
      WordWrap        =   -1  'True
   End
   Begin VB.OLE oleKonv 
      Height          =   2532
      Left            =   3480
      TabIndex        =   2
      Top             =   1320
      Visible         =   0   'False
      Width           =   3012
   End
End
Attribute VB_Name = "frmKonvDok"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
DefInt A-Z
Private Sub Command1_Click()

    KonvDokCancel = True

End Sub


Private Sub Form_Load()

    CenterForm Me

    KonvDokCancel = False

End Sub


Private Sub txtinfo_Change()

    txtinfo.SelStart = Len(txtinfo)

End Sub


