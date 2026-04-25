VERSION 4.00
Begin VB.Form frmInst 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Inställningar"
   ClientHeight    =   4572
   ClientLeft      =   864
   ClientTop       =   1500
   ClientWidth     =   5424
   ControlBox      =   0   'False
   Height          =   4992
   Left            =   816
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4572
   ScaleWidth      =   5424
   ShowInTaskbar   =   0   'False
   Top             =   1128
   Width           =   5520
   Begin VB.CommandButton cmdLösen 
      Caption         =   "Lösenord..."
      Height          =   372
      Left            =   240
      TabIndex        =   8
      Top             =   3960
      Width           =   1212
   End
   Begin VB.TextBox txtAnv 
      Height          =   288
      Left            =   1680
      TabIndex        =   7
      Top             =   3480
      Width           =   3492
   End
   Begin VB.CommandButton Command3 
      Cancel          =   -1  'True
      Caption         =   "Avbryt"
      Height          =   372
      Left            =   3960
      TabIndex        =   10
      Top             =   3960
      Width           =   1212
   End
   Begin VB.CommandButton Command2 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   372
      Left            =   2520
      TabIndex        =   9
      Top             =   3960
      Width           =   1212
   End
   Begin VB.TextBox txtNyKatalog 
      Height          =   288
      Left            =   1680
      TabIndex        =   4
      Top             =   2880
      Width           =   1572
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Skapa ny katalog"
      Height          =   372
      Left            =   3600
      TabIndex        =   5
      Top             =   2880
      Width           =   1572
   End
   Begin VB.DirListBox Dir1 
      Height          =   1536
      Left            =   1680
      TabIndex        =   3
      Top             =   1200
      Width           =   3492
   End
   Begin VB.DriveListBox Drive1 
      Height          =   288
      Left            =   1680
      TabIndex        =   2
      Top             =   720
      Width           =   3492
   End
   Begin VB.TextBox txtWWWKat 
      Height          =   288
      Left            =   1680
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   240
      Width           =   3492
   End
   Begin VB.Label Label2 
      Caption         =   "Användare:"
      Height          =   192
      Index           =   0
      Left            =   240
      TabIndex        =   6
      Top             =   3528
      Width           =   1332
   End
   Begin VB.Label Label2 
      Caption         =   "WWW-katalog:"
      Height          =   192
      Index           =   4
      Left            =   240
      TabIndex        =   0
      Top             =   288
      Width           =   1332
   End
End
Attribute VB_Name = "frmInst"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
DefInt A-Z

Dim sKod As String

Private Sub cmdLösen_Click()

    Dim sTmp As String

    sKod = GetIniStr("SiteWorks", "Kod", sProjFil)
    If SkapaKod("", sProjFil) <> sKod Then
        sTmp = HämtaLösen("Ange gammalt lösenord:")
        If SkapaKod(sTmp, sProjFil) <> sKod Then
            MsgBox "Felaktigt lösenord!"
            Exit Sub
        End If
    End If

    sKod = HämtaLösen("Ange nytt lösenord:")
    sTmp = HämtaLösen("Upprepa det nya lösenordet:")

    If sKod = sTmp Then
        sLösen = sKod
    Else
        MsgBox "Olika lösenord!"
    End If

End Sub


Private Sub Command1_Click()

    txtNyKatalog = Trim(txtNyKatalog)

    If txtNyKatalog <> "" Then
        On Error Resume Next
        MkDir txtNyKatalog
        If Err Then
            MsgBox "Kan ej skapa katalog '" & txtNyKatalog & "'", vbExclamation
        Else
            ChDir txtNyKatalog
            Dir1.Refresh
            Dir1.Path = CurDir
        End If
        On Error GoTo 0
    End If

End Sub

Private Sub Command2_Click()

    txtWWWKat = Trim(txtWWWKat)

    If txtWWWKat = "" Or Dir(txtWWWKat, vbDirectory) = "" Then
        MsgBox "Ogiltig katalog!", vbExclamation
        txtWWWKat.SetFocus
        Exit Sub
    End If
    
    If Right(txtWWWKat, 1) <> "\" Then
        txtWWWKat = txtWWWKat & "\"
    End If
    
    sWWWKatalog = txtWWWKat
    sAnvändarNamn = txtAnv
    Modifierad = True
    
    sLösen = sKod
    
    Unload Me

End Sub

Private Sub Command3_Click()

    Unload Me

End Sub

Private Sub Dir1_Change()

    ChDir Dir1.Path
    txtWWWKat = Dir1.Path
    If Right(txtWWWKat, 1) <> "\" Then
        txtWWWKat = txtWWWKat & "\"
    End If

End Sub


Private Sub Drive1_Change()

    Screen.MousePointer = vbHourglass
    On Error Resume Next
    Dir1.Path = Drive1.Drive
    If Err Then
        MsgBox "Kan inte nå enhet " & Drive1.Drive
        Drive1.Drive = Dir1.Path
    End If
    On Error GoTo 0
    Screen.MousePointer = vbDefault

End Sub

Private Sub Form_Load()

    If sProjFil = "" Then cmdLösen.Enabled = False

    txtAnv = sAnvändarNamn
    txtWWWKat = sWWWKatalog
    
    On Error Resume Next
    Dir1.Path = txtWWWKat
    If Err Then
        MsgBox "Felaktig katalog!", vbExclamation
    End If
    On Error GoTo 0
    
    TextBox_Select txtAnv
    TextBox_Select txtWWWKat

End Sub

Private Sub Form_Resize()

    CenterForm Me

End Sub

Private Sub txtNyKatalog_LostFocus()

    TextBox_Select txtNyKatalog

End Sub

Private Sub txtWWWKat_LostFocus()

    TextBox_Select txtWWWKat

End Sub


