VERSION 4.00
Begin VB.Form frmSidguide 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Sidguiden"
   ClientHeight    =   3972
   ClientLeft      =   2148
   ClientTop       =   1512
   ClientWidth     =   5796
   ControlBox      =   0   'False
   Height          =   4392
   Left            =   2100
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3972
   ScaleWidth      =   5796
   ShowInTaskbar   =   0   'False
   Top             =   1140
   Width           =   5892
   Begin VB.CommandButton cmdAvbryt 
      Cancel          =   -1  'True
      Caption         =   "Avbryt"
      Height          =   372
      Left            =   240
      TabIndex        =   17
      Top             =   3480
      Width           =   1212
   End
   Begin VB.CommandButton cmdFlytta 
      Caption         =   "< Bakåt"
      Enabled         =   0   'False
      Height          =   372
      Index           =   0
      Left            =   1920
      TabIndex        =   18
      Top             =   3480
      Width           =   1212
   End
   Begin VB.CommandButton cmdFlytta 
      Caption         =   "Nästa >"
      Default         =   -1  'True
      Height          =   372
      Index           =   1
      Left            =   3120
      TabIndex        =   19
      Top             =   3480
      Width           =   1212
   End
   Begin VB.CommandButton cmdAvsluta 
      Caption         =   "Avsluta"
      Height          =   372
      Left            =   4320
      TabIndex        =   20
      Top             =   3480
      Width           =   1212
   End
   Begin Threed.SSPanel sspBkgr 
      Height          =   2052
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   1200
      Visible         =   0   'False
      Width           =   5292
      _version        =   65536
      _extentx        =   9335
      _extenty        =   3620
      _stockprops     =   15
      backcolor       =   12632256
      bevelouter      =   0
      Begin VB.CommandButton cmdFilSök 
         Caption         =   "..."
         Height          =   288
         Left            =   4800
         TabIndex        =   22
         Top             =   1080
         Width           =   372
      End
      Begin VB.TextBox txtFilnamn 
         Height          =   288
         Left            =   1200
         TabIndex        =   3
         Top             =   1080
         Width           =   3492
      End
      Begin VB.TextBox txtTitel 
         Height          =   288
         Left            =   1200
         TabIndex        =   5
         Top             =   1560
         Width           =   3972
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Du börjar med att välja ett filnamn och titel för din sida."
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   9.6
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   4
         Left            =   120
         TabIndex        =   30
         Top             =   600
         Width           =   5232
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   $"SIDGUIDE.frx":0000
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   9.6
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Index           =   2
         Left            =   120
         TabIndex        =   1
         Top             =   0
         Width           =   5232
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label2 
         Caption         =   "Fil&namn:"
         Height          =   192
         Index           =   4
         Left            =   120
         TabIndex        =   2
         Top             =   1128
         Width           =   972
      End
      Begin VB.Label Label2 
         Caption         =   "&Titel:"
         Height          =   192
         Index           =   3
         Left            =   120
         TabIndex        =   4
         Top             =   1608
         Width           =   972
      End
   End
   Begin Threed.SSPanel sspBkgr 
      Height          =   2052
      Index           =   1
      Left            =   6120
      TabIndex        =   13
      Top             =   2640
      Visible         =   0   'False
      Width           =   5292
      _version        =   65536
      _extentx        =   9335
      _extenty        =   3620
      _stockprops     =   15
      backcolor       =   12632256
      bevelouter      =   0
      Begin VB.ListBox lstMallar 
         Height          =   1368
         Left            =   1200
         Sorted          =   -1  'True
         TabIndex        =   16
         Top             =   720
         Width           =   3972
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   $"SIDGUIDE.frx":0058
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   9.6
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Index           =   1
         Left            =   120
         TabIndex        =   14
         Top             =   0
         Width           =   5076
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label2 
         Caption         =   "&Mallar:"
         Height          =   192
         Index           =   2
         Left            =   120
         TabIndex        =   15
         Top             =   720
         Width           =   972
      End
   End
   Begin Threed.SSPanel sspBkgr 
      Height          =   2052
      Index           =   2
      Left            =   6120
      TabIndex        =   6
      Top             =   360
      Visible         =   0   'False
      Width           =   5292
      _version        =   65536
      _extentx        =   9335
      _extenty        =   3620
      _stockprops     =   15
      backcolor       =   12632256
      bevelouter      =   0
      Begin VB.Frame fraFältEgensk 
         Caption         =   "&Egenskaper"
         Height          =   972
         Left            =   120
         TabIndex        =   9
         Top             =   960
         Width           =   5052
         Begin VB.ComboBox cmbFältList 
            Height          =   288
            Left            =   1080
            Sorted          =   -1  'True
            Style           =   2  'Dropdown List
            TabIndex        =   31
            Top             =   240
            Width           =   3732
         End
         Begin VB.CommandButton cmdFältSökFil 
            Caption         =   "..."
            Height          =   288
            Left            =   4440
            TabIndex        =   12
            Top             =   360
            Width           =   372
         End
         Begin VB.TextBox txtFältFil 
            Height          =   288
            Left            =   1080
            TabIndex        =   11
            Top             =   360
            Width           =   3252
         End
         Begin VB.Label Label2 
            Caption         =   "Käll&fil:"
            Height          =   192
            Index           =   1
            Left            =   240
            TabIndex        =   10
            Top             =   408
            Width           =   732
         End
      End
      Begin VB.ComboBox cmbTextfält 
         Height          =   288
         Left            =   1200
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   480
         Width           =   3972
      End
      Begin VB.Label Label2 
         Caption         =   "Fältnamn:"
         Height          =   192
         Index           =   0
         Left            =   120
         TabIndex        =   7
         Top             =   528
         Width           =   972
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Nu ska du välja vad du ska lagra i mallens text-fält."
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   9.6
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   0
         Left            =   120
         TabIndex        =   21
         Top             =   0
         Width           =   5076
         WordWrap        =   -1  'True
      End
   End
   Begin Threed.SSPanel sspBkgr 
      Height          =   2052
      Index           =   3
      Left            =   6120
      TabIndex        =   23
      Top             =   4920
      Visible         =   0   'False
      Width           =   5292
      _version        =   65536
      _extentx        =   9335
      _extenty        =   3620
      _stockprops     =   15
      backcolor       =   12632256
      bevelouter      =   0
      Begin Threed.SSRibbon ssrMove 
         Height          =   300
         Index           =   3
         Left            =   1080
         TabIndex        =   29
         Top             =   1380
         Width           =   300
         _version        =   65536
         _extentx        =   529
         _extenty        =   529
         _stockprops     =   65
         backcolor       =   12632256
         roundedcorners  =   0   'False
         bevelwidth      =   1
         outline         =   0   'False
         pictureup       =   "SIDGUIDE.frx":00B2
         picturedisabled =   "SIDGUIDE.frx":01C4
      End
      Begin Threed.SSRibbon ssrMove 
         Height          =   300
         Index           =   2
         Left            =   360
         TabIndex        =   28
         Top             =   1380
         Width           =   300
         _version        =   65536
         _extentx        =   529
         _extenty        =   529
         _stockprops     =   65
         backcolor       =   12632256
         groupallowallup =   -1  'True
         roundedcorners  =   0   'False
         bevelwidth      =   1
         outline         =   0   'False
         pictureup       =   "SIDGUIDE.frx":02D6
         picturedisabled =   "SIDGUIDE.frx":03E8
      End
      Begin Threed.SSRibbon ssrMove 
         Height          =   300
         Index           =   1
         Left            =   720
         TabIndex        =   27
         Top             =   1680
         Width           =   300
         _version        =   65536
         _extentx        =   529
         _extenty        =   529
         _stockprops     =   65
         backcolor       =   12632256
         groupallowallup =   -1  'True
         roundedcorners  =   0   'False
         bevelwidth      =   1
         outline         =   0   'False
         pictureup       =   "SIDGUIDE.frx":04FA
         picturedisabled =   "SIDGUIDE.frx":060C
      End
      Begin Threed.SSRibbon ssrMove 
         Height          =   300
         Index           =   0
         Left            =   720
         TabIndex        =   26
         Top             =   1080
         Width           =   300
         _version        =   65536
         _extentx        =   529
         _extenty        =   529
         _stockprops     =   65
         backcolor       =   12632256
         groupallowallup =   -1  'True
         roundedcorners  =   0   'False
         bevelwidth      =   1
         outline         =   0   'False
         pictureup       =   "SIDGUIDE.frx":071E
         picturedisabled =   "SIDGUIDE.frx":0830
      End
      Begin MSOutl.Outline outSida 
         Height          =   2052
         Left            =   1920
         TabIndex        =   25
         Top             =   0
         Width           =   3252
         _version        =   65536
         _extentx        =   5736
         _extenty        =   3620
         _stockprops     =   77
         backcolor       =   16777215
         mouseicon       =   "SIDGUIDE.frx":0942
         style           =   4
         pictureplus     =   "SIDGUIDE.frx":095E
         pictureminus    =   "SIDGUIDE.frx":0AD0
         pictureleaf     =   "SIDGUIDE.frx":0C42
         pictureopen     =   "SIDGUIDE.frx":0DB4
         pictureclosed   =   "SIDGUIDE.frx":0F26
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Välj var på hemsidan du vill ha sidan. Flytta med pilarna."
         BeginProperty Font 
            name            =   "MS Sans Serif"
            charset         =   1
            weight          =   400
            size            =   9.6
            underline       =   0   'False
            italic          =   0   'False
            strikethrough   =   0   'False
         EndProperty
         Height          =   960
         Index           =   3
         Left            =   120
         TabIndex        =   24
         Top             =   0
         Width           =   1716
         WordWrap        =   -1  'True
      End
   End
   Begin MSComDlg.CommonDialog CDlg 
      Left            =   5160
      Top             =   0
      _version        =   65536
      _extentx        =   677
      _extenty        =   677
      _stockprops     =   0
      cancelerror     =   -1  'True
   End
   Begin VB.Image Image1 
      Height          =   984
      Left            =   240
      Picture         =   "SIDGUIDE.frx":1098
      Stretch         =   -1  'True
      Top             =   120
      Width           =   5292
   End
End
Attribute VB_Name = "frmSidguide"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
DefInt A-Z

Const STEG_MIN = 1
Const STEG_MAX = 4

Dim steg, SidaFlyttad
Dim DefaultControl(STEG_MAX - 1) As Control

Dim Mall() As typeMall, iMallar
Dim MenyMall() As typeMall, iMenyMallar
'Dim SGSida As typeWebSida
Dim wpNy As WebPage
Dim iSidIndex, iSidIndent, iSidGammaltIndex

Private Sub cmbFältList_Click()

    If wpNy.Field(cmbTextfält.ItemData(cmbTextfält.ListIndex)).FieldType = FIELD_MENU Then
        If cmbFältList.ListIndex >= 0 Then
            wpNy.Field(cmbTextfält.ItemData(cmbTextfält.ListIndex)).Value = MenyMall(cmbFältList.ItemData(cmbFältList.ListIndex)).sFil
        End If
'    Else
'        Beep
    End If

End Sub


Private Sub cmbTextfält_Click()

    With wpNy.Field(cmbTextfält.ItemData(cmbTextfält.ListIndex))
        txtFältFil.Visible = (.FieldType = FIELD_TEXT)
        cmdFältSökFil.Visible = (.FieldType = FIELD_TEXT)
        cmbFältList.Visible = (.FieldType = FIELD_MENU)
    
        fraFältEgensk.Enabled = True
        If .FieldType = FIELD_TEXT Then
            Label2(1) = "Källfil:"
            txtFältFil = .Value
            TextBox_Select txtFältFil
        ElseIf .FieldType = FIELD_MENU Then
            Label2(1) = "Menymall:"
            cmbFältList.ListIndex = -1
            Dim i
            For i = 0 To iMenyMallar - 1
                If .Value = MenyMall(i).sFil Then
                    cmbFältList.Text = MenyMall(i).sNamn
                End If
            Next
        Else
            Stop
            fraFältEgensk.Enabled = False
        End If
    End With
    
End Sub


Private Sub cmdAvbryt_Click()

    Unload Me
    
End Sub

Private Sub cmdAvsluta_Click()

    Dim i

    If Mall(lstMallar.ItemData(lstMallar.ListIndex)).iType - 1 <> outSida.Indent(iSidIndex) Then
        i = MsgBox("Din mall passar inte nivån din sida ligger på i hierakin.", vbExclamation Or vbOKCancel Or vbDefaultButton2)
        If i <> vbOK Then Exit Sub
    End If
    
    If txtFilnamn = "" Or txtTitel = "" Then
        Beep
        sspBkgr(steg - 1).Visible = False
        steg = 2
        cmdFlytta_Click 0
        If txtFilnamn <> "" Then
            txtTitel.SetFocus
        End If
        Exit Sub
    End If

    For i = 0 To wpNy.Fields - 1
        If wpNy.Field(i).FieldType = FIELD_MENU And wpNy.Field(i).Value = "" Then
            cmbTextfält.Text = wpNy.Field(i).Name & " (Meny)"
            Beep
            sspBkgr(steg - 1).Visible = False
            steg = 2
            cmdFlytta_Click 1
            cmbFältList.SetFocus
            Exit Sub
        End If
    Next

    '=============
    ' Flytta sida
    '=============
    If wpNy.SubPages = 0 And (SidaFlyttad Or (SidguideSida = -1)) Then
        If SidguideSida = -1 Then
            ReDim Preserve wpSida(iSidor) As WebPage
        Else
            ' ta bort sidan där den låg förut
            wpSida(SidguideSida).Parent.RemoveSubPage wpSida(SidguideSida).SubID
            iSidor = iSidor - 1
            For i = SidguideSida To iSidor - 1
                Set wpSida(i) = wpSida(i + 1)
            Next
        End If
        
        Dim j
        
        'If iSidIndex > SidguideSida Then iSidIndex = iSidIndex - 1
        
        ' flytta om följade sidor
        For i = iSidor To iSidIndex + 1 Step -1
            Set wpSida(i) = wpSida(i - 1)
        Next
        
        ' hitta förälder
        If iSidIndex > SidguideSida Then
            i = iSidIndex - 1
        Else
            i = iSidIndex - 1
        End If
        While outSida.Indent(i) >= iSidIndent
            If outSida.Indent(i) = iSidIndent Then j = j + 1
            i = i - 1
        Wend
        
        ' stoppa in sida
        Set wpSida(iSidIndex) = wpNy
        wpSida(iSidIndex).Tag = iSidIndex
        wpSida(i).AddSubPage wpSida(iSidIndex), j       'iSidIndex - 1 - i
        ' sidantalet har kanske ökat?
        iSidor = iSidor + 1
    End If
    ' få se nu hur det blev
    UppdateraProj
    'If iSidIndex >= frmProj.outProj.ListCount Then iSidIndex = frmProj.outProj.ListCount - 1
    frmProj.outProj.ListIndex = iSidIndex
    Modifierad = True
    ' fäääärrrdig
    Unload Me
    
End Sub

Private Sub cmdFilSök_Click()

    CDlg.Flags = cdlOFNHideReadOnly Or cdlOFNCreatePrompt
        
    ' ska vara ...\projekt\www\
    CDlg.InitDir = sWWWKatalog
    CDlg.DefaultExt = "htm"
    CDlg.Filename = txtFilnamn
    CDlg.Filter = "HTML (*.htm)|*.htm|Alla filer (*.*)|*.*"
'    CDlg.InitDir = App.Path
'    CDlg.DialogTitle = ""
    On Error Resume Next
    CDlg.ShowSave
    If Err = 0 Then
        txtFilnamn = LCase(CDlg.FileTitle)
    End If
    On Error GoTo 0

End Sub

Private Sub cmdFältSökFil_Click()

    CDlg.Flags = cdlOFNHideReadOnly Or cdlOFNNoReadOnlyReturn Or cdlOFNOverwritePrompt
    
    ' ska vara ...\projekt\www\
    CDlg.InitDir = ""
    CDlg.DefaultExt = ""
    CDlg.Filename = txtFältFil
    CDlg.Filter = "Godkända filer|*.doc;*.xls;*.htm;*.rtf|MS Word (*.doc)|*.doc|MS Excel (*.xls)|*.xls|HTML (*.htm)|*.htm|RTF (*.rtf)|*.rtf|Alla filer (*.*)|*.*"
 '   CDlg.DialogTitle = ""
    On Error Resume Next
    CDlg.ShowOpen
    If Err = 0 Then
        txtFältFil = LCase(CDlg.Filename)
    End If
    On Error GoTo 0
    
End Sub

Private Sub cmdFlytta_Click(Index As Integer)
    
    sspBkgr(steg - 1).Visible = False
    
    If Index Then
        steg = steg + 1
    Else
        steg = steg - 1
    End If
  
    FixaLite

    If DefaultControl(steg - 1).Enabled Then
        DefaultControl(steg - 1).SetFocus
    End If

End Sub

Private Sub Form_Load()
    
    SidaFlyttad = False
    
    CenterForm Me
    
    Dim i
    For i = 1 To STEG_MAX - 1
        sspBkgr(i).Move sspBkgr(0).Left, sspBkgr(0).Top
    Next
    
    cmbFältList.Top = txtFältFil.Top
    
    steg = 1
    
    If SidguideSida = -1 Then
        Set wpNy = New WebPage
        iSidIndex = frmProj.outProj.ListIndex + 1
        'iSidIndex = iSidor
        iSidIndent = 1
    Else
        'Set wpNy = New WebPage
        Set wpNy = wpSida(SidguideSida)
        iSidIndex = SidguideSida
        iSidGammaltIndex = frmProj.outProj.ListIndex
        If frmProj.outProj.ItemData(frmProj.outProj.ListIndex) = SidguideSida Then
            iSidIndent = frmProj.outProj.Indent(frmProj.outProj.ListIndex)
        Else
            ' här måste man köra igenom outProj men det ska inte behövas...
            Stop
        End If
        If wpSida(SidguideSida).SubPages > 0 Or SidguideSida = 0 Then
            Label1(3) = "Du kan inte flytta framsidan eller en sida med undersidor."
            outSida.Enabled = False
            sspBkgr(3).Enabled = False
            For i = 0 To 3
                ssrMove(i).Enabled = False
            Next
            Set DefaultControl(3) = cmdAvsluta
        End If
        txtFilnamn = wpSida(SidguideSida).Filename
        txtTitel = wpSida(SidguideSida).Title
        TextBox_Select txtFilnamn
        TextBox_Select txtTitel
    End If
    
    If DefaultControl(3) Is Nothing Then
        Set DefaultControl(3) = outSida
    End If
    
    
    If SidGuideSteg > 0 Then
        steg = SidGuideSteg
    End If
    
    If SidguideSida = 0 Then
        txtFilnamn.Enabled = False
        cmdFilSök.Enabled = False
        Set DefaultControl(0) = txtTitel
    Else
        Set DefaultControl(0) = txtFilnamn
    End If
    
    Set DefaultControl(1) = lstMallar
    Set DefaultControl(2) = cmbTextfält
    
    Dim sTemplate As String ', hFile, sLine As String
    If Dir(sMallKatalog, vbDirectory) <> "" Then
        sTemplate = Dir(sMallKatalog & "*.mal")
        Do Until sTemplate = ""
            ReDim Preserve Mall(iMallar) As typeMall
            
            With Mall(iMallar)
                .sFil = sTemplate
                .sNamn = GetIniStr("Mall", "Namn", sMallKatalog & .sFil)
                .iType = Val(GetIniStr("Mall", "Typ", sMallKatalog & .sFil))
                
                ' tillåt antingen framsidesmallar med sida 0
                ' ...eller...
                ' andra mallar med andra sidor
                If (iSidIndex = 0 And .iType = 1) Or (iSidIndex <> 0 And (.iType = 2 Or .iType = 3)) Then
                    lstMallar.AddItem .sNamn
                    lstMallar.ItemData(lstMallar.NewIndex) = iMallar
                
                    If SidguideSida <> -1 Then
                        If LCase(.sFil) = LCase(wpNy.Template) Then
                            lstMallar.ListIndex = lstMallar.NewIndex
                        End If
                    End If
                
                End If
            End With
            
            iMallar = iMallar + 1
            sTemplate = Dir
        Loop
    
        If Dir(sMallKatalog & "meny", vbDirectory) <> "" Then
            sTemplate = Dir(sMallKatalog & "meny\*.mal")
            Do Until sTemplate = ""
                ReDim Preserve MenyMall(iMenyMallar) As typeMall
                MenyMall(iMenyMallar).sFil = sTemplate
                MenyMall(iMenyMallar).sNamn = GetIniStr("Mall", "Namn", sMallKatalog & "meny\" & MenyMall(iMenyMallar).sFil)
                cmbFältList.AddItem MenyMall(iMenyMallar).sNamn
                cmbFältList.ItemData(cmbFältList.NewIndex) = iMenyMallar
                
                iMenyMallar = iMenyMallar + 1
                sTemplate = Dir
            Loop
            cmbFältList.Enabled = (iMenyMallar > 0)
        End If
    
    End If
    
    
    If iMallar <= 1 Then
        MsgBox "Inga mallar hittade!!!!!"
        cmdFlytta(1).Enabled = False
        cmdAvsluta.Enabled = False
        sspBkgr(0).Enabled = False
    ElseIf lstMallar.ListIndex = -1 Then
        lstMallar.ListIndex = 0
    End If

    FixaLite
    VisaOutline
        
End Sub


Private Sub lstMallar_Click()

    Dim sList() As String, i, sType As String, sTmp As String

    cmbTextfält.Clear

'    GetIniSectionList "Fält", sList, MallKatalog & Mall(lstMallar.ItemData(lstMallar.ListIndex)).sFil

    'SGSida.iAntalFält = 0
    
    ' Detta kommer läsa in fält och grejer automatiskt
    wpNy.Template = Mall(lstMallar.ItemData(lstMallar.ListIndex)).sFil
    
    For i = 0 To wpNy.Fields - 1
        Select Case wpNy.Field(i).FieldType
            Case FIELD_TEXT
                sTmp = "Text"
            Case FIELD_LIST
                sTmp = "Lista"
            Case FIELD_MENU
                sTmp = "Meny"
            Case Else
                sTmp = "Okänd"
        End Select
'        If wpNy.Field(i).FieldType = FIELD_TEXT Then
            cmbTextfält.AddItem wpNy.Field(i).Name & " (" & sTmp & ")"
            cmbTextfält.ItemData(cmbTextfält.NewIndex) = i
'        End If
    Next
    
'    For i = LBound(sList) To UBound(sList)
'        sType = LCase(GetIniStr("Fält", sList(i), Mall(lstMallar.ItemData(lstMallar.ListIndex)).sFil))
'        ReDim Preserve SGSida.Fält(SGSida.iAntalFält)
'        SGSida.Fält(SGSida.iAntalFält).sNamn = sList(i)
'        Select Case sType
'            Case "text":
'                cmbTextfält.AddItem sList(i)
'                cmbTextfält.ItemData(cmbTextfält.NewIndex) = SGSida.iAntalFält
'                SGSida.Fält(SGSida.iAntalFält).iType = 1
'            Case "list"
'                SGSida.Fält(SGSida.iAntalFält).iType = 2
'            Case Else
'                SGSida.Fält(SGSida.iAntalFält).iType = -1
'        End Select
'        SGSida.iAntalFält = SGSida.iAntalFält + 1
'    Next
    cmbTextfält.Enabled = (cmbTextfält.ListCount > 0)
    fraFältEgensk.Enabled = cmbTextfält.Enabled
    
    If cmbTextfält.Enabled Then
        cmbTextfält.ListIndex = 0
    End If

End Sub




Private Sub ssrMove_Click(Index As Integer, Value As Integer)

    Dim j

    If Value Then
        j = iSidIndex
        Select Case Index
            Case 0          'up
                If iSidIndex > 1 Then
                    iSidIndex = iSidIndex - 1
                    SidaFlyttad = True
                End If
            Case 1          'down
                If SidguideSida = -1 Then
                    If iSidIndex < iSidor Then
                        iSidIndex = iSidIndex + 1
                        SidaFlyttad = True
                    End If
                Else
                    If iSidIndex < iSidor - 1 Then
                        iSidIndex = iSidIndex + 1
                        SidaFlyttad = True
                    End If
                End If
            Case 2          'left
                If iSidIndent > 1 Then
                    iSidIndent = iSidIndent - 1
                    SidaFlyttad = True
                End If
            Case 3          'right
                If iSidIndent < 2 Then
                    iSidIndent = iSidIndent + 1
                    SidaFlyttad = True
                End If
        End Select
        
        If j <> iSidIndex Then
            
            'outSida.RemoveItem j
            wpSida(0).FillOutline outSida
            If SidguideSida <> -1 Then
                'outSida.List(iSidGammaltIndex) = outSida.List(iSidGammaltIndex) + " - TIDIGARE PLATS"
                outSida.RemoveItem iSidGammaltIndex
            End If
            outSida.AddItem wpNy.Title, iSidIndex
        End If
        On Error Resume Next
        outSida.Indent(iSidIndex) = iSidIndent
        If Err Then
            Err = 0
            iSidIndent = iSidIndent - 1
            outSida.Indent(iSidIndex) = iSidIndent
        End If
        On Error GoTo 0
        outSida.Expand(0) = True
        For j = 1 To outSida.ListCount - 1
'            If outSida.Indent(j) - outSida.Indent(j - 1) > 1 Then
'                outSida.Indent(j) = outSida.Indent(j - 1) + 1
'            End If
            If outSida.HasSubItems(j) Then outSida.Expand(j) = True
        Next
        outSida.ListIndex = iSidIndex
        ' restore
        ssrMove(Index).Value = False
    End If

End Sub

Private Sub txtFältFil_Change()

    If wpNy.Field(cmbTextfält.ItemData(cmbTextfält.ListIndex)).FieldType = FIELD_TEXT Then
        wpNy.Field(cmbTextfält.ItemData(cmbTextfält.ListIndex)).Value = txtFältFil
    Else
        Beep
    End If

End Sub


Private Sub txtFältFil_LostFocus()

    TextBox_Select txtFältFil

End Sub


Private Sub txtFilnamn_Change()

    wpNy.Filename = txtFilnamn

'    ConvertChar wpNy.Filename, "å", "a"
'    ConvertChar wpNy.Filename, "ä", "a"
'    ConvertChar wpNy.Filename, "ö", "o"

End Sub

Private Sub txtFilnamn_LostFocus()

    txtFilnamn = LCase(Trim(txtFilnamn))

    If InStr(txtFilnamn, ".") = 0 And txtFilnamn <> "" Then
        txtFilnamn = txtFilnamn + ".htm"
    End If

    Dim sTmp As String

    sTmp = txtFilnamn

    ConvertChar sTmp, "å", "a"
    ConvertChar sTmp, "ä", "a"
    ConvertChar sTmp, "ö", "o"

    txtFilnamn = sTmp

    TextBox_Select txtFilnamn

End Sub


Private Sub txtTitel_Change()

    wpNy.Title = txtTitel

End Sub

Private Sub txtTitel_LostFocus()

    TextBox_Select txtTitel

End Sub



Public Sub VisaOutline()

        wpSida(0).FillOutline outSida
        If SidguideSida = -1 Then
            If wpNy.Title = "" Then wpNy.Title = "NY SIDA!"
            outSida.AddItem wpNy.Title, iSidIndex
            outSida.Indent(iSidIndex) = iSidIndent
        End If
        outSida.ListIndex = iSidIndex

End Sub

Public Sub FixaLite()
    
    sspBkgr(steg - 1).Visible = True

    cmdFlytta(0).Enabled = (steg > STEG_MIN)
    cmdFlytta(1).Enabled = (steg < STEG_MAX)
    If cmdFlytta(1).Enabled Then
        cmdFlytta(1).Default = True
    Else
        cmdAvsluta.Default = True
    End If

    Caption = "Sidguiden - Steg " & CStr(steg) & " av " & CStr(STEG_MAX)

    If steg = 4 Then
        VisaOutline
    End If

End Sub
