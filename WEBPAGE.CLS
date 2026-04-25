VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WebPage"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
DefInt A-Z

Dim sFile As String, sTitle As String, sTemplate As String
Dim wpSubPage() As WebPage, iSubPages, wpParent As WebPage
Dim wpfField() As WPField, iFields, iTag, iSubID


Public Property Get Filename() As String

    Filename = sFile

End Property

Public Property Let Filename(vNewValue As String)

    sFile = vNewValue

End Property

Public Property Get Title() As String

    Title = sTitle
    
End Property

Public Property Let Title(vNewValue As String)

    sTitle = vNewValue

End Property

Public Sub AddSubPage(wpPage As WebPage, Optional Index As Variant)

    Dim iIndex, i

    If IsMissing(Index) Then
        iIndex = iSubPages
    Else
        iIndex = CInt(Index)
    End If
    
    ReDim Preserve wpSubPage(iSubPages) As WebPage
    
    wpPage.Parent = Me
        
    For i = iSubPages To iIndex + 1 Step -1
        Set wpSubPage(i) = wpSubPage(i - 1)
    Next
    Set wpSubPage(iIndex) = wpPage
    iSubPages = iSubPages + 1
    
    For i = 0 To iSubPages - 1
        wpSubPage(i).SubID = i
    Next
    
End Sub

Public Property Get Template() As String

    Template = sTemplate

End Property

Public Property Let Template(vNewValue As String)

    vNewValue = LCase(vNewValue)

    If GetIniStr("Mall", "Namn", sMallKatalog & vNewValue) = "" Then
        ' generate 'File not found'
        MsgBox "Allvarligt fel! Kan inte öppna mall: " & vNewValue, vbExclamation
        'Err.Raise 53, "WebPage/Let Template"
    Else
        ' just do this if the value changes
        If sTemplate <> vNewValue Then
            Dim sList() As String, i
            For i = 0 To iFields - 1
                Set wpfField(i) = Nothing
            Next
            iFields = GetIniSectionList("Fält", sList, sMallKatalog & vNewValue)
            ReDim wpfField(iFields - 1) As WPField
            For i = 0 To iFields - 1
                Set wpfField(i) = New WPField
                wpfField(i).Name = sList(i)
                Select Case LCase(GetIniStr("Fält", sList(i), sMallKatalog & vNewValue))
                    Case "text"
                        wpfField(i).FieldType = FIELD_TEXT
                    Case "list"
                        wpfField(i).FieldType = FIELD_LIST
                    Case "menu"
                        wpfField(i).FieldType = FIELD_MENU
                    Case Else
                        wpfField(i).FieldType = -1
                End Select
            Next
            sTemplate = vNewValue
        End If
    End If
    
End Property

Public Property Get Tag() As Integer

    Tag = iTag
    
End Property

Public Property Let Tag(vNewValue As Integer)

    iTag = vNewValue
    
End Property

Public Sub FillOutline(out As Outline)

    out.Clear
    out.AddItem sTitle, 0
    out.ItemData(0) = iTag
    If iSubPages Then
        FillOutline_DoChilds out, 1, Me
        out.Expand(0) = True
    End If

End Sub

Private Sub FillOutline_DoChilds(out As Outline, iIndent, wpPage As WebPage)

    Dim i, j
    
    For i = 0 To wpPage.SubPages - 1
        out.AddItem wpPage.SubPage(i).Title
        j = out.ListCount - 1
        out.Indent(j) = iIndent
        out.ItemData(j) = wpPage.SubPage(i).Tag
        If wpPage.SubPage(i).SubPages Then
            FillOutline_DoChilds out, iIndent + 1, wpPage.SubPage(i)
            out.Expand(j) = True
        Else
            out.PictureType(j) = outLeaf
        End If
    Next
    

End Sub

Public Property Get SubPages() As Integer

    SubPages = iSubPages

End Property


Public Property Get Parent() As WebPage

    Set Parent = wpParent

End Property

Public Property Let Parent(vNewValue As WebPage)

    Set wpParent = vNewValue

End Property

Public Sub RemoveSubPage(iIndex As Integer)

    Dim i
    
'    For i = iSubPages - 2 To iIndex Step -1
'        Set wpSubPage(i) = wpSubPage(i + 1)
'    Next
    iSubPages = iSubPages - 1
    For i = iIndex To iSubPages - 1
        Set wpSubPage(i) = wpSubPage(i + 1)
    Next
    ReDim Preserve wpSubPage(iSubPages) As WebPage

    For i = 0 To iSubPages - 1
        wpSubPage(i).SubID = i
    Next

End Sub

Public Property Get SubPage(Index As Integer) As WebPage

    Set SubPage = wpSubPage(Index)

End Property


Public Property Get Fields() As Integer

    Fields = iFields

End Property

Public Property Let Fields(vNewValue As Integer)

    iFields = vNewValue

End Property

Public Property Get Field(Index As Integer) As WPField

    Set Field = wpfField(Index)

End Property

Public Property Let Field(Index As Integer, vNewValue As WPField)

    Set wpfField(Index) = vNewValue

End Property

Public Property Get SubID() As Integer

    SubID = iSubID

End Property

Public Property Let SubID(vNewValue As Integer)

    iSubID = vNewValue

End Property

Public Property Get HtmlLink() As String

    Dim sTmp As String

    sTmp = sTitle
'    ConvertChar sTmp, " ", "&nbsp;"
    HtmlLink = "<A HREF=""" & sFile & """>" & sTmp & "</A>"

End Property

