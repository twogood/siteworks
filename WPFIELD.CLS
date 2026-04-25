VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WPField"
Attribute VB_Creatable = False
Attribute VB_Exposed = False
Option Explicit
DefInt A-Z

Dim iType As Integer
Dim sName As String, sData As String

Public Property Get FieldType() As Integer

    FieldType = iType

End Property

Public Property Let FieldType(vNewValue As Integer)

    iType = vNewValue

End Property

Public Property Get Name() As String

    Name = sName
    
End Property

Public Property Let Name(vNewValue As String)

    sName = LCase(vNewValue)
    
End Property

Public Property Get Value() As String

    Value = sData

End Property

Public Property Let Value(vNewValue As String)

'    If vNewValue = "" Then
'        Stop
'    End If

    sData = vNewValue

End Property

Public Function GetData() As String

    Dim i
    
    i = Screen.MousePointer

    If iType = FIELD_TEXT Then
        If sData <> "" Then
            Select Case LCase(Right(sData, 3))
                '============
                ' HTML files
                '============
                Case "htm"
                    Stop
                
                '======================
                ' files read using rtf
                '======================
                Case "rtf", "doc", "xls"
                    GetData = RtfConvDoc(sData)
            
                '============
                ' text files
                '============
                Case "txt"
                    Dim sTmp As String, f
                    f = FreeFile
                    Open sData For Input As #f
                        sTmp = Input(LOF(f), #f)
                    Close #f
                    GetData = "<PRE>" & sTmp & "</PRE>"
                    
                '=======
                ' ?????
                '=======
                Case Else
                    MsgBox "Okänd filtyp: " & sData, vbExclamation
            End Select
        End If ' sData = ""
    Else
'        Stop
    End If
    
    Screen.MousePointer = i

End Function

