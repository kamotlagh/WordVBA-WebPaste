Option Explicit

Sub PasteWebWithImages()
    Dim doc As Document
    Dim rng As Range
    Dim htmlText As String
    
    Set doc = ActiveDocument
    Set rng = Selection.Range
    
    Selection.PasteAndFormat (wdFormatOriginalFormatting)
    
    htmlText = GetClipboardHTML()
    
    If Len(htmlText) > 0 Then
        InsertImagesFromHTML doc, htmlText
    End If
End Sub

Private Function GetClipboardHTML() As String
    Dim DataObj As Object
    On Error Resume Next
    Set DataObj = CreateObject("MSForms.DataObject")
    DataObj.GetFromClipboard
    GetClipboardHTML = DataObj.GetText(1)
End Function

Private Sub InsertImagesFromHTML(doc As Document, html As String)
    Dim RE As Object, matches As Object, m As Object
    Dim url As String
    
    Set RE = CreateObject("VBScript.RegExp")
    With RE
        .Pattern = "<img[^>]+src\s*=\s*[""|']([^""']+)[""|']"
        .Global = True
        .IgnoreCase = True
    End With
    
    Set matches = RE.Execute(html)
    For Each m In matches
        url = m.SubMatches(0)
        If InStr(1, url, "http", vbTextCompare) = 1 Then
            InsertImageFromURL url
        End If
    Next
End Sub

Private Sub InsertImageFromURL(url As String)
    Dim http As Object, stream As Object
    Dim tmpFile As String
    
    tmpFile = Environ("TEMP") & "\tmpImg" & Format(Now, "hhmmss") & ".jpg"
    
    On Error GoTo ErrHandler
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", url, False
    http.Send
    
    If http.Status = 200 Then
        Set stream = CreateObject("ADODB.Stream")
        stream.Type = 1
        stream.Open
        stream.Write http.responseBody
        stream.SaveToFile tmpFile, 2
        stream.Close
        
        Selection.InlineShapes.AddPicture _
            FileName:=tmpFile, LinkToFile:=False, SaveWithDocument:=True
    End If
    Exit Sub
    
ErrHandler:
    Debug.Print "Error downloading: " & url
End Sub
