Rem Attribute VBA_ModuleType=VBAModule
Option VBASupport 1
Option Explicit

' Displays information about the script, author, and spreadsheet layout.
Sub About()
    MsgBox "Script for creating KML labels" & Chr(13) & Chr(10) & _
           "Developed by Alexandr Sutulov (https://github.com/afsutulov/ExcelToKML)" & Chr(13) & Chr(10) & _
           "Works in Microsoft Excel" & Chr(13) & Chr(10) & _
           "The data is read from the kml sheet. The path to the saved file: G1. The name of the root folder: G2. The labels data: C5:L100000"
End Sub

' Checking the value of Latitude or Longitude
Function CheckString(txt As String, x1 As Double, x2 As Double) As Boolean
    Dim s As String
    Dim testValue As String
    Dim numberValue As Double

    s = NormalizeNumber(txt)
    If s = "" Then
        CheckString = False
        Exit Function
    End If

    testValue = Replace(s, ".", ",")
    If IsNumeric(testValue) Then
        numberValue = CDbl(testValue)
    ElseIf IsNumeric(s) Then
        numberValue = CDbl(s)
    Else
        CheckString = False
        Exit Function
    End If

    CheckString = (numberValue >= x1 And numberValue <= x2)
End Function

' Drag the cell to the row without errors and Null
Function CellText(value As Variant) As String
    If IsError(value) Then
        CellText = ""
    ElseIf IsNull(value) Or IsEmpty(value) Then
        CellText = ""
    Else
        CellText = Trim(CStr(value))
    End If
End Function

' Normalize the number for KML: dot as decimal separator, no spaces 
Function NormalizeNumber(value As Variant) As String
    Dim s As String
    s = CellText(value)
    s = Replace(s, " ", "")
    s = Replace(s, Chr(160), "")
    s = Replace(s, ",", ".")
    NormalizeNumber = s
End Function

' Escape XML characters in all KML text fields 
Function EscapeXML(value As Variant) As String
    Dim s As String
    s = CellText(value)
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    s = Replace(s, "'", "&apos;")
    EscapeXML = s
End Function

' We are looking for the index of the group by folder name
Function FindGroupIndex(ByRef FolderNames() As String, groupName As String, groupCount As Long) As Long
    Dim i As Long
    For i = 1 To groupCount
        If FolderNames(i) = groupName Then
            FindGroupIndex = i
            Exit Function
        End If
    Next i
    FindGroupIndex = 0
End Function

' Creating an XML Placemark for a single table row  
Function BuildPlacemark(nameText As String, latitudeText As String, longitudeText As String, descriptionText As String, _
                        labelScale As String, labelColor As String, iconHref As String, iconScale As String, iconColor As String) As String
    Dim xml As String

    xml = "<Placemark>" & Chr(10)
    If nameText <> "" Then xml = xml & "<name>" & nameText & "</name>" & Chr(10)
    xml = xml & "<visibility>0</visibility>" & Chr(10)
    xml = xml & "<Snippet maxLines=""0"">" & Chr(10) & "</Snippet>" & Chr(10)
    If descriptionText <> "" Then xml = xml & "<description>" & descriptionText & "</description>" & Chr(10)
    xml = xml & "<Point>" & Chr(10) & Chr(9) & "<coordinates>" & longitudeText & "," & latitudeText & ",0</coordinates>" & Chr(10)
    xml = xml & "</Point>" & Chr(10)
    xml = xml & "<Style>" & Chr(10) & Chr(9) & "<IconStyle>" & Chr(10)
    If iconScale <> "" Then xml = xml & Chr(9) & "<scale>" & iconScale & "</scale>" & Chr(10)
    If iconColor <> "" Then xml = xml & Chr(9) & "<color>" & iconColor & "</color>" & Chr(10)
    If iconHref <> "" Then
        xml = xml & Chr(9) & "<Icon><href>" & iconHref & "</href></Icon>" & Chr(10)
    Else
        xml = xml & Chr(9) & "<Icon><href>https://maps.google.com/mapfiles/kml/pushpin/wht-pushpin.png</href></Icon>" & Chr(10)
    End If
    xml = xml & Chr(9) & "</IconStyle>" & Chr(10) & Chr(9) & "<LabelStyle>" & Chr(10)
    If labelScale <> "" Then xml = xml & Chr(9) & "<scale>" & labelScale & "</scale>" & Chr(10)
    If labelColor <> "" Then xml = xml & Chr(9) & "<color>" & labelColor & "</color>" & Chr(10)
    xml = xml & Chr(9) & "</LabelStyle>" & Chr(10) & "</Style>" & Chr(10)
    xml = xml & "</Placemark>" & Chr(10)

    BuildPlacemark = xml
End Function

Sub ToXMLConvert()
' Checking the filling of the source data
    Dim FileName As String
    FileName = CellText(Worksheets("kml").Range("G1").value)
    If FileName = "" Then
        MsgBox "Error!" & Chr(10) & "The path and name of the KML file to download are not specified." & Chr(10) & "(ß÷åéêà G1)"
        Exit Sub
    End If

    If Len(FileName) < 5 Or UCase(Right(FileName, 4)) <> ".KML" Then FileName = FileName & ".kml"

    If CellText(Worksheets("kml").Range("G2").value) = "" Then
        MsgBox "Error!" & Chr(10) & "The name of the folder where the labels will be generated is not specified." & Chr(10) & "(ß÷åéêà G2)"
        Exit Sub
    End If

    ' t - We remember the start time of the script execution to calculate the total execution time
    Dim t As Double
    t = Timer

    Dim Massiv As Variant
    Massiv = Worksheets("kml").Range("C5:L100000").value

    Dim FolderNames() As String
    Dim FolderContent() As String
    Dim groupName As String
    Dim groupIndex As Long
    Dim groupCount As Long
    Dim Points As Long
    Dim i As Long

    ReDim FolderNames(1 To 1)
    ReDim FolderContent(1 To 1)
    groupCount = 0
    Points = 0

    For i = LBound(Massiv, 1) To UBound(Massiv, 1)
        If CellText(Massiv(i, 3)) <> "" And CellText(Massiv(i, 4)) <> "" Then
            Dim latitudeText As String
            Dim longitudeText As String
            Dim labelScale As String
            Dim iconScale As String

            latitudeText = NormalizeNumber(Massiv(i, 3))
            longitudeText = NormalizeNumber(Massiv(i, 4))

            If Not CheckString(latitudeText, -90, 90) Then
                MsgBox "Îøèáêà!" & Chr(10) & "The ""Latitude"" value is incorrect." & Chr(10) & "Line: " & i + 4
                Exit Sub
            End If

            If Not CheckString(longitudeText, -180, 180) Then
                MsgBox "Îøèáêà!" & Chr(10) & "The ""Longitude"" value is incorrect" & Chr(10) & "Line: " & i + 4
                Exit Sub
            End If

            labelScale = NormalizeNumber(Massiv(i, 6))
            If Not IsNumeric(Replace(labelScale, ".", ",")) And labelScale <> "" And Not IsNumeric(labelScale) Then
                MsgBox "Error!" & Chr(10) & "The ""Label Size"" value is incorrect" & Chr(10) & "Line: " & i + 4
                Exit Sub
            End If

            iconScale = NormalizeNumber(Massiv(i, 9))
            If Not IsNumeric(Replace(iconScale, ".", ",")) And iconScale <> "" And Not IsNumeric(iconScale) Then
                MsgBox "Error!" & Chr(10) & "The ""Icon Size"" value is incorrect" & Chr(10) & "Line: " & i + 4
                Exit Sub
            End If

            groupName = EscapeXML(Massiv(i, 1))
            If groupName = "" Then groupName = "[sPaCe]"

            groupIndex = FindGroupIndex(FolderNames, groupName, groupCount)
            If groupIndex = 0 Then
                groupCount = groupCount + 1
                ReDim Preserve FolderNames(1 To groupCount)
                ReDim Preserve FolderContent(1 To groupCount)
                FolderNames(groupCount) = groupName
                FolderContent(groupCount) = ""
                groupIndex = groupCount
            End If

            FolderContent(groupIndex) = FolderContent(groupIndex) & BuildPlacemark( _
                EscapeXML(Massiv(i, 2)), _
                latitudeText, _
                longitudeText, _
                EscapeXML(Massiv(i, 5)), _
                labelScale, _
                EscapeXML(Massiv(i, 7)), _
                EscapeXML(Massiv(i, 8)), _
                iconScale, _
                EscapeXML(Massiv(i, 10)))

            Points = Points + 1
        End If
    Next i

' Saving the data to a file
    On Error GoTo SaveError
    Dim fsT As Object
    Set fsT = CreateObject("ADODB.Stream")
    fsT.Type = 2
    fsT.Charset = "utf-8"
    fsT.Open
    fsT.WriteText "<?xml version=""1.0"" encoding=""UTF-8""?>" & Chr(10)
    fsT.WriteText "<kml xmlns=""http://www.opengis.net/kml/2.2"" xmlns:gx=""http://www.google.com/kml/ext/2.2"" xmlns:kml=""http://www.opengis.net/kml/2.2"" xmlns:atom=""http://www.w3.org/2005/Atom"">" & Chr(10)
    fsT.WriteText "<Folder>" & Chr(10) & "<name>" & EscapeXML(Worksheets("kml").Range("G2").value) & "</name>" & Chr(10)
    fsT.WriteText "<visibility>0</visibility>" & Chr(10) & "<open>0</open>" & Chr(10)

    For i = 1 To groupCount
        If FolderNames(i) <> "[sPaCe]" Then
            fsT.WriteText "<Folder>" & Chr(10) & "<name>" & FolderNames(i) & "</name>" & Chr(10) & "<visibility>0</visibility>" & Chr(10) & "<open>0</open>" & Chr(10)
        End If
        fsT.WriteText FolderContent(i)
        If FolderNames(i) <> "[sPaCe]" Then fsT.WriteText "</Folder>" & Chr(10)
    Next i

    fsT.WriteText "</Folder>" & Chr(10) & "</kml>"
    fsT.SaveToFile FileName, 2 'Save binary data to disk
    fsT.Close
    Set fsT = Nothing
    On Error GoTo 0

    If Timer - t > 1 Then t = Timer - t Else t = 0
    MsgBox "The script worked!" & Chr(10) & "Number of saved items: " & Points & Chr(10) & "Number of nested folders: " & groupCount & Chr(10) & "Script execution time (in seconds): " & t
    Exit Sub

SaveError:
    MsgBox "File saving error: " & Chr(10) & FileName & Chr(10) & "Possible reasons:" & Chr(10) & "1. The file path is incorrect or missing" & Chr(10) & "2. The specified path is read-only" & Chr(10) & "3. Not enough space to record" & Chr(10) & "Error description: " & Err.Description
    On Error Resume Next
    If Not fsT Is Nothing Then fsT.Close
    Set fsT = Nothing
End Sub
