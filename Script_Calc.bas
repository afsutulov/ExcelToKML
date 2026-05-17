Option Explicit

' Displays information about the script, author, and spreadsheet layout.
Sub About()
    MsgBox "Script for creating KML labels" & Chr(13) & Chr(10) & _
           "Developed by Alexandr Sutulov (https://github.com/afsutulov/ExcelToKML)" & Chr(13) & Chr(10) & _
           "Works in LibreOffice Calc on Linux" & Chr(13) & Chr(10) & _
           "The data is read from the kml sheet. The path to the saved file: G1. The name of the root folder: G2. The labels data: C5:L100000"
End Sub

' Safely converts a cell or array value to trimmed text.
' Returns an empty string for null, empty, or invalid values.
Function CellText(value As Variant) As String
    On Error GoTo SafeExit
    If IsNull(value) Or IsEmpty(value) Then
        CellText = ""
    Else
        CellText = Trim(CStr(value))
    End If
    Exit Function
SafeExit:
    CellText = ""
End Function

' Normalizes a numeric string for KML usage.
' Removes spaces and converts decimal comma to decimal point.
Function NormalizeNumber(value As Variant) As String
    Dim s As String
    s = CellText(value)
    s = Replace(s, " ", "")
    s = Replace(s, Chr(160), "")
    s = Replace(s, ",", ".")
    NormalizeNumber = s
End Function

' Checks whether a normalized string is a valid decimal number.
' Supports optional minus sign and a single decimal point.
Function IsNormalizedNumber(s As String) As Boolean
    Dim i As Long, ch As String, dots As Long, digits As Long

    s = Trim(s)
    If s = "" Then
        IsNormalizedNumber = False
        Exit Function
    End If

    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            digits = digits + 1
        ElseIf ch = "." Then
            dots = dots + 1
            If dots > 1 Then
                IsNormalizedNumber = False
                Exit Function
            End If
        ElseIf ch = "-" Then
            If i <> 1 Then
                IsNormalizedNumber = False
                Exit Function
            End If
        Else
            IsNormalizedNumber = False
            Exit Function
        End If
    Next i

    IsNormalizedNumber = (digits > 0)
End Function

' Validates Latitude or Longitude numeric range.
Function CheckString(txt As String, x1 As Double, x2 As Double) As Boolean
    Dim s As String
    Dim numberValue As Double

    s = NormalizeNumber(txt)
    If Not IsNormalizedNumber(s) Then
        CheckString = False
        Exit Function
    End If

    numberValue = Val(s)
    CheckString = (numberValue >= x1 And numberValue <= x2)
End Function

' Escapes XML special characters for safe insertion into KML.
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

' Searches for an existing folder group by name.
' Returns the array index or -1 if not found.
Function FindGroupIndex(ByRef FolderNames() As String, groupName As String, groupCount As Long) As Long
    Dim i As Long

    If groupCount <= 0 Then
        FindGroupIndex = -1
        Exit Function
    End If

    For i = 0 To groupCount - 1
        If FolderNames(i) = groupName Then
            FindGroupIndex = i
            Exit Function
        End If
    Next i

    FindGroupIndex = -1
End Function

' Builds a single KML Placemark XML block from one spreadsheet row.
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

' Saves UTF-8 text data to a file using LibreOffice UNO services.
Sub WriteUTF8File(filePath As String, textData As String)
    Dim fileUrl As String
    Dim sfa As Object
    Dim outStream As Object
    Dim textStream As Object

    fileUrl = ConvertToURL(filePath)
    sfa = CreateUnoService("com.sun.star.ucb.SimpleFileAccess")

    If sfa.exists(fileUrl) Then
        sfa.kill(fileUrl)
    End If

    outStream = sfa.openFileWrite(fileUrl)
    textStream = CreateUnoService("com.sun.star.io.TextOutputStream")
    textStream.setOutputStream(outStream)
    textStream.setEncoding("UTF-8")
    textStream.writeString(textData)
    textStream.closeOutput()
End Sub

' Main conversion procedure.
' Reads spreadsheet data, validates coordinates, groups labels, generates KML, and saves the output file.
Sub ToXMLConvert()
    On Error GoTo GeneralError

    Dim doc As Object
    Dim sheet As Object
    Dim fileName As String
    Dim rootFolderName As String

    doc = ThisComponent
    sheet = doc.Sheets.getByName("kml")

    fileName = CellText(sheet.getCellRangeByName("G1").getString())
    If fileName = "" Then
        MsgBox "Error!" & Chr(10) & "The path and name of the KML file to download are not specified." & Chr(10) & "(cell G1)"
        Exit Sub
    End If

    If Len(fileName) < 5 Or UCase(Right(fileName, 4)) <> ".KML" Then
        fileName = fileName & ".kml"
    End If

    rootFolderName = CellText(sheet.getCellRangeByName("G2").getString())
    If rootFolderName = "" Then
        MsgBox "Error!" & Chr(10) & "The name of the folder where the labels will be generated is not specified." & Chr(10) & "(cell G2)"
        Exit Sub
    End If

    Dim t As Double
    t = Timer

    Dim dataRange As Object
    Dim Massiv As Variant

    dataRange = sheet.getCellRangeByName("C5:L100000")
    Massiv = dataRange.getDataArray()

    Dim FolderNames() As String
    Dim FolderContent() As String
    Dim groupName As String
    Dim groupIndex As Long
    Dim groupCount As Long
    Dim Points As Long
    Dim i As Long

    ReDim FolderNames(0)
    ReDim FolderContent(0)

    groupCount = 0
    Points = 0

    For i = LBound(Massiv) To UBound(Massiv)
        If CellText(Massiv(i)(2)) <> "" And CellText(Massiv(i)(3)) <> "" Then
            Dim latitudeText As String
            Dim longitudeText As String
            Dim labelScale As String
            Dim iconScale As String

            latitudeText = NormalizeNumber(Massiv(i)(2))
            longitudeText = NormalizeNumber(Massiv(i)(3))

            If Not CheckString(latitudeText, -90, 90) Then
                MsgBox "Error!" & Chr(10) & "The ""Latitude"" value is incorrect." & Chr(10) & "Line: " & i + 5
                Exit Sub
            End If

            If Not CheckString(longitudeText, -180, 180) Then
                MsgBox "Error!" & Chr(10) & "The ""Longitude"" value is incorrect." & Chr(10) & "Line: " & i + 5
                Exit Sub
            End If

            labelScale = NormalizeNumber(Massiv(i)(5))
            If labelScale <> "" And Not IsNormalizedNumber(labelScale) Then
                MsgBox "Error!" & Chr(10) & "The ""Label Size"" value is incorrect." & Chr(10) & "Line: " & i + 5
                Exit Sub
            End If

            iconScale = NormalizeNumber(Massiv(i)(8))
            If iconScale <> "" And Not IsNormalizedNumber(iconScale) Then
                MsgBox "Error!" & Chr(10) & "The ""Icon Size"" value is incorrect." & Chr(10) & "Line: " & i + 5
                Exit Sub
            End If

            groupName = EscapeXML(Massiv(i)(0))
            If groupName = "" Then groupName = "[sPaCe]"

            groupIndex = FindGroupIndex(FolderNames, groupName, groupCount)

            If groupIndex = -1 Then
                groupIndex = groupCount
                groupCount = groupCount + 1
                ReDim Preserve FolderNames(groupCount - 1)
                ReDim Preserve FolderContent(groupCount - 1)
                FolderNames(groupIndex) = groupName
                FolderContent(groupIndex) = ""
            End If

            FolderContent(groupIndex) = FolderContent(groupIndex) & BuildPlacemark( _
                EscapeXML(Massiv(i)(1)), _
                latitudeText, _
                longitudeText, _
                EscapeXML(Massiv(i)(4)), _
                labelScale, _
                EscapeXML(Massiv(i)(6)), _
                EscapeXML(Massiv(i)(7)), _
                iconScale, _
                EscapeXML(Massiv(i)(9)))

            Points = Points + 1
        End If
    Next i

    Dim xml As String
    xml = "<?xml version=""1.0"" encoding=""UTF-8""?>" & Chr(10)
    xml = xml & "<kml xmlns=""http://www.opengis.net/kml/2.2"" xmlns:gx=""http://www.google.com/kml/ext/2.2"" xmlns:kml=""http://www.opengis.net/kml/2.2"" xmlns:atom=""http://www.w3.org/2005/Atom"">" & Chr(10)
    xml = xml & "<Folder>" & Chr(10) & "<name>" & EscapeXML(rootFolderName) & "</name>" & Chr(10)
    xml = xml & "<visibility>0</visibility>" & Chr(10) & "<open>0</open>" & Chr(10)

    For i = 0 To groupCount - 1
        If FolderNames(i) <> "[sPaCe]" Then
            xml = xml & "<Folder>" & Chr(10) & "<name>" & FolderNames(i) & "</name>" & Chr(10)
            xml = xml & "<visibility>0</visibility>" & Chr(10) & "<open>0</open>" & Chr(10)
        End If

        xml = xml & FolderContent(i)

        If FolderNames(i) <> "[sPaCe]" Then
            xml = xml & "</Folder>" & Chr(10)
        End If
    Next i

    xml = xml & "</Folder>" & Chr(10) & "</kml>"

    On Error GoTo SaveError
    WriteUTF8File fileName, xml
    On Error GoTo 0

    If Timer - t > 1 Then
        t = Timer - t
    Else
        t = 0
    End If

    MsgBox "The script worked!" & Chr(10) & _
           "Number of saved items: " & Points & Chr(10) & _
           "Number of nested folders: " & groupCount & Chr(10) & _
           "Script execution time (in seconds): " & t

    Exit Sub

SaveError:
    MsgBox "File saving error:" & Chr(10) & fileName & Chr(10) & _
           "Possible reasons:" & Chr(10) & _
           "1. The file path is incorrect or missing" & Chr(10) & _
           "2. The specified path is read-only" & Chr(10) & _
           "3. Not enough space to record" & Chr(10) & _
           "Error description: " & Error$
    Exit Sub

GeneralError:
    MsgBox "Unexpected error:" & Chr(10) & Error$
End Sub
