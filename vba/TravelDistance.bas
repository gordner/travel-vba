Attribute VB_Name = "TravelDistance"
Option Explicit

Private Const GEOCODE_SHEET_NAME As String = "TravelGeocodeCache"
Private Const ROUTE_SHEET_NAME As String = "TravelRouteCache"
Private Const CONFIG_SHEET_NAME As String = "TravelConfig"

Private Const GEOCODE_API_VERSION As String = "2025-01-01"
Private Const ROUTE_API_VERSION As String = "1.0"

Private Const OUTPUT_DISTANCE As String = "Driving Distance (Miles)"
Private Const OUTPUT_AERIAL_DISTANCE As String = "Aerial Distance (Miles)"
Private Const OUTPUT_TIME As String = "Normal Travel Time (Minutes)"
Private Const OUTPUT_STATUS As String = "Route Status"
Private Const OUTPUT_SIGNATURE As String = "Route Signature"
Private Const OUTPUT_REFRESHED As String = "Last Route Refresh"

Public Sub RefreshTravelData()
    Dim travelTable As ListObject
    Dim homeColumn As ListColumn
    Dim jobColumn As ListColumn
    Dim distanceColumn As ListColumn
    Dim aerialDistanceColumn As ListColumn
    Dim timeColumn As ListColumn
    Dim statusColumn As ListColumn
    Dim signatureColumn As ListColumn
    Dim refreshedColumn As ListColumn
    Dim azureMapsKey As String
    Dim geocodeSheet As Worksheet
    Dim routeSheet As Worksheet
    Dim rowIndex As Long
    Dim rowCount As Long
    Dim homeValue As String
    Dim jobValue As String
    Dim signature As String
    Dim existingSignature As String
    Dim routeResult As Variant
    Dim calculatedRows As Long
    Dim skippedRows As Long

    On Error GoTo CleanFail

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.StatusBar = "Preparing travel refresh..."

    If GetTargetWorkbook() Is Nothing Then
        Err.Raise vbObjectError + 2999, "RefreshTravelData", "No active workbook is available for travel refresh."
    End If

    azureMapsKey = GetAzureMapsKey()
    If Len(azureMapsKey) = 0 Then
        EnsureConfigSheet
        Err.Raise vbObjectError + 3000, "RefreshTravelData", _
            "Azure Maps key not found. Set environment variable AZURE_MAPS_KEY or place the key in TravelConfig!B1."
    End If

    Set travelTable = FindTravelTable()
    If travelTable Is Nothing Then
        Err.Raise vbObjectError + 3001, "RefreshTravelData", _
            "No Excel table with columns 'Home' and 'Job Site' was found."
    End If

    Set homeColumn = travelTable.ListColumns("Home")
    Set jobColumn = travelTable.ListColumns("Job Site")
    Set distanceColumn = EnsureTableColumn(travelTable, OUTPUT_DISTANCE)
    Set aerialDistanceColumn = EnsureTableColumnAfter(travelTable, OUTPUT_AERIAL_DISTANCE, distanceColumn.Index)
    Set timeColumn = EnsureTableColumn(travelTable, OUTPUT_TIME)
    Set statusColumn = EnsureTableColumn(travelTable, OUTPUT_STATUS)
    Set signatureColumn = EnsureTableColumn(travelTable, OUTPUT_SIGNATURE)
    Set refreshedColumn = EnsureTableColumn(travelTable, OUTPUT_REFRESHED)

    Set geocodeSheet = EnsureGeocodeCacheSheet()
    Set routeSheet = EnsureRouteCacheSheet()

    rowCount = 0
    If Not travelTable.DataBodyRange Is Nothing Then
        rowCount = travelTable.DataBodyRange.Rows.Count
    End If

    For rowIndex = 1 To rowCount
        Application.StatusBar = "Refreshing travel row " & rowIndex & " of " & rowCount & "..."

        homeValue = Trim$(CStr(homeColumn.DataBodyRange.Cells(rowIndex, 1).Value))
        jobValue = Trim$(CStr(jobColumn.DataBodyRange.Cells(rowIndex, 1).Value))
        signature = BuildRouteSignature(homeValue, jobValue)
        existingSignature = Trim$(CStr(signatureColumn.DataBodyRange.Cells(rowIndex, 1).Value))

        If Len(homeValue) = 0 Or Len(jobValue) = 0 Then
            distanceColumn.DataBodyRange.Cells(rowIndex, 1).ClearContents
            aerialDistanceColumn.DataBodyRange.Cells(rowIndex, 1).ClearContents
            timeColumn.DataBodyRange.Cells(rowIndex, 1).ClearContents
            statusColumn.DataBodyRange.Cells(rowIndex, 1).Value = "Missing Home or Job Site"
            signatureColumn.DataBodyRange.Cells(rowIndex, 1).Value = signature
            refreshedColumn.DataBodyRange.Cells(rowIndex, 1).Value = Now
            skippedRows = skippedRows + 1
        ElseIf signature = existingSignature _
            And HasValue(distanceColumn.DataBodyRange.Cells(rowIndex, 1).Value) _
            And HasValue(timeColumn.DataBodyRange.Cells(rowIndex, 1).Value) Then
            statusColumn.DataBodyRange.Cells(rowIndex, 1).Value = "Unchanged"
            skippedRows = skippedRows + 1
        Else
            On Error GoTo RowFail
            routeResult = GetRouteResult(homeValue, jobValue, azureMapsKey, geocodeSheet, routeSheet)

            distanceColumn.DataBodyRange.Cells(rowIndex, 1).Value = Round(CDbl(routeResult(0)) * 0.000621371192, 2)
            aerialDistanceColumn.DataBodyRange.Cells(rowIndex, 1).Value = Round(CDbl(routeResult(2)), 2)
            timeColumn.DataBodyRange.Cells(rowIndex, 1).Value = Round(CDbl(routeResult(1)) / 60#, 1)
            statusColumn.DataBodyRange.Cells(rowIndex, 1).Value = "Refreshed"
            signatureColumn.DataBodyRange.Cells(rowIndex, 1).Value = signature
            refreshedColumn.DataBodyRange.Cells(rowIndex, 1).Value = Now

            calculatedRows = calculatedRows + 1
            On Error GoTo CleanFail
        End If
    Next rowIndex

    If rowCount > 0 Then
        distanceColumn.DataBodyRange.NumberFormat = "0.00"
        aerialDistanceColumn.DataBodyRange.NumberFormat = "0.00"
        timeColumn.DataBodyRange.NumberFormat = "0.0"
        refreshedColumn.DataBodyRange.NumberFormat = "yyyy-mm-dd hh:mm"
    End If

    MsgBox calculatedRows & " row(s) refreshed, " & skippedRows & " row(s) skipped.", vbInformation, "Travel Refresh Complete"

CleanExit:
    Application.StatusBar = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

RowFail:
    statusColumn.DataBodyRange.Cells(rowIndex, 1).Value = "Error: " & Err.Description
    refreshedColumn.DataBodyRange.Cells(rowIndex, 1).Value = Now
    Err.Clear
    On Error GoTo CleanFail
    Resume Next

CleanFail:
    MsgBox Err.Description, vbExclamation, "Travel Refresh Failed"
    Resume CleanExit
End Sub

Private Function GetTargetWorkbook() As Workbook
    If Not ActiveWorkbook Is Nothing Then
        Set GetTargetWorkbook = ActiveWorkbook
    Else
        Set GetTargetWorkbook = ThisWorkbook
    End If
End Function

Private Function FindTravelTable() As ListObject
    Dim targetWorkbook As Workbook
    Dim ws As Worksheet
    Dim lo As ListObject
    Dim usedDataRange As Range

    Set targetWorkbook = GetTargetWorkbook()
    If targetWorkbook Is Nothing Then Exit Function

    For Each ws In targetWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If TableHasColumn(lo, "Home") And TableHasColumn(lo, "Job Site") Then
                Set FindTravelTable = lo
                Exit Function
            End If
        Next lo
    Next ws

    For Each ws In targetWorkbook.Worksheets
        Set usedDataRange = DetectTravelRange(ws)
        If Not usedDataRange Is Nothing Then
            Set FindTravelTable = CreateTravelTableFromRange(ws, usedDataRange)
            Exit Function
        End If
    Next ws
End Function

Private Function DetectTravelRange(ByVal ws As Worksheet) As Range
    Dim lastRow As Long
    Dim lastColumn As Long

    lastRow = LastUsedRow(ws)
    lastColumn = LastUsedColumn(ws)

    If lastRow < 2 Or lastColumn < 1 Then Exit Function
    If FindHeaderColumn(ws, "Home", lastColumn) = 0 Then Exit Function
    If FindHeaderColumn(ws, "Job Site", lastColumn) = 0 Then Exit Function

    Set DetectTravelRange = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastColumn))
End Function

Private Function CreateTravelTableFromRange(ByVal ws As Worksheet, ByVal sourceRange As Range) As ListObject
    Dim lo As ListObject

    Set lo = ws.ListObjects.Add(xlSrcRange, sourceRange, , xlYes)
    On Error Resume Next
    lo.Name = BuildUniqueTableName(ws.Parent, "TravelData")
    On Error GoTo 0

    Set CreateTravelTableFromRange = lo
End Function

Private Function FindHeaderColumn(ByVal ws As Worksheet, ByVal headerName As String, ByVal lastColumn As Long) As Long
    Dim columnIndex As Long

    For columnIndex = 1 To lastColumn
        If StrComp(NormalizeHeader(CStr(ws.Cells(1, columnIndex).Value)), NormalizeHeader(headerName), vbTextCompare) = 0 Then
            FindHeaderColumn = columnIndex
            Exit Function
        End If
    Next columnIndex
End Function

Private Function NormalizeHeader(ByVal valueText As String) As String
    NormalizeHeader = Replace(Replace(LCase$(Trim$(valueText)), vbCr, " "), vbLf, " ")
    Do While InStr(NormalizeHeader, "  ") > 0
        NormalizeHeader = Replace(NormalizeHeader, "  ", " ")
    Loop
End Function

Private Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim lastCell As Range

    On Error Resume Next
    Set lastCell = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0

    If lastCell Is Nothing Then
        LastUsedRow = 0
    Else
        LastUsedRow = lastCell.Row
    End If
End Function

Private Function LastUsedColumn(ByVal ws As Worksheet) As Long
    Dim lastCell As Range

    On Error Resume Next
    Set lastCell = ws.Cells.Find(What:="*", LookIn:=xlFormulas, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    On Error GoTo 0

    If lastCell Is Nothing Then
        LastUsedColumn = 0
    Else
        LastUsedColumn = lastCell.Column
    End If
End Function

Private Function BuildUniqueTableName(ByVal targetWorkbook As Workbook, ByVal baseName As String) As String
    Dim candidateName As String
    Dim suffix As Long

    candidateName = baseName
    suffix = 1

    Do While WorkbookHasTableName(targetWorkbook, candidateName)
        suffix = suffix + 1
        candidateName = baseName & suffix
    Loop

    BuildUniqueTableName = candidateName
End Function

Private Function WorkbookHasTableName(ByVal targetWorkbook As Workbook, ByVal tableName As String) As Boolean
    Dim ws As Worksheet
    Dim lo As ListObject

    For Each ws In targetWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
                WorkbookHasTableName = True
                Exit Function
            End If
        Next lo
    Next ws
End Function

Private Function TableHasColumn(ByVal lo As ListObject, ByVal columnName As String) As Boolean
    On Error Resume Next
    TableHasColumn = Not lo.ListColumns(columnName) Is Nothing
    On Error GoTo 0
End Function

Private Function EnsureTableColumn(ByVal lo As ListObject, ByVal columnName As String) As ListColumn
    If TableHasColumn(lo, columnName) Then
        Set EnsureTableColumn = lo.ListColumns(columnName)
    Else
        Set EnsureTableColumn = lo.ListColumns.Add
        EnsureTableColumn.Name = columnName
    End If
End Function

Private Function EnsureTableColumnAfter(ByVal lo As ListObject, ByVal columnName As String, ByVal afterIndex As Long) As ListColumn
    Dim existingColumn As ListColumn

    If TableHasColumn(lo, columnName) Then
        Set existingColumn = lo.ListColumns(columnName)
        If existingColumn.Index <> afterIndex + 1 Then
            existingColumn.Range.Cut
            lo.ListColumns(afterIndex + 1).Range.Insert Shift:=xlToRight
            Application.CutCopyMode = False
            Set existingColumn = lo.ListColumns(columnName)
        End If
        Set EnsureTableColumnAfter = existingColumn
    Else
        Set EnsureTableColumnAfter = lo.ListColumns.Add(afterIndex + 1)
        EnsureTableColumnAfter.Name = columnName
    End If
End Function

Private Function GetRouteResult( _
    ByVal homeAddress As String, _
    ByVal jobAddress As String, _
    ByVal azureMapsKey As String, _
    ByVal geocodeSheet As Worksheet, _
    ByVal routeSheet As Worksheet) As Variant

    Dim homeGeo As Variant
    Dim jobGeo As Variant
    Dim routeKey As String
    Dim cachedRoute As Variant
    Dim fetchedRoute As Variant
    Dim aerialMiles As Double

    homeGeo = GetGeocode(homeAddress, azureMapsKey, geocodeSheet)
    jobGeo = GetGeocode(jobAddress, azureMapsKey, geocodeSheet)
    aerialMiles = CalculateAerialMiles(CDbl(homeGeo(1)), CDbl(homeGeo(0)), CDbl(jobGeo(1)), CDbl(jobGeo(0)))

    routeKey = BuildRouteSignature(CStr(homeGeo(2)), CStr(jobGeo(2)))
    cachedRoute = ReadRouteCache(routeSheet, routeKey)

    If IsArray(cachedRoute) Then
        GetRouteResult = Array(CDbl(cachedRoute(0)), CDbl(cachedRoute(1)), aerialMiles)
    Else
        fetchedRoute = FetchRouteMatrix(azureMapsKey, CDbl(homeGeo(0)), CDbl(homeGeo(1)), CDbl(jobGeo(0)), CDbl(jobGeo(1)))
        WriteRouteCache routeSheet, routeKey, CStr(homeGeo(2)), CStr(jobGeo(2)), CDbl(fetchedRoute(0)), CDbl(fetchedRoute(1))
        GetRouteResult = Array(CDbl(fetchedRoute(0)), CDbl(fetchedRoute(1)), aerialMiles)
    End If
End Function

Private Function GetGeocode(ByVal addressText As String, ByVal azureMapsKey As String, ByVal cacheSheet As Worksheet) As Variant
    Dim normalizedKey As String
    Dim cachedGeo As Variant
    Dim responseText As String
    Dim url As String
    Dim longitudeText As String
    Dim latitudeText As String
    Dim longitudeValue As Double
    Dim latitudeValue As Double
    Dim formattedAddress As String

    normalizedKey = NormalizeAddress(addressText)
    cachedGeo = ReadGeocodeCache(cacheSheet, normalizedKey)

    If IsArray(cachedGeo) Then
        GetGeocode = cachedGeo
        Exit Function
    End If

    url = "https://atlas.microsoft.com/geocode?api-version=" & GEOCODE_API_VERSION & _
        "&top=1&query=" & UrlEncode(addressText) & _
        "&subscription-key=" & UrlEncode(azureMapsKey)

    responseText = HttpGet(url)

    If InStr(1, responseText, """features"":[]", vbTextCompare) > 0 Then
        Err.Raise vbObjectError + 3010, "GetGeocode", "No geocode result found for: " & addressText
    End If

    longitudeText = ExtractRegexValue(responseText, _
        """geometry""\s*:\s*\{\s*""type""\s*:\s*""Point""\s*,\s*""coordinates""\s*:\s*\[\s*([-0-9.Ee]+)\s*,")
    latitudeText = ExtractRegexValue(responseText, _
        """geometry""\s*:\s*\{\s*""type""\s*:\s*""Point""\s*,\s*""coordinates""\s*:\s*\[\s*[-0-9.Ee]+\s*,\s*([-0-9.Ee]+)\s*\]")
    If Len(longitudeText) = 0 Or Len(latitudeText) = 0 Then
        Err.Raise vbObjectError + 3011, "GetGeocode", "Azure geocode response did not contain coordinates for: " & addressText
    End If

    longitudeValue = ParseApiNumber(longitudeText)
    latitudeValue = ParseApiNumber(latitudeText)
    formattedAddress = JsonUnescape(ExtractRegexValue(responseText, """formattedAddress""\s*:\s*""([^""]+)"""))

    GetGeocode = Array(longitudeValue, latitudeValue, formattedAddress)
    WriteGeocodeCache cacheSheet, normalizedKey, addressText, longitudeValue, latitudeValue, formattedAddress
End Function

Private Function FetchRouteMatrix( _
    ByVal azureMapsKey As String, _
    ByVal homeLon As Double, _
    ByVal homeLat As Double, _
    ByVal jobLon As Double, _
    ByVal jobLat As Double) As Variant

    Dim url As String
    Dim body As String
    Dim responseText As String
    Dim distanceText As String
    Dim durationText As String
    Dim distanceMeters As Double
    Dim durationSeconds As Double
    Dim statusCode As Long

    url = "https://atlas.microsoft.com/route/matrix/sync/json?api-version=" & ROUTE_API_VERSION & _
        "&travelMode=car&subscription-key=" & UrlEncode(azureMapsKey)

    body = "{""origins"":{""type"":""MultiPoint"",""coordinates"":[[" & _
        FormatApiNumber(homeLon) & "," & FormatApiNumber(homeLat) & _
        "]]},""destinations"":{""type"":""MultiPoint"",""coordinates"":[[" & _
        FormatApiNumber(jobLon) & "," & FormatApiNumber(jobLat) & "]]}}"

    responseText = HttpPostJson(url, body)
    statusCode = CLng(Val(ExtractRegexValue(responseText, """statusCode""\s*:\s*(\d+)")))

    If statusCode <> 200 Then
        Err.Raise vbObjectError + 3020, "FetchRouteMatrix", "Azure route call failed with status " & statusCode
    End If

    distanceText = ExtractRegexValue(responseText, """lengthInMeters""\s*:\s*([-0-9.Ee]+)")
    durationText = ExtractRegexValue(responseText, """travelTimeInSeconds""\s*:\s*([-0-9.Ee]+)")

    If Len(distanceText) = 0 Or Len(durationText) = 0 Then
        Err.Raise vbObjectError + 3021, "FetchRouteMatrix", "Azure route response did not contain distance or duration."
    End If

    distanceMeters = ParseApiNumber(distanceText)
    durationSeconds = ParseApiNumber(durationText)

    FetchRouteMatrix = Array(distanceMeters, durationSeconds)
End Function

Private Function ParseApiNumber(ByVal valueText As String) As Double
    Dim normalizedText As String

    normalizedText = Trim$(valueText)
    If Len(normalizedText) = 0 Then
        Err.Raise vbObjectError + 3050, "ParseApiNumber", "Expected a numeric value from Azure Maps but received a blank value."
    End If

    normalizedText = Replace(normalizedText, ",", ".")
    ParseApiNumber = Val(normalizedText)
End Function

Private Function ReadGeocodeCache(ByVal ws As Worksheet, ByVal normalizedKey As String) As Variant
    Dim lastRow As Long
    Dim rowIndex As Long

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For rowIndex = 2 To lastRow
        If StrComp(CStr(ws.Cells(rowIndex, 1).Value), normalizedKey, vbTextCompare) = 0 Then
            ReadGeocodeCache = Array( _
                CDbl(ws.Cells(rowIndex, 3).Value), _
                CDbl(ws.Cells(rowIndex, 4).Value), _
                CStr(ws.Cells(rowIndex, 5).Value))
            Exit Function
        End If
    Next rowIndex
End Function

Private Sub WriteGeocodeCache( _
    ByVal ws As Worksheet, _
    ByVal normalizedKey As String, _
    ByVal sourceAddress As String, _
    ByVal longitudeValue As Double, _
    ByVal latitudeValue As Double, _
    ByVal formattedAddress As String)

    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ws.Cells(nextRow, 1).Value = normalizedKey
    ws.Cells(nextRow, 2).Value = sourceAddress
    ws.Cells(nextRow, 3).Value = longitudeValue
    ws.Cells(nextRow, 4).Value = latitudeValue
    ws.Cells(nextRow, 5).Value = formattedAddress
    ws.Cells(nextRow, 6).Value = Now
End Sub

Private Function ReadRouteCache(ByVal ws As Worksheet, ByVal routeKey As String) As Variant
    Dim lastRow As Long
    Dim rowIndex As Long

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For rowIndex = 2 To lastRow
        If StrComp(CStr(ws.Cells(rowIndex, 1).Value), routeKey, vbTextCompare) = 0 Then
            ReadRouteCache = Array( _
                CDbl(ws.Cells(rowIndex, 4).Value), _
                CDbl(ws.Cells(rowIndex, 5).Value))
            Exit Function
        End If
    Next rowIndex
End Function

Private Sub WriteRouteCache( _
    ByVal ws As Worksheet, _
    ByVal routeKey As String, _
    ByVal homeAddress As String, _
    ByVal jobAddress As String, _
    ByVal distanceMeters As Double, _
    ByVal durationSeconds As Double)

    Dim nextRow As Long
    nextRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ws.Cells(nextRow, 1).Value = routeKey
    ws.Cells(nextRow, 2).Value = homeAddress
    ws.Cells(nextRow, 3).Value = jobAddress
    ws.Cells(nextRow, 4).Value = distanceMeters
    ws.Cells(nextRow, 5).Value = durationSeconds
    ws.Cells(nextRow, 6).Value = Now
End Sub

Private Function EnsureGeocodeCacheSheet() As Worksheet
    Dim targetWorkbook As Workbook
    Dim ws As Worksheet

    Set targetWorkbook = GetTargetWorkbook()
    If targetWorkbook Is Nothing Then Exit Function

    On Error Resume Next
    Set ws = targetWorkbook.Worksheets(GEOCODE_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = targetWorkbook.Worksheets.Add(After:=targetWorkbook.Worksheets(targetWorkbook.Worksheets.Count))
        ws.Name = GEOCODE_SHEET_NAME
        ws.Range("A1:F1").Value = Array("Address Key", "Source Address", "Longitude", "Latitude", "Formatted Address", "Cached At")
    End If

    ws.Visible = xlSheetVeryHidden
    Set EnsureGeocodeCacheSheet = ws
End Function

Private Function EnsureRouteCacheSheet() As Worksheet
    Dim targetWorkbook As Workbook
    Dim ws As Worksheet

    Set targetWorkbook = GetTargetWorkbook()
    If targetWorkbook Is Nothing Then Exit Function

    On Error Resume Next
    Set ws = targetWorkbook.Worksheets(ROUTE_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = targetWorkbook.Worksheets.Add(After:=targetWorkbook.Worksheets(targetWorkbook.Worksheets.Count))
        ws.Name = ROUTE_SHEET_NAME
        ws.Range("A1:F1").Value = Array("Route Key", "Home Address", "Job Site Address", "Distance Meters", "Duration Seconds", "Cached At")
    End If

    ws.Visible = xlSheetVeryHidden
    Set EnsureRouteCacheSheet = ws
End Function

Private Sub EnsureConfigSheet()
    Dim targetWorkbook As Workbook
    Dim ws As Worksheet

    Set targetWorkbook = GetTargetWorkbook()
    If targetWorkbook Is Nothing Then Exit Sub

    On Error Resume Next
    Set ws = targetWorkbook.Worksheets(CONFIG_SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = targetWorkbook.Worksheets.Add(Before:=targetWorkbook.Worksheets(1))
        ws.Name = CONFIG_SHEET_NAME
        ws.Range("A1").Value = "Azure Maps Key"
        ws.Range("A2").Value = "Set environment variable AZURE_MAPS_KEY or paste the key into B1."
    End If

    ws.Visible = xlSheetVisible
End Sub

Private Function GetAzureMapsKey() As String
    Dim targetWorkbook As Workbook
    Dim ws As Worksheet

    Set targetWorkbook = GetTargetWorkbook()
    If targetWorkbook Is Nothing Then Exit Function

    GetAzureMapsKey = Trim$(Environ$("AZURE_MAPS_KEY"))
    If Len(GetAzureMapsKey) > 0 Then Exit Function

    On Error Resume Next
    Set ws = targetWorkbook.Worksheets(CONFIG_SHEET_NAME)
    On Error GoTo 0

    If Not ws Is Nothing Then
        GetAzureMapsKey = Trim$(CStr(ws.Range("B1").Value))
    End If
End Function

Private Function BuildRouteSignature(ByVal homeText As String, ByVal jobText As String) As String
    BuildRouteSignature = NormalizeAddress(homeText) & " => " & NormalizeAddress(jobText)
End Function

Private Function NormalizeAddress(ByVal valueText As String) As String
    Dim cleanedText As String

    cleanedText = LCase$(Trim$(valueText))
    cleanedText = Replace(cleanedText, vbCr, " ")
    cleanedText = Replace(cleanedText, vbLf, " ")
    cleanedText = Replace(cleanedText, vbTab, " ")

    Do While InStr(cleanedText, "  ") > 0
        cleanedText = Replace(cleanedText, "  ", " ")
    Loop

    NormalizeAddress = cleanedText
End Function

Private Function HttpGet(ByVal url As String) As String
    Dim request As Object

    Set request = CreateObject("MSXML2.XMLHTTP.6.0")
    request.Open "GET", url, False
    request.setRequestHeader "Accept", "application/json"
    request.send

    If request.Status < 200 Or request.Status >= 300 Then
        Err.Raise vbObjectError + 3030, "HttpGet", "HTTP GET failed (" & request.Status & "): " & request.responseText
    End If

    HttpGet = request.responseText
End Function

Private Function HttpPostJson(ByVal url As String, ByVal body As String) As String
    Dim request As Object

    Set request = CreateObject("MSXML2.XMLHTTP.6.0")
    request.Open "POST", url, False
    request.setRequestHeader "Accept", "application/json"
    request.setRequestHeader "Content-Type", "application/json"
    request.send body

    If request.Status < 200 Or request.Status >= 300 Then
        Err.Raise vbObjectError + 3031, "HttpPostJson", "HTTP POST failed (" & request.Status & "): " & request.responseText
    End If

    HttpPostJson = request.responseText
End Function

Private Function ExtractRegexValue(ByVal sourceText As String, ByVal patternText As String) As String
    Dim regex As Object
    Dim matches As Object

    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = False
    regex.IgnoreCase = True
    regex.MultiLine = True
    regex.Pattern = patternText

    Set matches = regex.Execute(sourceText)
    If matches.Count = 0 Then
        Err.Raise vbObjectError + 3040, "ExtractRegexValue", "Could not parse Azure Maps response."
    End If

    ExtractRegexValue = matches(0).SubMatches(0)
End Function

Private Function JsonUnescape(ByVal valueText As String) As String
    JsonUnescape = Replace(valueText, "\/", "/")
    JsonUnescape = Replace(JsonUnescape, "\""", """")
    JsonUnescape = Replace(JsonUnescape, "\\", "\")
End Function

Private Function UrlEncode(ByVal valueText As String) As String
    Dim index As Long
    Dim charCode As Long
    Dim resultText As String
    Dim currentChar As String

    For index = 1 To Len(valueText)
        currentChar = Mid$(valueText, index, 1)
        charCode = AscW(currentChar)

        Select Case charCode
            Case 48 To 57, 65 To 90, 97 To 122
                resultText = resultText & currentChar
            Case 45, 46, 95, 126
                resultText = resultText & currentChar
            Case 32
                resultText = resultText & "%20"
            Case Else
                resultText = resultText & "%" & Right$("0" & Hex$(charCode), 2)
        End Select
    Next index

    UrlEncode = resultText
End Function

Private Function FormatApiNumber(ByVal numericValue As Double) As String
    FormatApiNumber = Replace(Format$(numericValue, "0.###############"), ",", ".")
End Function

Private Function HasValue(ByVal candidate As Variant) As Boolean
    If IsError(candidate) Then Exit Function
    HasValue = Len(Trim$(CStr(candidate))) > 0
End Function

Private Function CalculateAerialMiles( _
    ByVal startLat As Double, _
    ByVal startLon As Double, _
    ByVal endLat As Double, _
    ByVal endLon As Double) As Double

    Const EARTH_RADIUS_MILES As Double = 3958.7613
    Dim lat1 As Double
    Dim lon1 As Double
    Dim lat2 As Double
    Dim lon2 As Double
    Dim deltaLat As Double
    Dim deltaLon As Double
    Dim a As Double
    Dim c As Double
    Dim safeA As Double

    lat1 = DegreesToRadians(startLat)
    lon1 = DegreesToRadians(startLon)
    lat2 = DegreesToRadians(endLat)
    lon2 = DegreesToRadians(endLon)

    deltaLat = lat2 - lat1
    deltaLon = lon2 - lon1

    a = Sin(deltaLat / 2#) * Sin(deltaLat / 2#) + _
        Cos(lat1) * Cos(lat2) * Sin(deltaLon / 2#) * Sin(deltaLon / 2#)

    ' Clamp for floating-point safety, then use Asin to avoid Atan2 argument-order issues in Excel/VBA.
    safeA = a
    If safeA < 0# Then safeA = 0#
    If safeA > 1# Then safeA = 1#

    c = 2# * WorksheetFunction.Asin(Sqr(safeA))

    CalculateAerialMiles = EARTH_RADIUS_MILES * c
End Function

Private Function DegreesToRadians(ByVal degreesValue As Double) As Double
    DegreesToRadians = degreesValue * 3.14159265358979# / 180#
End Function
