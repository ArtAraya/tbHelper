VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "colHistoryLogItems"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6", "Yes"
Attribute VB_Ext_KEY = "Collection", "clsHistoryLogItem"
Attribute VB_Ext_KEY = "Member0", "clsHistoryLogItem"
Attribute VB_Ext_KEY = "Top_Level", "Yes"

'local variable to hold collection
Private _logLines() As String
Private _logLineCLI As clsChangeLogItem
Private _historyLogDatesArray() As String
Private _historyLogCol As Collection
Private _logFileLoaded As Boolean
Private _tBVersions As Scripting.Dictionary

Public Property Get HistoryLogDates() As Variant
    HistoryLogDates = _historyLogDatesArray()
End Property

Public Property Get tBVersions() As Scripting.Dictionary
    Set tBVersions = _tBVersions
End Property

Public Function Add(hli As clsHistoryLogItem, Optional sKey As String) As clsHistoryLogItem
    
    'set the properties passed into the method
    If Len(sKey) = 0 Then
        _historyLogCol.Add hli
    Else
        _historyLogCol.Add hli, sKey
    End If

    'return the object created
    Set Add = hli
    Set hli = Nothing

End Function

Public Property Get Item(vntIndexKey As Variant) As clsHistoryLogItem
Attribute Item.VB_UserMemId = 0
    'used when referencing an element in the collection
    'vntIndexKey contains either the Index or Key to the collection,
    'this is why it is declared as a Variant
    'Syntax: Set foo = x.Item(xyz) or Set foo = x.Item(5)
  Set Item = _historyLogCol(vntIndexKey)
End Property

Public Property Get Count() As Long
    'used when retrieving the number of elements in the
    'collection. Syntax: Debug.Print x.Count
    Count = _historyLogCol.Count
End Property

Public Sub Remove(vntIndexKey As Variant)
    'used when removing an element from the collection
    'vntIndexKey contains either the Index or Key, which is why
    'it is declared as a Variant
    'Syntax: x.Remove(xyz)

    _historyLogCol.Remove vntIndexKey
End Sub

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    'this property allows you to enumerate
    'this collection with the For...Each syntax
    Set NewEnum = _historyLogCol.[_NewEnum]
End Property


Private Sub Class_Initialize()
    'creates the collection when this class is created
    Set _historyLogCol = New Collection
    Set _logLineCLI = New clsChangeLogItem
    Set [_tBVersions] = New Scripting.Dictionary
End Sub

Private Sub Class_Terminate()
    'destroys collection when this class is terminated

    Set _historyLogCol = Nothing
    Set _logLineCLI = Nothing
    
End Sub

Public Function LoadLog() As Boolean
    
    On Error GoTo LoadFailed
    
    Dim LogFileContents As String = fsoFileRead(App.Path & "\log.txt")
    If LogFileContents = "Failed fsoFileRead" Then
        Return False
    End If
    
    Dim LogLines() As String
    Dim LogLine As String
    Dim LogDateTime As String
    Dim lastDateRead As String = ""
    Dim tbVersion As String
    Dim logMessage As String
    Dim historyLogItem As clsHistoryLogItem
    Dim lastItem As clsHistoryLogItem
    Dim uniqueLogDateCount As Integer = -1
    Dim lineDate As String
        
    Set _historyLogCol = New Collection
    Set _tBVersions = New Scripting.Dictionary
    Erase _historyLogDatesArray
    
    LogLines = Split(LogFileContents, vbCrLf)
    
    For Each LogLine In LogLines
        
        If Len(LogLine) = 0 Then GoTo NextLogLine
        
        LogDateTime = LogLineDateTime(LogLine)
        If Len(LogDateTime) = 0 Then
            ' A wrapped changelog note can land on its own line with no date.
            If Not lastItem Is Nothing Then
                If lastItem.LogCLI.tBVersion = 0 Then
                    lastItem.LogMessage = Trim$(lastItem.LogMessage & " " & LogLine)
                Else
                    lastItem.LogCLI.Notes = Trim$(lastItem.LogCLI.Notes & " " & LogLine)
                End If
            End If
            GoTo NextLogLine
        End If
        
        Set historyLogItem = New clsHistoryLogItem
        historyLogItem.LogCLI = New clsChangeLogItem
        
        tbVersion = Mid(LogLine, 23, 4)
        lineDate = Format(CDate(LogDateTime), "MM/dd/yy")
        
        If lastDateRead <> lineDate Then
            If Len(lastDateRead) > 0 Then
                uniqueLogDateCount = uniqueLogDateCount + 1
                ReDim Preserve _historyLogDatesArray(uniqueLogDateCount)
                _historyLogDatesArray(uniqueLogDateCount) = lastDateRead
            End If
            lastDateRead = lineDate
        End If
        
        ' if this character position is empy then skip the line
        If Mid(LogLine, 23, 1) <> " " Then

            If Val(tbVersion) = 0 Then
                logMessage = Mid(LogLine, 25)
                                
                historyLogItem.LogDateTime = LogDateTime
                historyLogItem.LogMessage = logMessage
                historyLogItem.LogCLI.tBVersion = 0
                historyLogItem.LogCLI.Type = ""
                historyLogItem.LogCLI.Notes = ""
                                
            Else
                If Not _tBVersions.Exists(tbVersion) Then _tBVersions.Add tbVersion, tbVersion

                Dim typePosition As Integer = InStr(LogLine, " - ") + 3
                historyLogItem.LogCLI.tBVersion = CInt(Val(tbVersion))
                historyLogItem.LogCLI.Type = Trim(Mid(LogLine, typePosition, 11))
                historyLogItem.LogCLI.Notes = Mid(LogLine, typePosition + 13)
                historyLogItem.LogMessage = ""
                historyLogItem.LogDateTime = LogDateTime
                
            End If
            
            Set lastItem = historyLogItem
            Me.Add historyLogItem
        End If
                
        Set historyLogItem = Nothing
NextLogLine:
    Next LogLine
    
    If Len(lastDateRead) > 0 Then
        uniqueLogDateCount = uniqueLogDateCount + 1
        ReDim Preserve _historyLogDatesArray(uniqueLogDateCount)
        _historyLogDatesArray(uniqueLogDateCount) = lastDateRead
    End If
    
    LoadLog = True
    Exit Function
    
LoadFailed:
    LoadLog = False
    
End Function

Public Function SearchLog() As Boolean
    
    On Error GoTo SearchFailed
    
    ' this finds each version of twinBASIC change logs that has been processed locally
    ' and is found in the tBHelper log file. Do this because the user could have cleared the log at anytime
    Dim LogFileContents As String = fsoFileRead(App.Path & "\log.txt")
    If LogFileContents = "Failed fsoFileRead" Then
        Return False
    End If
    
    Dim LogLines() As String
    Dim LogLine As String
    Dim tbVersion As String
    Dim historyLogItem As clsHistoryLogItem
        
    Set _historyLogCol = New Collection
    Set _tBVersions = New Scripting.Dictionary
    
    LogLines = Split(LogFileContents, vbCrLf)
    
    For Each LogLine In LogLines
        
        If Len(LogLine) = 0 Then GoTo NextSearchLine
        If Len(LogLineDateTime(LogLine)) = 0 Then GoTo NextSearchLine
        
        Set historyLogItem = New clsHistoryLogItem
        historyLogItem.LogCLI = New clsChangeLogItem
        
        tbVersion = Mid(LogLine, 23, 4)
        
        If Mid(LogLine, 23, 1) <> " " Then

            If Val(tbVersion) > 0 Then
                historyLogItem.LogMessage = "SearchLog"
                
                If Not _tBVersions.Exists(Val(tbVersion)) Then _tBVersions.Add Val(tbVersion), Val(tbVersion)

                Dim typePosition As Integer = InStr(LogLine, " - ") + 3
                historyLogItem.LogCLI.tBVersion = CInt(Val(tbVersion))
                historyLogItem.LogCLI.Type = Trim(Mid(LogLine, typePosition, 10))
                historyLogItem.LogCLI.Notes = Mid(LogLine, typePosition + 13)
                
                Me.Add historyLogItem
            End If
            
        End If
                
        Set historyLogItem = Nothing
NextSearchLine:
    Next LogLine
    
    SearchLog = (_tBVersions.Count > 0)
    Exit Function
    
SearchFailed:
    SearchLog = False
    
End Function

Private Function LogLineDateTime(ByVal LogLine As String) As String

    Dim candidate As String
    
    If Len(LogLine) < 20 Then Exit Function
    candidate = Left$(LogLine, 20)
    If IsDate(candidate) Then LogLineDateTime = candidate

End Function
