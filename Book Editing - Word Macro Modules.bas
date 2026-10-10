
Sub RemoveHighlightAndFormattingRevisions()
    Dim rng As Range
    Set rng = Selection.Range

    ' Turn off highlight
    rng.HighlightColorIndex = wdNoHighlight

    ' Remove tracked formatting changes within the selection
    Dim rev As Revision
    For Each rev In rng.Revisions
        If rev.Type = wdRevisionProperty Or rev.Type = wdRevisionFormatChange Then
            rev.Accept
        End If
    Next rev
End Sub

Sub FindComment()
    Dim cmt As Comment
    Dim searchText As String
    searchText = "STATS ADJUST"
    
    For Each cmt In ActiveDocument.Comments
        If InStr(1, cmt.Range.Text, searchText, vbTextCompare) > 0 Then
            cmt.Reference.Select
            Exit Sub
        End If
    Next cmt
    
    MsgBox "'STATS ADJUST' not found in any comments.", vbExclamation
End Sub


Sub FindHighlightedText()
    ' Clear any existing find formatting
    Selection.Find.ClearFormatting
    
    ' Set the find formatting to highlighted text
    Selection.Find.Highlight = True
    
    ' Set search parameters
    With Selection.Find
        .Text = "" ' empty search field
        .Forward = True
        .Wrap = wdFindContinue
        .Format = True
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = False
    End With
    
    ' Execute the find
    Selection.Find.Execute
End Sub

'count sum of total number of highlights
Sub CountHighlights()
    Dim r As Range
    Dim count As Long
    
    count = 0
    For Each r In ActiveDocument.StoryRanges
        Do
            With r.Find
                .ClearFormatting
                .Highlight = True
                .Text = ""
                .Replacement.Text = ""
                .Forward = True
                .Wrap = wdFindStop
                If .Execute Then
                    count = count + 1
                    r.Collapse wdCollapseEnd
                Else
                    Exit Do
                End If
            End With
        Loop
        Set r = r.NextStoryRange
    Next
    
    MsgBox "Number of highlighted items: " & count
End Sub

'count number of highlights by color
Sub CountHighlightInstancesByColor()
    Dim r As Range
    Dim colorCounts As Object
    Dim colorName As String
    Dim findRange As Range
    
    Set colorCounts = CreateObject("Scripting.Dictionary")
    
    Set findRange = ActiveDocument.Content
    With findRange.Find
        .ClearFormatting
        .Highlight = True
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
        
        Do While .Execute
            ' Each execution moves r to the highlight
            Set r = findRange.Duplicate
            colorName = ColorIndexName(r.HighlightColorIndex)
            
            If colorCounts.Exists(colorName) Then
                colorCounts(colorName) = colorCounts(colorName) + 1
            Else
                colorCounts.Add colorName, 1
            End If
            
            ' Collapse to continue after this highlight
            findRange.Collapse wdCollapseEnd
        Loop
    End With
    
    ' Build result
    Dim msg As String, key As Variant
    msg = "Highlight instances by color:" & vbCrLf
    For Each key In colorCounts.Keys
        msg = msg & key & ": " & colorCounts(key) & vbCrLf
    Next
    
    MsgBox msg
   
   
End Sub


'Find the next highlight, based on a specific color
Sub FindNextSpecificHighlight()
    Dim targetColor As WdColorIndex
    Dim r As Range
    
    ' ?? Change this to the color you want to search
    targetColor = wdTurquoise
    
    Set r = Selection.Range
    r.Collapse wdCollapseEnd
    
    With r.Find
        .ClearFormatting
        .Highlight = True
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
        
        Do While .Execute
            If r.HighlightColorIndex = targetColor Then
                r.Select
                Exit Sub
            End If
            r.Collapse wdCollapseEnd
        Loop
    End With
    
    MsgBox "No more highlights of this color were found."
End Sub


Function ColorIndexName(ci As WdColorIndex) As String
    Select Case ci
        Case wdYellow: ColorIndexName = "Yellow"
        Case wdBrightGreen: ColorIndexName = "Bright Green"
        Case wdTurquoise: ColorIndexName = "Turquoise"
        Case wdPink: ColorIndexName = "Pink"
        Case wdBlue: ColorIndexName = "Blue"
        Case wdRed: ColorIndexName = "Red"
        Case wdDarkBlue: ColorIndexName = "Dark Blue"
        Case wdTeal: ColorIndexName = "Teal"
        Case wdGreen: ColorIndexName = "Green"
        Case wdViolet: ColorIndexName = "Violet"
        Case wdDarkRed: ColorIndexName = "Dark Red"
        Case wdDarkYellow: ColorIndexName = "Dark Yellow"
        Case wdGray50: ColorIndexName = "Gray 50%"
        Case wdGray25: ColorIndexName = "Gray 25%"
        Case Else: ColorIndexName = "Other (" & ci & ")"
    End Select
End Function

Sub FindNext_Yellow()
    Dim r As Range
    Set r = Selection.Range
    r.Collapse wdCollapseEnd
    
    With r.Find
        .ClearFormatting: .Highlight = True: .Forward = True: .Wrap = wdFindStop

        Do While .Execute
            If r.HighlightColorIndex = wdYellow Then
                r.Select
                Exit Sub
            End If
            r.Collapse wdCollapseEnd
        Loop
    End With
    
    MsgBox "No more highlights of this color were found."
End Sub

Sub FindNext_BrightGreen()
    Dim r As Range
    Set r = Selection.Range
    r.Collapse wdCollapseEnd
    
    With r.Find
        .ClearFormatting: .Highlight = True: .Forward = True: .Wrap = wdFindStop

        Do While .Execute
            If r.HighlightColorIndex = wdBrightGreen Then
                r.Select
                Exit Sub
            End If
            r.Collapse wdCollapseEnd
        Loop
    End With
    
    MsgBox "No more highlights of this color were found."
End Sub

''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

Sub FindNextHighlightAdvanced()
    Dim r As Range, c As Variant, mode As Integer
    Dim targetColors As Variant, matchFound As Boolean
    
    ' ================================================
    ' Modes:
    ' 1 = Search all highlights
    ' 2 = Search specific color
    ' 3 = Search all BUT a specific color
    ' 4 = Search a group of colors
    ' 5 = Skip a group of colors
    ' 6 = Search "non-standard" colors (not common Word presets)
    ' ================================================
    mode = 2
    
    ' ?? Define your target colors when needed
    ' For mode 2: one color
    ' For mode 3: one color to exclude
    ' For mode 4: group of colors
    targetColors = Array(wdDarkYellow)   ' example group
    
    'wdDarkBlue wdBlue wdTurquoise
    
    ' ================================================
    
    Set r = Selection.Range
    r.Collapse wdCollapseEnd
    matchFound = False
    
    With r.Find
        .ClearFormatting
        .Highlight = True
        .Text = ""
        .Forward = True
        .Wrap = wdFindStop
        
        Do While .Execute
            Select Case mode
                Case 1 ' All highlights
                    matchFound = True
                
                Case 2 ' Specific color
                    If r.HighlightColorIndex = targetColors(0) Then matchFound = True
                
                Case 3 ' All BUT specific color
                    If r.HighlightColorIndex <> targetColors(0) Then matchFound = True
                
                Case 4 ' Group of colors
                    For Each c In targetColors
                        If r.HighlightColorIndex = c Then
                            matchFound = True
                            Exit For
                        End If
                    Next
                
                Case 6 ' Non-standard highlight colors
                    Select Case r.HighlightColorIndex
                        Case wdYellow, wdBrightGreen, wdTurquoise, wdPink, wdBlue, wdRed, wdDarkBlue, wdTeal, wdGreen, wdViolet, wdDarkRed, wdDarkYellow, wdGray50, wdGray25
                            ' Standard colors ? skip
                        Case Else
                            If r.HighlightColorIndex <> wdNoHighlight Then
                                matchFound = True
                            End If
                    End Select
            End Select
            
            If matchFound Then
                r.Select
                Exit Sub
            End If
            
            ' Keep searching
            r.Collapse wdCollapseEnd
        Loop
    End With
    
    MsgBox "No more matches found for this highlight mode."
End Sub



Sub FindHighlightedText_SkipColors()
    Dim rng As Range
    Dim skipColors As Variant
    Dim i As Long
    
    ' Define which highlight colors to skip
    'skipColors = Array(wdBlue) ' add more if needed
    skipColors = Array() ' add more if needed
    
    Set rng = Selection.Range
    rng.Find.ClearFormatting
    rng.Find.Highlight = True
    
    With rng.Find
        .Text = ""
        .Forward = True
        .Wrap = wdFindContinue
        .Format = True
    End With
    
    Do While rng.Find.Execute
        Dim skip As Boolean
        skip = False
        
        ' Check if highlight color should be skipped
        For i = LBound(skipColors) To UBound(skipColors)
            If rng.HighlightColorIndex = skipColors(i) Then
                skip = True
                Exit For
            End If
        Next i
        
        If Not skip Then
            rng.Select
            Exit Sub ' stop at first non-skipped highlight
        End If
    Loop
End Sub


''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

Option Explicit

Dim lastPos As Long   ' remembers where we left off

Sub FindSpecialNumber()
    Dim r As Range
    Dim i As Long
    Dim forbiddenStats As Variant
    Dim textBefore As String, textAfter As String
    Dim num As String
    
    ' list of stat names (case-insensitive)
    forbiddenStats = Array("Strength", "Agility", "Endurance", "Intelligence", _
                           "Wisdom", "Dexterity", "Perception", "Toughness", _
                           "Vitality", "Fate", "Free")
    
    Set r = ActiveDocument.Range
    
    ' start from after last match
    If lastPos > 0 And lastPos < ActiveDocument.Content.End Then
        r.Start = lastPos
    End If
    
    ' look for each digit 1-10
    With r.Find
        .ClearFormatting
        .Text = "<[1-9]>"     ' single digit first
        .MatchWildcards = True
        Do While .Execute
            num = r.Text
            ' check if it's 10
            If Mid(r.Text & r.Next(1).Text, 1, 2) = "10" Then
                r.End = r.End + 1
                num = "10"
            End If
            
            ' check text before and after
            textBefore = Trim(RTrim(r.Duplicate.MoveStartUntil(" ", wdBackward, 10).Text))
            textAfter = Trim(RTrim(r.Duplicate.MoveEndUntil(" ", wdForward, 20).Text))
            
            ' reject if preceded by colon
            If InStrRev(textBefore, ":") = Len(textBefore) Then GoTo ContinueLoop
            
            ' reject if preceded by "level"
            If LCase$(Right$(textBefore, 5)) = "level" Then GoTo ContinueLoop
            
            ' reject if followed by forbidden stat
            For i = LBound(forbiddenStats) To UBound(forbiddenStats)
                If LCase$(Left$(textAfter, Len(forbiddenStats(i)))) = LCase$(forbiddenStats(i)) Then
                    GoTo ContinueLoop
                End If
            Next i
            
            ' got a good match ? select it and stop
            r.Select
            lastPos = r.End
            Exit Sub
            
ContinueLoop:
            r.Collapse wdCollapseEnd
        Loop
    End With
    
    ' if nothing found, reset position
    lastPos = 0
    MsgBox "No more matches found."
End Sub

'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

Sub HighlightText_Yellow()   'Yellow - General Edits
    Selection.Range.HighlightColorIndex = wdYellow
End Sub

Sub HighlightText_BrightGreen()   'BrightGreen - Reading Bookmark
    Selection.Range.HighlightColorIndex = wdBrightGreen
End Sub

Sub HighlightText_Red()   'Red - word echo
    Selection.Range.HighlightColorIndex = wdRed
End Sub

Sub HighlightText_Green()   'Green - punctuation check
    Selection.Range.HighlightColorIndex = wdGreen
End Sub

Sub HighlightText_Turquoise()   'Turquoise - Continuity error/check
    Selection.Range.HighlightColorIndex = wdTurquoise
End Sub

Sub HighlightText_Pink()
    Selection.Range.HighlightColorIndex = wdPink
End Sub

Sub HighlightText_Blue()
    Selection.Range.HighlightColorIndex = wdBlue
End Sub

Sub HighlightText_DarkBlue()
    Selection.Range.HighlightColorIndex = wdDarkBlue
End Sub

Sub HighlightText_Teal()
    Selection.Range.HighlightColorIndex = wdTeal
End Sub

Sub HighlightText_Violet()
    Selection.Range.HighlightColorIndex = wdViolet
End Sub

Sub HighlightText_DarkRed()
    Selection.Range.HighlightColorIndex = wdDarkRed
End Sub

Sub HighlightText_DarkYellow()
    Selection.Range.HighlightColorIndex = wdDarkYellow
End Sub

Sub HighlightText_Gray50()
    Selection.Range.HighlightColorIndex = wdGray50
End Sub

Sub HighlightText_Gray25()
    Selection.Range.HighlightColorIndex = wdGray25
End Sub


