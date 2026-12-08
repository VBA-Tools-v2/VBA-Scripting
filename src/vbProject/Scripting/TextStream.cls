VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "TextStream"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
''
' TextStream | STATUS: In Development.
' (c) RadiusCore Ltd - https://radiuscore.co.nz/
'
' Facilitates sequential access to file.
'
' Native VBA implementation of `Scripting.TextStream`.
' https://docs.microsoft.com/en-us/office/vba/language/reference/user-interface-help/textstream-object
'
' @module TextStream
' @author Andrew Pullon | andrew.pullon@pkfh.co.nz | andrewcpullon@gmail.com
' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '
' RubberDuck Annotations
' https://rubberduckvba.com/ | https://github.com/rubberduck-vba/Rubberduck/
'
'@folder Scripting
'@ignoremodule ProcedureNotUsed
'' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '
Option Explicit

' --------------------------------------------- '
' Windows API Headers
' --------------------------------------------- '

#If Mac Then
    Private Declare PtrSafe Function ByteCopyMemory Lib "/usr/lib/libc++.dylib" Alias "memmove" (ByRef Dest As Any, ByRef Source As Any, ByVal Length As Long) As LongPtr
#ElseIf Not UseScriptingTextStreamIfAvailable Then
    Private Declare PtrSafe Sub ByteCopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Dest As Any, ByRef Source As Any, ByVal Length As Long)
#End If

' --------------------------------------------- '
' Constants and Private Variables
' --------------------------------------------- '

#Const UseScriptingTextStreamIfAvailable = False

#If Mac Or Not UseScriptingTextStreamIfAvailable Then

Private Type TTextStream
    FileID As Long
    Mode As IOMode
    Format As Tristate
    FileLines() As Variant
    LineNo As Long
    ColumnNo As Long
End Type

#Else

Private Type TTextStream
    TextStream As Object ' Scripting.TextStream
End Type

#End If

Private This As TTextStream

' --------------------------------------------- '
' Properties
' --------------------------------------------- '

''
' Read-only property that returns True if the file pointer immediately precedes the end-of-line marker in a TextStream file; False if it does not.
'
' @property AtEndOfLine
' @type {Boolean}
''
Public Property Get AtEndOfLine() As Boolean
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If Not This.Mode = ForReading Then Err.Raise 54, , "Bad file mode"
    If StrPtr(This.FileLines(This.LineNo)) = 0 Then
        AtEndOfLine = True
    ElseIf This.ColumnNo > UBound(This.FileLines(This.LineNo)) Then
        AtEndOfLine = True
    Else
        AtEndOfLine = (This.FileLines(This.LineNo)(This.ColumnNo) = 10 Or This.FileLines(This.LineNo)(This.ColumnNo) = 13)
    End If
#Else
    AtEndOfLine = This.TextStream.AtEndOfLine
#End If
End Property

''
' Read-only property that returns True if the file pointer is at the end of a TextStream file; False if it is not.
'
' @property AtEndOfStream
' @type {Boolean}
''
Public Property Get AtEndOfStream() As Boolean
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If Not This.Mode = ForReading Then Err.Raise 54, , "Bad file mode"
    AtEndOfStream = (This.LineNo = UBound(This.FileLines) And AtEndOfLine)
#Else
    AtEndOfStream = This.TextStream.AtEndOfStream
#End If
End Property

''
' Read-only property that returns the column number of the current character position in a TextStream file.
'
' @property Column
' @type {Long}
''
Public Property Get Column() As Long
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    
    Select Case This.Format
    Case Tristate.TristateTrue
        Column = Application.WorksheetFunction.RoundUp(This.ColumnNo / 2, 0)
    Case Tristate.TristateUtf8
        Dim txt_Long As Long
        Dim txt_Byte As Byte
        Column = 1
        For txt_Long = 1 To This.ColumnNo - 1
            txt_Byte = This.FileLines(This.LineNo)(txt_Long)
            If txt_Byte < 128 Or txt_Byte > 191 Then Column = Column + 1 ' Not a continuation byte (128-191): starts a character.
        Next txt_Long
    Case Else
        Column = This.ColumnNo
    End Select
#Else
    Column = This.TextStream.Column
#End If
End Property

''
' Read-only property that returns the current line number in a TextStream file.
'
' @property Line
' @type {Long}
''
Public Property Get Line() As Long
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    Line = This.LineNo
#Else
    Line = This.TextStream.Line
#End If
End Property

' ============================================= '
' Public Methods
' ============================================= '

''
' VBA implementation of TextStream `Close` method.
' https://docs.microsoft.com/en-us/office/vba/language/reference/user-interface-help/close-method-textstream-object
'
' Closes an open TextStream file.
'
' @method CloseFile
''
Public Sub CloseFile()
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If Not This.FileID = -1 Then
        Close This.FileID
        This.FileID = -1
    End If
#Else
    If Not This.TextStream Is Nothing Then This.TextStream.Close
#End If
End Sub

''
' VBA implementation of TextStream `Read` method.
' https://docs.microsoft.com/en-us/office/vba/language/reference/user-interface-help/read-method
'
' Reads a specified number of characters from a TextStream file and returns the resulting string.
'
' @method Read
' @param {Long} Characters | Number of characters that you want to read from the file.
' @return {String}
''
Public Function Read(ByVal Characters As Long) As String
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If Not This.Mode = ForReading Then Err.Raise 54, , "Bad file mode"
    If Me.AtEndOfStream Then Err.Raise 62, , "Input past end of file"
    
    Dim txt_CharsToRead As Long
    Dim txt_CharsRead As Long
    Dim txt_Read() As Byte
    Dim txt_Long As Long
    
    Select Case This.Format
    Case Tristate.TristateUtf8
        ' Variable width (1-4 bytes per character): walk the bytes character by character.
        txt_Read = txtstr_AdvanceUtf8(Characters)
        Read = txtstr_ByteArrayToString(txt_Read)
    Case Else
        ' Fixed width (ANSI: 1 byte, UTF-16: 2 bytes per character).
        txt_CharsToRead = Characters * VBA.IIf(This.Format = TristateTrue, 2, 1)
        
        ReDim txt_Read(1 To txt_CharsToRead)
        txt_CharsRead = 0
        Do Until txt_CharsRead = txt_CharsToRead
            ' Read characters from current line.
            For txt_Long = This.ColumnNo To UBound(This.FileLines(This.LineNo))
                txt_Read(txt_CharsRead + 1) = This.FileLines(This.LineNo)(txt_Long)
                txt_CharsRead = txt_CharsRead + 1
                If txt_CharsRead = txt_CharsToRead Then Exit For
            Next txt_Long
            ' Update column number, then move to next line if at the end.
            This.ColumnNo = txt_Long + 1
            If AtEndOfStream Then: This.ColumnNo = This.ColumnNo - 1: Exit Do
            If This.ColumnNo > UBound(This.FileLines(This.LineNo)) Then Me.SkipLine
        Loop
        Read = VBA.Replace(txtstr_ByteArrayToString(txt_Read), VBA.Chr$(0), vbNullString)
    End Select
#Else
    Read = This.TextStream.Read(Characters)
#End If
End Function

''
' VBA implementation of TextStream `ReadAll` method.
' https://docs.microsoft.com/en-us/office/vba/language/reference/user-interface-help/readall-method
'
' Reads an entire Text file and returns the resulting string.
'
' @method ReadFile
' @param {String} FilePath | Name of file to be read.
' @return {String}
''
Public Function ReadAll() As String
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If Not This.Mode = ForReading Then Err.Raise 54, , "Bad file mode"
    If Me.AtEndOfStream Then Err.Raise 62, , "Input past end of file"
    
    Dim txt_ReadAll() As Byte
    Dim txt_CharCount As Long
    Dim txt_LineNo As Long
    Dim txt_ColNo As Long
    txt_CharCount = 1
    
    For txt_LineNo = This.LineNo To UBound(This.FileLines)
        If Not StrPtr(This.FileLines(txt_LineNo)) = 0 Then
            ReDim Preserve txt_ReadAll(1 To txt_CharCount + UBound(This.FileLines(txt_LineNo)) - This.ColumnNo)
            For txt_ColNo = This.ColumnNo To UBound(This.FileLines(txt_LineNo))
                txt_ReadAll(txt_CharCount) = This.FileLines(txt_LineNo)(txt_ColNo)
                txt_CharCount = txt_CharCount + 1
            Next txt_ColNo
            This.ColumnNo = 1 ' Reset ColumnNo for next Line.
        End If
    Next txt_LineNo
    
    This.LineNo = txt_LineNo - 1
    If StrPtr(This.FileLines(This.LineNo)) = 0 Then ' Check if array is empty (file ends with blank line).
       This.ColumnNo = 1
    Else
        This.ColumnNo = UBound(This.FileLines(This.LineNo)) + 1
    End If
    
    ReadAll = txtstr_ByteArrayToString(txt_ReadAll)
#Else
    ReadAll = This.TextStream.ReadAll
#End If
End Function

''
' VBA implementation of TextStream `ReadLine` method.
' https://docs.microsoft.com/en-us/office/vba/language/reference/user-interface-help/readline-method
'
' Reads an entire line (up to, but not including, the newline character) from a TextStream file and returns the resulting string.
'
' @method ReadLine
' @return {String}
''
Public Function ReadLine() As String
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If Not This.Mode = ForReading Then Err.Raise 54, , "Bad file mode"
    If Me.AtEndOfStream Then Err.Raise 62, , "Input past end of file"
    
    Dim txt_ReadLine() As Byte
    Dim txt_ColNo As Long
    Dim txt_CharCount As Long
    
    ReDim txt_ReadLine(1 To UBound(This.FileLines(This.LineNo)) - (This.ColumnNo - 1))
    txt_CharCount = 1
    
    For txt_ColNo = This.ColumnNo To UBound(This.FileLines(This.LineNo))
        txt_ReadLine(txt_CharCount) = This.FileLines(This.LineNo)(txt_ColNo)
        txt_CharCount = txt_CharCount + 1
    Next txt_ColNo
    
    If Not This.LineNo = UBound(This.FileLines) Then
        This.LineNo = This.LineNo + 1
        This.ColumnNo = 1
    Else
        This.ColumnNo = txt_ColNo
    End If
    
    ' Skip new line character when reading an entire line.
    ReadLine = VBA.Replace(VBA.Replace(VBA.Replace(txtstr_ByteArrayToString(txt_ReadLine), VBA.Chr$(13) & VBA.Chr$(10), vbNullString), VBA.Chr$(13), vbNullString), VBA.Chr$(10), vbNullString)
#Else
    ReadLine = This.TextStream.ReadLine
#End If
End Function

''
' VBA implementation of TextStream `Skip` method.
' https://docs.microsoft.com/en-us/office/vba/language/reference/user-interface-help/skip-method
'
' Skips a specified number of characters when reading a TextStream file.
'
' @method Skip
' @param {Long} Characters | Number of characters to skip when reading a file.
''
Public Sub Skip(ByVal Characters As Long)
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If Not This.Mode = ForReading Then Err.Raise 54, , "Bad file mode"
    If Me.AtEndOfStream Then Err.Raise 62, , "Input past end of file"
    
    Dim txt_CharsToRead As Long
    Dim txt_CharsSkipped As Long
    Dim txt_Long As Long
    
    Select Case This.Format
    Case Tristate.TristateUtf8
        ' Variable width (1-4 bytes per character): walk the bytes character by character, discarding them.
        txtstr_AdvanceUtf8 Characters
    Case Else
        ' Fixed width (ANSI: 1 byte, UTF-16: 2 bytes per character).
        txt_CharsToRead = Characters * VBA.IIf(This.Format = TristateTrue, 2, 1)
        txt_CharsSkipped = 0
        
        Do Until txt_CharsSkipped = txt_CharsToRead
            For txt_Long = This.ColumnNo To UBound(This.FileLines(This.LineNo))
                txt_CharsSkipped = txt_CharsSkipped + 1
                If txt_CharsSkipped = txt_CharsToRead Then Exit For
            Next txt_Long
            This.ColumnNo = txt_Long + 1
            If AtEndOfStream Then: This.ColumnNo = This.ColumnNo - 1: Exit Do
            If This.ColumnNo > UBound(This.FileLines(This.LineNo)) Then Me.SkipLine
        Loop
    End Select
#Else
    This.TextStream.Skip Characters
#End If
End Sub

''
' VBA implementation of TextStream `SkipLine` method.
' https://docs.microsoft.com/en-us/office/vba/language/reference/user-interface-help/skipline-method
'
' Skips the next line when reading a TextStream file.
'
' @method SkipLine
''
Public Sub SkipLine()
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If Not This.Mode = ForReading Then Err.Raise 54, , "Bad file mode"
    If Me.AtEndOfStream Then Err.Raise 62, , "Input past end of file"
    This.LineNo = This.LineNo + 1
    This.ColumnNo = 1
#Else
    This.TextStream.SkipLine
#End If
End Sub

''
' VBA implementation of TextStream `Write` method.
' https://docs.microsoft.com/en-us/office/vba/language/reference/user-interface-help/write-method
'
' Writes a specified string to a Text file, overwriting existing content.
'
' @method WriteStr
' @param {String} Text | Text to be written to file.
''
Public Sub WriteStr(ByVal Text As String)
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If This.Mode = ForReading Then Err.Raise 54, , "Bad file mode"
    Put #This.FileID, , txtstr_StringToByteArray(Text)
#Else
    This.TextStream.Write Text
#End If
End Sub

''
' VBA implementation of TextStream `WriteBlankLines` method.
' https://docs.microsoft.com/en-us/office/vba/language/reference/user-interface-help/writeblanklines-method
'
' @method WriteBlankLines
' @param {Long} Lines | Number of newline characters you want to write to the file.
''
Public Sub WriteBlankLines(ByVal Lines As Long)
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If This.Mode = ForReading Then Err.Raise 54, , "Bad file mode"
    
    Dim txt_Write As String
    Dim txt_Long As Long
    txt_Write = VBA.Space$(Lines * 2)
    For txt_Long = 1 To Lines * 2 Step 2
        Mid(txt_Write, txt_Long, 2) = VBA.Chr$(13) & VBA.Chr$(10)
    Next txt_Long
    
    Put #This.FileID, , txtstr_StringToByteArray(txt_Write)
#Else
    This.TextStream.WriteBlankLines Lines
#End If
End Sub

''
' VBA implementation of TextStream `WriteLine` method.
' https://docs.microsoft.com/en-us/office/vba/language/reference/user-interface-help/writeline-method
'
' @method WriteLine
' @param {String} Text| Optional. The text you want to write to the file. If omitted, a newline character is written to the file.
''
Public Sub WriteLine(Optional ByVal Text As String)
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If This.Mode = ForReading Then Err.Raise 54, , "Bad file mode"
    Put #This.FileID, , txtstr_StringToByteArray(Text & VBA.Chr$(13) & VBA.Chr$(10))
#Else
    This.TextStream.WriteLine Text
#End If
End Sub

' ============================================= '
' Private Methods
' ============================================= '

#If Mac Or Not UseScriptingTextStreamIfAvailable Then

''
' Advances the read position by up to `Characters` UTF-8 characters (a lead byte plus its continuation bytes),
' moving onto following lines as required. Stops early at the end of the stream.
'
' NOTE: A 4-byte sequence (code point above U+FFFF) counts as one character here, but decodes to two UTF-16 units.
'
' @method txtstr_AdvanceUtf8
' @param {Long} Characters | Number of characters to advance by.
' @return {Byte()} | Bytes passed over (unallocated if none).
''
Private Function txtstr_AdvanceUtf8(ByVal Characters As Long) As Byte()
    Dim txt_Bytes() As Byte
    Dim txt_Count As Long
    Dim txt_Chars As Long
    Dim txt_Byte As Byte
    
    If Characters < 1 Then Exit Function
    ReDim txt_Bytes(1 To Characters * 4)                                ' Max 4 bytes per valid character.
    Do Until Me.AtEndOfStream
        If This.ColumnNo > UBound(This.FileLines(This.LineNo)) Then
            Me.SkipLine                                                 ' Past the end of a line (not the last), move to the next.
        Else
            txt_Byte = This.FileLines(This.LineNo)(This.ColumnNo)
            If txt_Byte < 128 Or txt_Byte > 191 Then                    ' Not a continuation byte (128-191): a new character starts here.
                If txt_Chars = Characters Then Exit Do
                txt_Chars = txt_Chars + 1
            End If
            If txt_Count = UBound(txt_Bytes) Then ReDim Preserve txt_Bytes(1 To txt_Count * 2) ' Malformed input (stray continuation bytes).
            txt_Count = txt_Count + 1
            txt_Bytes(txt_Count) = txt_Byte
            This.ColumnNo = This.ColumnNo + 1
        End If
    Loop
    
    If txt_Count > 0 Then
        ReDim Preserve txt_Bytes(1 To txt_Count)
        txtstr_AdvanceUtf8 = txt_Bytes
    End If
End Function

''
' Removes BOM from the start of a Unicode (UTF-16) or UTF-8 Byte Array.
'
' UTF-16 BOM: 255 254
' UTF-8 BOM:  239 187 191
'
' @method txtstr_RemoveBOM
' @param {Byte} Bytes | Byte array to remove BOM from.
' @return {Byte}
''
Private Function txtstr_RemoveBOM(ByRef Bytes() As Byte) As Byte()
    Dim txt_Return() As Byte
    Dim txt_Length As Long
    Dim txt_BOMLength As Long
    Dim txt_Long As Long
    
    ' Return original bytes, unless a BOM is found below.
    txtstr_RemoveBOM = Bytes
    If StrPtr(Bytes) = 0 Then Exit Function ' Empty file.
    txt_Length = UBound(Bytes)              ' Get length of byte array.
    
    ' Check for BOM matching the file format.
    If This.Format = TristateTrue And txt_Length >= 2 Then
        If Bytes(1) = 255 And Bytes(2) = 254 Then txt_BOMLength = 2
    ElseIf This.Format = TristateUtf8 And txt_Length >= 3 Then
        If Bytes(1) = 239 And Bytes(2) = 187 And Bytes(3) = 191 Then txt_BOMLength = 3
    End If
    If txt_BOMLength = 0 Then Exit Function ' No BOM.
    
    If txt_Length = txt_BOMLength Then
        ' If array only has the BOM, return empty byte array.
        txtstr_RemoveBOM = txt_Return
    Else
        ' Recreate source bytes without BOM.
        ReDim txt_Return(1 To txt_Length - txt_BOMLength)
        For txt_Long = txt_BOMLength + 1 To txt_Length
            txt_Return(txt_Long - txt_BOMLength) = Bytes(txt_Long)
        Next txt_Long
        txtstr_RemoveBOM = txt_Return
    End If
End Function

''
' Split file bytes into lines, looking for vbCr(Chr(13)), vbLf(Chr(10)), or vbNewLine/vbCrLf(Chr(13) + Chr(10)).
'
' @method txtstr_BytesToLineBytes
' @param {Byte} | All bytes in opened file.
' @param[out] {Array} | Array to save each line of bytes to.
''
Private Sub txtstr_BytesToLineBytes(ByRef FileBytes() As Byte, ByRef LineBytes() As Variant)
    Dim txt_LineBytes() As Byte
    Dim txt_ByteNo As Long
    Dim txt_LineNo As Long
    Dim txt_LineBreakStampNo As Long
    
    txt_LineNo = 1
    txt_LineBreakStampNo = 0
    
    If Not StrPtr(FileBytes) = 0 Then
        ReDim txt_LineBytes(1 To 1)
        txt_LineBytes(1) = FileBytes(1)
        
        For txt_ByteNo = 2 To UBound(FileBytes)
            ReDim Preserve txt_LineBytes(1 To txt_ByteNo - txt_LineBreakStampNo)
            txt_LineBytes(txt_ByteNo - txt_LineBreakStampNo) = FileBytes(txt_ByteNo)
            Select Case This.Format
            Case Tristate.TristateFalse, Tristate.TristateUtf8 ' ANSI / UTF-8
                Select Case FileBytes(txt_ByteNo)
                Case 13 ' Possibly a carriage return(CR)(13) by itself, but need to check next character to see if it is a CR LF(13+10).
                    If txt_ByteNo < UBound(FileBytes) Then
                        ' Not end of file, check next character for line feed(LF)(10). If it is this, then skip (next loop will save line).
                        If Not FileBytes(txt_ByteNo + 1) = 10 Then
                            txt_LineBreakStampNo = txt_ByteNo
                            bytes_SaveLine txt_LineBytes, LineBytes, txt_LineNo ' Next character is not a line feed, save this line with carriage return as the new line character.
                        End If
                    Else
                        ' End of file, must be a carriage return by itself. Save line.
                        txt_LineBreakStampNo = txt_ByteNo
                        bytes_SaveLine txt_LineBytes, LineBytes, txt_LineNo
                    End If
                Case 10 ' Either a line feed(LF)(10) or both carriage return and line feed(CR LF)(13+10). Save line.
                    txt_LineBreakStampNo = txt_ByteNo
                    bytes_SaveLine txt_LineBytes, LineBytes, txt_LineNo
                End Select
            Case Tristate.TristateTrue ' Unicode.
                If txt_ByteNo > 3 Then
                    If FileBytes(txt_ByteNo) = 0 Then
                        Select Case FileBytes(txt_ByteNo - 1)
                        Case 13 ' Possibly a carriage return(CR)(13) by itself, but need to check next character to see if it is a CR LF(13+10).
                            If txt_ByteNo < UBound(FileBytes) Then
                                ' Not end of file, check next character for line feed(LF)(10). If it is this, then skip (next loop will save line).
                                If Not FileBytes(txt_ByteNo + 1) = 10 Then
                                    txt_LineBreakStampNo = txt_ByteNo
                                    bytes_SaveLine txt_LineBytes, LineBytes, txt_LineNo ' Next character is not a line feed, save this line with carriage return as the new line character.
                                End If
                            Else
                                ' End of file, must be a carriage return by itself. Save line.
                                txt_LineBreakStampNo = txt_ByteNo
                                bytes_SaveLine txt_LineBytes, LineBytes, txt_LineNo
                            End If
                        Case 10 ' Either a line feed(LF)(10) or both carriage return and line feed(CR LF)(13+10). Save line.
                            txt_LineBreakStampNo = txt_ByteNo
                            bytes_SaveLine txt_LineBytes, LineBytes, txt_LineNo
                        End Select
                    End If
                End If
            End Select
        Next txt_ByteNo
        bytes_SaveLine txt_LineBytes, LineBytes, txt_LineNo
    Else
        ' Return one line with empty byte array.
        ReDim LineBytes(1 To 1)
        LineBytes(1) = FileBytes
        Exit Sub
    End If
End Sub
Private Sub bytes_SaveLine(ByRef LineBytes() As Byte, ByRef LineArray() As Variant, ByRef LineNo As Long)
    ReDim Preserve LineArray(1 To LineNo)
    LineArray(LineNo) = LineBytes
    Erase LineBytes
    LineNo = LineNo + 1
End Sub

''
' Converts byte array to string. Correctly handles Unicode bytes.
'
' @method txt_ByteArrayToString
' @param {Byte} Bytes | Byte array to convert to string.
' @return {String}
''
Private Function txtstr_ByteArrayToString(ByRef Bytes() As Byte) As String
    ' Variables.
    Dim txt_Length As Long

    If StrPtr(Bytes) = 0 Then
        txt_Length = 0
    Else
        txt_Length = UBound(Bytes)
    End If

    Select Case This.Format
    Case Tristate.TristateFalse ' ASCII
        txtstr_ByteArrayToString = VBA.StrConv(Bytes, vbUnicode)                    ' Convert using VBA.
    Case Tristate.TristateTrue ' Unicode
        If (txt_Length Mod 2) Then txt_Length = txt_Length - 1                      ' Account for terminating null
        txtstr_ByteArrayToString = VBA.String$(txt_Length / 2, 0)                   ' Set up a buffer to recieve the string.
        ByteCopyMemory ByVal StrPtr(txtstr_ByteArrayToString), Bytes(1), txt_Length ' Copy to string.
    Case Tristate.TristateUtf8
        If txt_Length < 1 Then Exit Function                                        ' Empty/unallocated line.
        txtstr_ByteArrayToString = txtstr_Utf8BytesToString(Bytes)
    End Select
End Function

''
' Converts string to byte array. Correctly handles Unicode.
'
' @method dpapi_StringToByteArray
' @param {String} Text | String to convert to byte array.
' @return {Byte}
''
Private Function txtstr_StringToByteArray(ByVal Text As String) As Byte()
    ' Variables.
    Dim txt_Bytes() As Byte
    Dim txt_Length As Long
    
    Select Case This.Format
    Case Tristate.TristateFalse ' ASCII
        txt_Bytes = VBA.StrConv(Text, vbFromUnicode)                ' Convert using VBA.
    Case Tristate.TristateTrue ' Unicode
        txt_Length = VBA.LenB(Text)                                 ' Number of bytes.
        If txt_Length = 0 Then Exit Function                        ' Exit if empty.
        ReDim txt_Bytes(txt_Length - 1)                             ' Set up a buffer to recieve bytes.
        ByteCopyMemory txt_Bytes(0), ByVal StrPtr(Text), txt_Length ' Copy characters from string to byte array.
    Case Tristate.TristateUtf8
        txt_Bytes = txtstr_StringToUtf8Bytes(Text)
    End Select
    
    txtstr_StringToByteArray = txt_Bytes
End Function

''
' Convert string to UTF-8 bytes (incl. surrogate pairs).
' Copied from VBA-Web `WebHelpers.StringToUtf8Bytes`.
'
' @method txtstr_StringToUtf8Bytes
' @param {String} Text
' @return {Byte()} | Empty array for an empty string.
''
Private Function txtstr_StringToUtf8Bytes(Text As String) As Byte()
    If VBA.Len(Text) = 0 Then: txtstr_StringToUtf8Bytes = vbNullString: Exit Function ' Return empty but allocated byte array (UBound = -1).
    
    Dim txt_Bytes() As Byte
    Dim txt_Code As Long
    Dim txt_Low As Long
    Dim txt_Index As Long
    Dim txt_Count As Long
    
    ReDim txt_Bytes(0 To VBA.Len(Text) * 3 - 1) ' Max 3 bytes per UTF-16 unit (a surrogate pair is 2 units -> 4 bytes).
    txt_Index = 1
    Do While txt_Index <= VBA.Len(Text)
        txt_Code = VBA.AscW(VBA.Mid$(Text, txt_Index, 1)) And &HFFFF&
        If (txt_Code >= &HD800&) And (txt_Code <= &HDBFF&) And (txt_Index < VBA.Len(Text)) Then
            txt_Low = VBA.AscW(VBA.Mid$(Text, txt_Index + 1, 1)) And &HFFFF&
            If (txt_Low >= &HDC00&) And (txt_Low <= &HDFFF&) Then
                txt_Code = &H10000 + (txt_Code - &HD800&) * &H400& + (txt_Low - &HDC00&)
                txt_Index = txt_Index + 1
            End If
        End If
        Select Case txt_Code
        Case Is < &H80&
            txt_Bytes(txt_Count) = txt_Code
            txt_Count = txt_Count + 1
        Case Is < &H800&
            txt_Bytes(txt_Count) = &HC0 Or (txt_Code \ &H40&)
            txt_Bytes(txt_Count + 1) = &H80 Or (txt_Code And &H3F&)
            txt_Count = txt_Count + 2
        Case Is < &H10000
            txt_Bytes(txt_Count) = &HE0 Or (txt_Code \ &H1000&)
            txt_Bytes(txt_Count + 1) = &H80 Or ((txt_Code \ &H40&) And &H3F&)
            txt_Bytes(txt_Count + 2) = &H80 Or (txt_Code And &H3F&)
            txt_Count = txt_Count + 3
        Case Else
            txt_Bytes(txt_Count) = &HF0 Or (txt_Code \ &H40000)
            txt_Bytes(txt_Count + 1) = &H80 Or ((txt_Code \ &H1000&) And &H3F&)
            txt_Bytes(txt_Count + 2) = &H80 Or ((txt_Code \ &H40&) And &H3F&)
            txt_Bytes(txt_Count + 3) = &H80 Or (txt_Code And &H3F&)
            txt_Count = txt_Count + 4
        End Select
        txt_Index = txt_Index + 1
    Loop
    ReDim Preserve txt_Bytes(0 To txt_Count - 1)
    txtstr_StringToUtf8Bytes = txt_Bytes
End Function

''
' Convert UTF-8 bytes to string (incl. 4-byte sequences -> surrogate pairs).
' Invalid or truncated sequences decode to U+FFFD (replacement character), one per invalid byte.
' Copied from VBA-Web `WebHelpers.Utf8BytesToString`.
'
' @method txtstr_Utf8BytesToString
' @param {Byte()} Bytes | Must be allocated (an empty array is fine).
' @return {String} | Empty string for an empty array.
''
Private Function txtstr_Utf8BytesToString(Bytes() As Byte) As String
    Dim txt_Index As Long
    Dim txt_Next As Long
    Dim txt_Count As Long
    Dim txt_Code As Long
    Dim txt_Extra As Long
    Dim txt_Min As Long
    Dim txt_Valid As Boolean
    
    txtstr_Utf8BytesToString = VBA.Space$(UBound(Bytes) - LBound(Bytes) + 1) ' Never more UTF-16 units than bytes.
    txt_Index = LBound(Bytes)
    Do While txt_Index <= UBound(Bytes)
        ' Lead byte: payload bits, continuation byte count & minimum code point (rejects overlong forms).
        Select Case Bytes(txt_Index)
        Case Is < &H80
            txt_Code = Bytes(txt_Index): txt_Extra = 0: txt_Min = 0
        Case &HC2 To &HDF
            txt_Code = Bytes(txt_Index) And &H1F: txt_Extra = 1: txt_Min = &H80
        Case &HE0 To &HEF
            txt_Code = Bytes(txt_Index) And &HF: txt_Extra = 2: txt_Min = &H800
        Case &HF0 To &HF4
            txt_Code = Bytes(txt_Index) And &H7: txt_Extra = 3: txt_Min = &H10000
        Case Else
            txt_Extra = -1 ' Stray continuation byte, or invalid lead (C0, C1, F5-FF).
        End Select
        
        ' Continuation bytes.
        txt_Valid = (txt_Extra >= 0) And (txt_Index + txt_Extra <= UBound(Bytes))
        For txt_Next = 1 To txt_Extra
            If Not txt_Valid Then Exit For
            If (Bytes(txt_Index + txt_Next) And &HC0) <> &H80 Then
                txt_Valid = False
            Else
                txt_Code = (txt_Code * &H40) Or (Bytes(txt_Index + txt_Next) And &H3F)
            End If
        Next txt_Next
        If txt_Valid Then txt_Valid = (txt_Code >= txt_Min) And (txt_Code <= &H10FFFF) And Not (txt_Code >= &HD800& And txt_Code <= &HDFFF&)
        If Not txt_Valid Then txt_Code = &HFFFD&: txt_Extra = 0 ' Replace & resync on the next byte.
        
        ' Emit as UTF-16.
        If txt_Code >= &H10000 Then
            txt_Code = txt_Code - &H10000
            Mid$(txtstr_Utf8BytesToString, txt_Count + 1, 1) = VBA.ChrW$(&HD800& + (txt_Code \ &H400))
            Mid$(txtstr_Utf8BytesToString, txt_Count + 2, 1) = VBA.ChrW$(&HDC00& + (txt_Code And &H3FF))
            txt_Count = txt_Count + 2
        Else
            Mid$(txtstr_Utf8BytesToString, txt_Count + 1, 1) = VBA.ChrW$(txt_Code)
            txt_Count = txt_Count + 1
        End If
        txt_Index = txt_Index + 1 + txt_Extra
    Loop
    txtstr_Utf8BytesToString = VBA.Left$(txtstr_Utf8BytesToString, txt_Count)
End Function

#End If

' ============================================= '
' Initialize & Terminate Methods
' ============================================= '

''
' VBA-only method for TextStream, to provide for initialisation of file. Technically this should be
' using an interface to expose certain methods only (and this method should be private).
'
' @method Initialise
' @param {String} FilePath
' @param {IOMode} Mode
' @param {Tristate} Format
''
Public Sub Initialise(ByVal FilePath As String, ByVal Mode As IOMode, ByVal Format As Tristate)
#If Mac Or Not UseScriptingTextStreamIfAvailable Then
    If Format = Tristate.TristateUseDefault Then Format = Tristate.TristateFalse ' Native behaviour: system default is ANSI.
    This.FileID = VBA.FreeFile
    This.Mode = Mode
    This.Format = Format
    Select Case This.Mode
    Case IOMode.ForAppending
        Open FilePath For Binary Access Write As #This.FileID
        Seek This.FileID, VBA.LOF(This.FileID) + 1
    Case IOMode.ForWriting
        Open FilePath For Output As #This.FileID: Close #This.FileID ' Open then close file, to erase current content.
        Open FilePath For Binary Access Write As #This.FileID
        ' Write BOM if Unicode (UTF-16) format. UTF-8 is written without a BOM.
        If This.Format = TristateTrue Then
            Dim txt_BOM(0 To 1) As Byte
            txt_BOM(0) = 255: txt_BOM(1) = 254
            Put #This.FileID, , txt_BOM
        End If
    Case IOMode.ForReading
        ' Read file contents to bytes.
        Dim txt_Bytes() As Byte
        Open FilePath For Binary Access Read As #This.FileID
        If Not VBA.LOF(This.FileID) = 0 Then ReDim txt_Bytes(1 To VBA.LOF(This.FileID))
        Get #This.FileID, 1, txt_Bytes
        ' Split bytes into lines, removing BOM if present (UTF-16 / UTF-8 formats only).
        txtstr_BytesToLineBytes txtstr_RemoveBOM(txt_Bytes), This.FileLines
    End Select
#Else
    If Format = TristateUtf8 Then Err.Raise 5, "TextStream", "TristateUtf8 is not supported by Scripting.TextStream. Set UseScriptingTextStreamIfAvailable = False."
    Dim txtstr_FSO As Object
    Set txtstr_FSO = CreateObject("Scripting.FileSystemObject")
    Set This.TextStream = txtstr_FSO.OpenTextFile(FilePath, Mode, True, Format)
#End If
End Sub

#If Mac Or Not UseScriptingTextStreamIfAvailable Then

Private Sub Class_Initialize()
    This.FileID = -1
    This.LineNo = 1
    This.ColumnNo = 1
End Sub

#End If

Private Sub Class_Terminate()
    Me.CloseFile
End Sub
