Attribute VB_Name = "basStrings"
' Module     : basStrings
' Description:
' Procedures : ArrayToString(astrIn() As String, Optional ByVal chrDelimit As String = ";") As String
'              CaseConvert(ByVal strText As String, ByVal intMode As Integer) As String
'              CleanAmpersand(ByVal strText As String) As String
'              CleanNonAlphaNumeric(strIn As String, Optional strReplaceChar As String = "") As String
'              CleanQuotes(ByVal strText As String) As String
'              ContainsAlpha(ByVal strText As String) As Boolean
'              CountDelimitedWords(ByVal strText As String, Optional ByVal chrDelimit As String = ";") As Long
'              CountOccurrences(ByVal strText As String, ByVal strFind As String) As Long
'              CountWords(ByVal strText As String) As Long
'              CountWordsSimple(ByVal strText As String, Optional ByVal strSeparator As String = " ") As Long
'              EncloseString(ByVal strOriginal As String, ByVal strCharsBegin As String, ByVal strCharsEnd As String, Optional ByVal fSkipIfEnclosed As Boolean = False) As String
'              FillString(ByVal strText As String, ByVal lngCount As Long) As String
'              GenRandomPassword(ByVal intLen As Integer, ByVal fAlternateVowels As Boolean) As String
'              GetDelimitedWord(ByVal strText As String, ByVal lngIndex As Long, Optional ByVal chrDelimit As String = ";") As String
'              GetFirstWord(ByVal strText As String, ByRef strRest As String, Optional ByVal chrDelimit As String = ";") As String
'              GetLastWord(ByVal strText As String, ByRef strRest As String, Optional ByVal chrDelimit As String = ";") As String
'              InsertString(ByVal strOriginal As String, ByVal strInsert As String, Optional ByVal lngLocation As Long = 0) As String
'              IsCharLetter(ByVal strChar As String) As Boolean
'              IsCharNumeric(ByVal strChar As String) As Boolean
'              NumberSuffix(ByVal intNumber As Integer) As String
'              NumberSuffixOnly(ByVal intNumber As Integer) As String
'              PadLeftString(ByVal strText As String, ByVal strPadChar As String, ByVal lngStrLength As Long) As String
'              PadRightString(ByVal strText As String, ByVal strPadChar As String, ByVal lngStrLen As Long) As String
'              SmartCapitalize(ByVal strOriginal As String, Optional ByVal fAllowAllCaps As Boolean = False) As String
'              StringToArray(ByVal strText As String, Optional chrDelimit As String = ";", Optional lngLimit As Long = -1, Optional eCompare As VbCompareMethod = vbBinaryCompare) As Variant
'              StringToCollection(ByVal strExpression As String, ByVal strDelimiter As String) As Collection
'              StripChars(ByVal strText As String, ByVal strStrip As String) As String
'              TrimNulls(ByVal strText As String) As String
'              ValidateZipCode(ByVal strZip As String) As String
'              WordsToArray(ByVal strText As String, ByRef astrWords() As String) As Long
'              WordsToArraySimple(ByVal strText As String, ByVal strDelim As String, ByRef astrWords() As String) As Long
'              WrapTextToArray(ByVal strText As String, ByVal intWrapLength As Integer, ByRef astrLines() As String) As Integer
' Modified   :

'
' --------------------------------------------------
Option Compare Database
Option Explicit

' Copyright (c) FMS, Inc.        www.fmsinc.com
' Licensed to owners of Total Visual SourceBook
'
' Module      : modStrings
' Description : Manipulate, parse, clean, capitalize and count strings
' Source      : Total Visual SourceBook

Public Function ArrayToString(astrIn() As String, Optional ByVal chrDelimit As String = ";") As String
    ' Comments: Converts the passed array to a delimited string
    ' Params  : astrIn()      Array of strings (0-based)
    '           chrDelimit    Character to delimit with (optional). Defaults to ;
    ' Returns : Combined delimited string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    ArrayToString = Join(astrIn, chrDelimit)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.ArrayToString"
    Resume PROC_EXIT
End Function

Public Function CaseConvert(ByVal strText As String, ByVal intMode As Integer) As String
    ' Comments: Converts a string to upper case, lower case, or proper case.
    '           The built-in StrConv() function accomplishes the same thing as CaseConvert. Use this function if you want to change or enhance the functionality in StrConv().
    ' Params  : strText       String to convert
    '           intMode       Conversion mode
    '                           1 = Lower case
    '                           2 = Upper case
    '                           3 = Proper case
    ' Returns : Converted string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strNew As String

    ' Determine the appropriate action based on the mode.
    Select Case intMode
        Case 1
            ' Lower case
            strNew = strConv(strText, vbLowerCase)
        Case 2
            ' Upper case
            strNew = strConv(strText, vbUpperCase)
        Case 3
            ' Proper case
            strNew = strConv(strText, vbProperCase)
    End Select

    ' Return the converted string
    CaseConvert = strNew

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.CaseConvert"
    Resume PROC_EXIT
End Function

Public Function CleanAmpersand(ByVal strText As String) As String
    ' Comments: Cleans strings with ampersands by doubling the characters.
    '           This function is useful when you are placing text the Caption property of a control. If the text contains an ampersand character, this will be displayed as an underline to denote a hot-key. For example, placing the following text:
    '             RD.Crumb& Associates
    '           in the Caption property of a label control causes the A in "Associates" to appear as a hotkey. This function solves this problem by adding an ampersand character to every ampersand character in the input string, which removes the character's special meaning.
    ' Params  : strText       String to clean
    ' Returns : Cleaned string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    CleanAmpersand = Replace(strText, "&", "&&")

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.CleanAmpersand"
    Resume PROC_EXIT
End Function

Public Function CleanNonAlphaNumeric(strIn As String, Optional strReplaceChar As String = "") As String
    ' Comments: Strips non-alphanumeric characters from the specified string
    ' Params  : strIn           String to clean
    '           strReplaceChar  Optional character (or string) to replace non-alphanumeric characters with
    ' Returns : Cleaned string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim lngCounter As Long
    Dim strRetVal As String

    For lngCounter = 1 To Len(strIn)
        If Mid$(strIn, lngCounter, 1) Like "[0-9A-Za-z]" Then
            strRetVal = strRetVal & Mid$(strIn, lngCounter, 1)
        Else
            strRetVal = strRetVal & strReplaceChar
        End If
    Next lngCounter

    CleanNonAlphaNumeric = strRetVal

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.CleanNonAlphaNumeric"
    Resume PROC_EXIT
End Function

Public Function CleanQuotes(ByVal strText As String) As String
    ' Comments: Coverts double-quote (") characters in a string to apostrophes (').
    '           This is useful when using strings as SQL strings.
    ' Params  : strText       String to clean
    ' Returns : Cleaned string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    CleanQuotes = Replace(strText, Chr(34), "'")

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.CleanQuotes"
    Resume PROC_EXIT
End Function

Public Function ContainsAlpha(ByVal strText As String) As Boolean
    ' Comments: Determines if there are alpha characters other than "-" in the supplied string
    ' Params  : strText       String to check
    ' Returns : True if the string contains alpha characters other than "-", False otherwise
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim lngCounter As Long
    Dim strChrTmp As String * 1
    Dim fAlpha As Boolean

    ' Assume it doesn't contain alpha characters
    fAlpha = False

    ' Walk through the string
    For lngCounter = 1 To Len(strText)
        ' Get the current character
        strChrTmp = Mid$(strText, lngCounter, 1)
        ' Check to see what it is
        If strChrTmp >= "0" And strChrTmp <= "9" Then
            ' continue
        Else
            If strChrTmp <> "-" Then
                fAlpha = True
                Exit For
            End If
        End If
    Next lngCounter

    ' Return the value
    ContainsAlpha = fAlpha

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.ContainsAlpha"
    Resume PROC_EXIT
End Function

Public Function CountDelimitedWords(ByVal strText As String, Optional ByVal chrDelimit As String = ";") As Long
    ' Comments: Returns the number of words in a delimited string
    ' Params  : strText       String to count words in
    '           chrDelimit    Character that delimits words in strText
    ' Returns : Number of occurrences
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim astrDelimited() As String

    astrDelimited = Split(strText, chrDelimit)

    ' Return the value
    CountDelimitedWords = UBound(astrDelimited) + 1

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.CountDelimitedWords"
    Resume PROC_EXIT
End Function

Public Function CountOccurrences(ByVal strText As String, ByVal strFind As String) As Long
    ' Comments: Returns the number of times a string appears in a string
    ' Params  : strText       String to search in
    '           strFind       String to search for
    ' Returns : Number of occurrences
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim astrPhrases() As String

    astrPhrases = Split(strText, strFind)

    CountOccurrences = UBound(astrPhrases)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.CountOccurrences"
    Resume PROC_EXIT
End Function

Public Function CountWords(ByVal strText As String) As Long
    ' Comments: Returns the number of words separated by a variety of separators defined in WordsToArray
    ' Params  : strText           String to count words in
    ' Returns : Number of words
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim astrWords() As String

    CountWords = WordsToArray(strText, astrWords())

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.CountWords"
    Resume PROC_EXIT
End Function

Public Function CountWordsSimple(ByVal strText As String, Optional ByVal strSeparator As String = " ") As Long
    ' Comments: Returns the number of words separated by spaces
    ' Params  : strText         String to count words in
    '           strSeparator    Single character separator (defaults to " ")
    ' Returns : Number of words
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim lngWordCount As Long
    Dim lngCounter As Long
    Dim fOnSpace As Boolean

    ' Are we on a space?
    fOnSpace = True

    ' Walk through the entire string
    For lngCounter = 1 To Len(strText)
        ' Determine if we are on a space
        If Mid$(strText, lngCounter, 1) = strSeparator Then
            fOnSpace = True
        Else
            If fOnSpace Then
                ' Flip the flag
                fOnSpace = False
                ' Increment the hit counter
                lngWordCount = lngWordCount + 1
            End If
        End If
    Next lngCounter

    ' Return the count
    CountWordsSimple = lngWordCount

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.CountWordsSimple"
    Resume PROC_EXIT
End Function

Public Function EncloseString(ByVal strOriginal As String, ByVal strCharsBegin As String, ByVal strCharsEnd As String, Optional ByVal fSkipIfEnclosed As Boolean = False) As String
    ' Comments: Wraps the specified string in selected characters.
    '           This function is useful for enclosing table or field names containing spaces with brackets:
    '                 Print EncloseString("Customer Address", "[", "]")
    '                 [Customer Address]
    '           You might also want to use it to mark up lines for use with HTML:
    '                 Print EncloseString("a walk in the park", "<b>", "</b>")
    '                 <b>a walk in the park</b>
    '           And of course the function can be nested to wrap the strings in multiple sets of characters:
    '                 Print EncloseString(EncloseString("a walk in the park", "[", "]"), "<b>", "</b>", True)
    '                 <b>[a walk in the park]</b>
    ' Params  : strOriginal       The string to modifiy
    '           strCharsBegin     Character or characters to place in front of the string
    '           strCharsEnd       Character of characters to place at the end of the string
    '           fSkipIfEnclosed   If set to true, the string will not be modified if it already starts with the specified strCharsBegin value
    ' Returns : The modified string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim fSkip As Boolean

    If fSkipIfEnclosed Then
        If Left$(strOriginal, Len(strCharsBegin)) = strCharsBegin Then
            ' Skip, since the string already starts with the specified enclosing character(s)
            fSkip = True
        End If
    End If

    If fSkip Then
        EncloseString = strOriginal
    Else
        EncloseString = strCharsBegin & strOriginal & strCharsEnd
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.EncloseString"
    Resume PROC_EXIT
End Function

Public Function FillString(ByVal strText As String, ByVal lngCount As Long) As String
    ' Comments: Generates a string of repeated characters or strings.
    '           Unlike the built-in String function, this function allows you to generate strings of repeated strings, instead of just strings of repeated characters.
    ' Params  : strText       Character(s) to repeat
    '           lngCount      Number of characters
    ' Returns : String of repeated characters
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strTmp As String
    Dim lngCounter As Long

    ' Add the specified text x times
    If Len(strText) = 1 Then
        ' If it's only one character, the String function works
        strTmp = String(lngCount, strText)
    Else
        For lngCounter = 1 To lngCount
            strTmp = strTmp & strText
        Next lngCounter
    End If

    FillString = strTmp

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.FillString"
    Resume PROC_EXIT
End Function

Public Function GenRandomPassword(ByVal intLen As Integer, ByVal fAlternateVowels As Boolean) As String
    ' Comments: Generates a random string suitable for use as a password. Optionally formulates the string so that every other character is a vowel, which makes the word easier to remember and pronounce.
    '           To avoid using easily guessed passwords, or ones which are difficult to crack with a dictionary-based password cracker program, your users should use a meaningless password.
    ' Params  : intLen              Number of characters in the password
    '           fAlternateVowels    When true, the letters of the password alternate between consonants and vowels
    ' Returns : The password string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim lngPos As Long
    Dim intChar As Integer
    Dim strResult As String

    ' Be sure the requested string length is at least one character
    If intLen > 0 Then

        ' Initialize the random number generator with the return value from the system timer
        Randomize timer

        ' Build up the password string
        For lngPos = 1 To intLen

            ' Every other character should be a vowel
            If fAlternateVowels Then

                If lngPos Mod 2 Then
                    ' Pick a number between 6 and 26
                    intChar = Int((21 * Rnd) + 6)
                Else
                    ' Pick a number between 1 and 5
                    intChar = Int((5 * Rnd) + 1)
                End If

            Else
                ' Each character is random across the whole alphabet. Pick a number between 1 and 26
                intChar = Int((26 * Rnd) + 1)
            End If

            ' Get the random character and append it to the Password string
            strResult = strResult & Mid$("AEIOUBCDFGHJKLMNPQRSTVWXYZ", intChar, 1)

        Next lngPos

    End If

    GenRandomPassword = strResult

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.GenRandomPassword"
    Resume PROC_EXIT
End Function

Public Function GetDelimitedWord(ByVal strText As String, ByVal lngIndex As Long, Optional ByVal chrDelimit As String = ";") As String
    ' Comments: Returns word intIndex in delimited string strText
    ' Params  : strText       String to search
    '           lngIndex      Word item to find (base 1)
    '           chrDelimit    Character used as the delimiter
    ' Returns : Nth word
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim astrDelimited() As String
    Dim strRetVal As String

    astrDelimited = Split(strText, chrDelimit)
    If lngIndex - 1 <= UBound(astrDelimited) Then
        strRetVal = astrDelimited(lngIndex - 1)
    Else
        strRetVal = ""
    End If

    GetDelimitedWord = strRetVal

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.GetDelimitedWord"
    Resume PROC_EXIT
End Function

Public Function GetFirstWord(ByVal strText As String, ByRef strRest As String, Optional ByVal chrDelimit As String = ";") As String
    ' Comments: Returns the first word in delimited string strText and puts the rest in strRest
    ' Params  : strText       String to search
    '           strRest       Set to the remainder of the string
    '           chrDelimit    Character delimiter
    ' Returns : The first word in the string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strTmp As String
    Dim lngPos As Long

    ' Remove leading and trailing spaces
    strTmp = Trim$(strText)

    ' Find the first occurrence
    lngPos = InStr(strTmp, chrDelimit)

    ' Check to see if it was found
    If lngPos = 0 Then
        ' Not found, entire string goes in return value
        GetFirstWord = strTmp
        strRest = vbNullString
    Else
        ' String was found, so break it out
        GetFirstWord = Left$(strTmp, lngPos - 1)
        strRest = Trim$(Mid$(strTmp, lngPos + 1))
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.GetFirstWord"
    Resume PROC_EXIT
End Function

Public Function GetLastWord(ByVal strText As String, ByRef strRest As String, Optional ByVal chrDelimit As String = ";") As String
    ' Comments: Returns the last word in delimited string strText,  puts the rest in strRest
    ' Params  : strText       String to search
    '           strRest       Set to the rest of the string
    '           chrDelimit    Character used as the delimiter
    ' Returns : Last word of string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strTmp As String
    Dim lngI As Long
    Dim lngP As Long

    ' Remove leading and trailing spaces
    strTmp = Trim$(strText)
    lngP = 1

    ' Walk backwards through the string
    For lngI = Len(strTmp) To 1 Step -1
        ' Figure out if we hit a delimiter
        If Mid$(strTmp, lngI, 1) = chrDelimit Then
            lngP = lngI + 1
            Exit For
        End If
    Next lngI

    ' Figure out where to start and stop
    If lngP = 1 Then
        GetLastWord = strTmp
        strRest = vbNullString
    Else
        GetLastWord = Mid$(strTmp, lngP)
        strRest = Trim$(Left$(strTmp, lngP - 1))
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.GetLastWord"
    Resume PROC_EXIT
End Function

Public Function InsertString(ByVal strOriginal As String, ByVal strInsert As String, Optional ByVal lngLocation As Long = 0) As String
    ' Comments: Inserts one string into another at the specified location.
    ' Params  : strOriginal     String to modify
    '           strInsert       String to insert
    '           lngLocation     Position to insert the string. If <= 0, string is appended
    ' Returns : Modified string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strWork As String

    If lngLocation > 0 Then

        ' Target location is specified. Construct the result string
        strWork = Left$(strOriginal, lngLocation) & strInsert & Mid$(strOriginal, lngLocation + 1)

        InsertString = strWork

    Else
        ' Just append the string
        strWork = strOriginal & strInsert
        InsertString = strWork
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.InsertString"
    Resume PROC_EXIT
End Function

Public Function IsCharLetter(ByVal strChar As String) As Boolean
    ' Comments: Determines if the passed character is a letter (a-z, A-Z, à-ÿ, À-Þ)
    ' Params  : strChar       Character to test
    ' Returns : True if the character is alpha, False if the character is not alpha
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intChar As Integer
    Dim fIsAlpha As Boolean

    ' Convert to lower case
    intChar = Asc(LCase$(CStr(strChar)))

    ' Do the first test
    fIsAlpha = ((intChar >= Asc("a") And intChar <= Asc("z")))

    If Not fIsAlpha Then
        ' Check for international characters
        fIsAlpha = ((intChar >= Asc("à") And intChar <= Asc("ÿ")))
    End If

    ' Return the status
    IsCharLetter = fIsAlpha

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.IsCharLetter"
    Resume PROC_EXIT
End Function

Public Function IsCharNumeric(ByVal strChar As String) As Boolean
    ' Comments: determines if the passed character is numeric
    ' Params  : strChar       Character to check
    ' Returns : True if the character is numeric, False if the character is not numeric
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intChar As Integer

    intChar = Asc(CStr(strChar))

    IsCharNumeric = (intChar >= Asc("0") And intChar <= Asc("9"))

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.IsCharNumeric"
    Resume PROC_EXIT
End Function

Public Function NumberSuffix(ByVal intNumber As Integer) As String
    ' Comments: Converts an integer into a string with a trailing suffix
    ' Params  : intNumber       Number to convert
    ' Returns : Suffixed string (i.e. 1 becomes "1st", 2 becomes "2nd", etc.)
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strTmp As String

    ' First check >10 and <20
    If intNumber > 10 And intNumber < 20 Then
        strTmp = "th"
    Else

        ' Grab the last digit
        Select Case intNumber Mod 10
            Case 1
                strTmp = "st"
            Case 2
                strTmp = "nd"
            Case 3
                strTmp = "rd"
            Case Else
                strTmp = "th"
        End Select

    End If

    NumberSuffix = intNumber & strTmp

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.NumberSuffix"
    Resume PROC_EXIT
End Function

Public Function NumberSuffixOnly(ByVal intNumber As Integer) As String
    ' Comments: Returns the suffix for a number
    ' Params  : intNumber     Number to check
    ' Returns : Numeric suffix (i.e. "nd", "st", etc.)
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strTmp As String

    ' First check >10 and <20
    If intNumber > 10 And intNumber < 20 Then
        strTmp = "th"
    Else

        ' Grab the last digit
        Select Case intNumber Mod 10
            Case 1
                strTmp = "st"
            Case 2
                strTmp = "nd"
            Case 3
                strTmp = "rd"
            Case Else
                strTmp = "th"
        End Select

    End If

    NumberSuffixOnly = strTmp

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.NumberSuffixOnly"
    Resume PROC_EXIT
End Function

Public Function PadLeftString(ByVal strText As String, ByVal strPadChar As String, ByVal lngStrLength As Long) As String
    ' Comments: Left-pads a string to intStrLength characters for right justification
    ' Params  : strText         String to pad
    '           strPadChar    Character to use to pad
    '           lngStrLength  Desired length of string
    ' Returns : Left padded string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    PadLeftString = Right$(String$(lngStrLength, Left$(strPadChar, 1)) & strText, lngStrLength)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.PadLeftString"
    Resume PROC_EXIT
End Function

Public Function PadRightString(ByVal strText As String, ByVal strPadChar As String, ByVal lngStrLen As Long) As String
    ' Comments: Right pads a string for left justification
    ' Params  : strText       String to pad
    '           strPadChar    Character to use for padding
    '           lngStrLen     Desired length of string
    ' Returns : Right padded string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    PadRightString = Left$(strText & String$(lngStrLen, Left$(strPadChar, 1)), lngStrLen)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.PadRightString"
    Resume PROC_EXIT
End Function

Public Function SmartCapitalize(ByVal strOriginal As String, Optional ByVal fAllowAllCaps As Boolean = False) As String
    ' Comments: Capitalize words but not small words that are not the first word of the phrase (e.g. the, by, of, etc.)
    '           Also handles capitalization of letters after Mc and O' (e.g. McDonald or O'Donnell)
    ' In      : strOriginal         String to modify
    '           fAllowAllCaps       True avoids adjusting words that are in all CAPS (defaults to False)
    ' Returns : Proper Case phrase
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Const cstrSeparators As String = " ',.?:[]!@#$%^&*()-+=|~\/<>"
    Dim strPhrase As String
    Dim strNew As String
    Dim strWord As String
    Dim intLength As Integer
    Dim intChar As Integer
    Dim strChrTmp As String
    Dim strTest As String
    Dim fWord As Boolean

    If fAllowAllCaps Then
        strPhrase = strOriginal
    Else
        ' Convert string to all lower case
        strPhrase = LCase$(strOriginal)
    End If

    strNew = ""
    strWord = ""

    intLength = Len(strPhrase)
    For intChar = 1 To intLength
        ' Examing each character
        strChrTmp = Mid$(strPhrase, intChar, 1)

        ' See if the character is a separator or the end of the line
        If (InStr(cstrSeparators, strChrTmp) > 0) Or (intChar = intLength) Then
            ' If the word ends, fWord becomes True
            fWord = False
            If (intChar = intLength) Then
                ' End of phrase, we finished the last word
                fWord = True
            Else
                ' Handle apostrophes (e.g don't, person's, etc.) where the letter after the apostrophe is not capitalized, so it's not the end of the word
                ' But there are situations where ' represents the beginning or end of a quote
                If strChrTmp = "'" Then
                    ' See if this is the beginning of a quote
                    If intChar = 1 Then
                        ' If it's the first character, this is the beginning of a quote
                        fWord = True
                    Else
                        ' If the previous caracter is a separator, this is the beginning of a quote,
                        ' so consider this the end of the word, and the next letter is capitalized.
                        strTest = Mid$(strPhrase, intChar - 1, 1)
                        fWord = (InStr(cstrSeparators, strTest) > 0)
                    End If

                    If Not fWord Then
                        ' If the next letter is s or t and the following character is a separator or end of phrase, we're not at the end of the word
                        strTest = Mid$(strPhrase, intChar + 1, 1)
                        Select Case strTest
                            Case "s", "t"
                                If intChar + 1 = intLength Then
                                    ' Letter is the end of the phrase, so we're not done with the word at the apostrophe
                                    fWord = False
                                Else
                                    fWord = (InStr(cstrSeparators, Mid$(strPhrase, intChar + 2, 1)) = 0)
                                End If
                        End Select
                    End If
                Else
                    fWord = True
                End If
            End If

            If fWord Then
                If fAllowAllCaps And StrComp(strWord, UCase$(strWord), vbBinaryCompare) = 0 Then
                    ' Do not adjust word if it's all CAPS
                Else
                    Select Case strWord
                            ' List of words you do not want to capitalize unless it's at the beginning of the phrase
                        Case "a", "an", "the", "of", "in", "at", "and", "to", "on", "by", "for", "de":
                            ' These words are kept in lower case
                            If strNew = "" Then
                                ' If at the beginning of the line, convert to proper case
                                strWord = strConv(strWord, vbProperCase)
                            End If

                        Case Else:
                            Select Case Left$(strWord, 2)
                                Case "Mc", "O'"
                                    ' Handle names beginning with Mc or O'
                                    strWord = strConv(Left$(strWord, 2), vbProperCase) & strConv(Right$(strWord, Len(strWord) - 2), vbProperCase)
                                Case Else
                                    strWord = strConv(strWord, vbProperCase)
                            End Select
                    End Select
                End If
                strNew = strNew & strWord & strChrTmp
                strWord = ""
            Else
                ' Add the character to the current word
                strWord = strWord & strChrTmp
            End If
        Else
            ' Add the character to the current word
            strWord = strWord & strChrTmp
        End If
    Next intChar

    SmartCapitalize = strNew

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.SmartCapitalize"
    Resume PROC_EXIT
End Function

Public Function StringToArray(ByVal strText As String, Optional chrDelimit As String = ";", Optional lngLimit As Long = -1, Optional eCompare As VbCompareMethod = vbBinaryCompare) As Variant
    ' Comments: Uses the Split() function to create a one-dimensional Array from a string.
    ' Params  : strText       The source String to split into an Array.
    '           chrDelimit    Optional. String character used to identify substring limits. If omitted, the space character (";")
    '                         is assumed to be the chrDelimit. If chrDelimit is a zero-length string, a single-element array
    '                         containing the entire expression string is returned.
    '           lngLimit      Optional. Number of substrings to be returned; –1 indicates that all substrings are returned.
    '           Compare       Optional. Numeric value indicating the kind of comparison to use when evaluating substrings.
    '                         See MS Access Help for VbCompareMethod.
    ' Returns : A zero-based, one-dimensional variant type array containing a specified number of substrings.
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    StringToArray = Split(strText, chrDelimit, lngLimit, eCompare)

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.StringToArray"
    Resume PROC_EXIT
End Function

Public Function StringToCollection(ByVal strExpression As String, ByVal strDelimiter As String) As Collection
    ' Comments: Splits a String into collection items using the specified Delimiter
    ' Params  : strExpression     String to parse
    '           strDelimiter      Delimiter character to separate the phrases
    ' Returns : Collection
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim col As Collection
    Dim astrWords() As String
    Dim intCounter As Integer

    Set col = New Collection

    ' Parse each phrase by the delimiter into an array
    astrWords = Split(strExpression, strDelimiter)

    ' Assign each elment to the collection
    For intCounter = 0 To UBound(astrWords)
        col.Add astrWords(intCounter)
    Next intCounter

    ' Assign the collection as the return value
    Set StringToCollection = col

    Set col = Nothing

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.StringToCollection"
    Resume PROC_EXIT
End Function

Public Function StripChars(ByVal strText As String, ByVal strStrip As String) As String
    ' Comments: Removes the specified character from a string
    ' Params  : strText       String to modify
    '           strStrip      Character(s) to remove
    ' Returns : Modified string
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    StripChars = Replace(strText, strStrip, "")

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.StripChars"
    Resume PROC_EXIT
End Function

Public Function TrimNulls(ByVal strText As String) As String
    ' Comments: Removes the null character and padding from a null-terminated string
    ' Params  : strText     Value to parse
    ' Returns : Parsed string (the passed string terminated at the first null)
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim intPos As Integer

    intPos = InStr(strText, vbNullChar)

    If intPos = 0 Then
        ' No nulls in the string, just return it as is
        TrimNulls = strText
    Else
        If intPos = 1 Then
            ' If the null character is at the first position, the
            ' entire string is a null string, so return a zero-length string
            TrimNulls = ""
        Else
            ' Not at the first position, so return the contents up
            ' to the occurrence of the null character
            TrimNulls = Left$(strText, intPos - 1)
        End If
    End If

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.TrimNulls"
    Resume PROC_EXIT
End Function

Public Function ValidateZipCode(ByVal strZip As String) As String
    ' Comments: Validates and cleans the supplied zip code.
    '           Note that this is a format check only. It doesn't check to see if the actual zip code exists.
    ' Params  : strZip      Zip code to check
    ' Returns : Cleaned zip code or "<error>" if the supplied value is an invalid zip code
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Dim strTmp As String
    Dim strReturn As String

    strTmp = strZip

    If IsNull(strTmp) Then
        ' Can't be null
        strReturn = "<error>"
    Else
        If ContainsAlpha(strTmp) Then
            ' If it contains any alpha characters, it isn't valid
            strReturn = "<error>"
        Else
            ' Clean the string
            strTmp = StripChars(strTmp, ")")
            strTmp = StripChars(strTmp, "(")
            strTmp = StripChars(strTmp, "-")
            strTmp = StripChars(strTmp, " ")
            ' Format the string
            Select Case Len(strTmp)
                Case 5
                    strReturn = Format$(strTmp, "@@@@@")
                Case 9
                    strReturn = Format$(strTmp, "@@@@@-@@@@")
                Case Else
                    strReturn = "<error>"
            End Select
        End If
    End If

    ValidateZipCode = strReturn

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.ValidateZipCode"
    Resume PROC_EXIT
End Function

Public Function WordsToArray(ByVal strText As String, ByRef astrWords() As String) As Long
    ' Comments: Returns the number of words separated by a variety of separators.
    '           This procedure expects each word to be separated by one space. Multiple spaces between words cannot be parsed by this routine.
    ' Params  : strText           String to count words in
    ' Sets    : astrWords()       Array of words that's created (0-based)
    ' Returns : Number of words
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Const cstrSeparators As String = " ,.?:;!^&*-+=|\/"
    Dim intWord As Integer
    Dim intLength As Integer
    Dim intChar As Integer
    Dim strChrTmp As String
    Dim strWord As String
    Dim fIsWord As Boolean
    Dim intPos As Integer

    intWord = 0
    intLength = Len(strText)
    strWord = ""
    For intChar = 1 To intLength
        ' Examine each character
        strChrTmp = Mid$(strText, intChar, 1)
        intPos = InStr(cstrSeparators, strChrTmp)

        ' See if the character is a separator or the end of the line
        fIsWord = False
        If (intChar = intLength) Then
            fIsWord = True
            If intPos = 0 Then
                strWord = strWord & strChrTmp
            End If
        ElseIf (intPos > 0) Then
            If strWord <> "" Then
                fIsWord = True
            End If
        End If

        If fIsWord Then
            ReDim Preserve astrWords(intWord)
            astrWords(intWord) = strWord
            strWord = ""

            intWord = intWord + 1
        ElseIf (intPos = 0) Then
            strWord = strWord & strChrTmp
        End If
    Next intChar

    WordsToArray = intWord

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.WordsToArray"
    Resume PROC_EXIT
End Function

Public Function WordsToArraySimple(ByVal strText As String, ByVal strDelim As String, ByRef astrWords() As String) As Long
    ' Comments: Converts the passed string to an array of words, delimited by the specified character
    ' Params  : strText           String to count words in
    '           strDelim          Delimiter to use to separate words (for example, a space " ")
    ' Sets    : astrWords()       Array of words that's created (0-based)
    ' Returns : Number of words
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    astrWords = Split(strText, strDelim)

    WordsToArraySimple = UBound(astrWords) + 1

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.WordsToArraySimple"
    Resume PROC_EXIT
End Function

Public Function WrapTextToArray(ByVal strText As String, ByVal intWrapLength As Integer, ByRef astrLines() As String) As Integer
    ' Comments: Wraps the input string into an array
    ' Params  : strText         Text to wrap
    '           intWrapLength   Max line length
    ' Sets    : astrLines()     Array of lines to create (0 based)
    ' Returns : Number of wrapped lines
    ' Source  : Total Visual SourceBook

    On Error GoTo PROC_ERR

    Const cstrSeparator As String = " .,)=+*-/\^<>]|?:!&"
    Dim strRemain As String
    Dim strNew As String
    Dim lngCounter As Long
    Dim lngLine As Long
    Dim strChrTmp As String * 1

    ' Set the line counter
    lngLine = 0
    strRemain = strText
    Do
        If Len(strRemain) <= intWrapLength Then
            ' If the input string is shorter than the max line length, there is no point in trying to wrap it
            strNew = strRemain
            strRemain = ""
        Else
            ' Get a chunk of text
            strNew = Left$(strRemain, intWrapLength + 1)
            ' Walk backwards to find the breaking point
            For lngCounter = Len(strNew) To 1 Step -1
                ' Get the current character
                strChrTmp = Mid$(strNew, lngCounter, 1)
                ' Are we on a breaking point?
                If InStr(cstrSeparator, strChrTmp) > 0 Then
                    ' Reformat the line
                    strNew = Left$(strNew, lngCounter)
                    strRemain = Right$(strRemain, Len(strRemain) - lngCounter)
                    Exit For
                End If
            Next lngCounter
            ' Are we on the first pass?
            If lngCounter = 0 Then
                strRemain = Right$(strRemain, Len(strRemain) - (intWrapLength + 1))
            End If
        End If

        ' Grow the array and add the line
        ReDim Preserve astrLines(lngLine)
        astrLines(lngLine) = strNew

        ' Increment the line counter
        lngLine = lngLine + 1

    Loop Until strRemain = ""

    ' Return the count of lines
    WrapTextToArray = lngLine

PROC_EXIT:
    Exit Function

PROC_ERR:
    MsgBox "Error: " & Err.Number & ". " & Err.Description, , "modStrings.WrapTextToArray"
    Resume PROC_EXIT
End Function

