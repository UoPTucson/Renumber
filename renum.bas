' Program: renumber
' Written by Genie with
' Guidance provided by R W Anderson
' RENUMBERER (v8.8) - Range Support + Error Recovery + Indentation + Comment Sync

On Error GoTo GlobalHandler ' Catch Permission Denied and other disk errors

'1 --- ENHANCED FILE SELECTION ---

GetSource:
ListFiles = 0
Do
    Cls: Color 15: Print "--- RENUMBERER PROJECT v8.8 ---": Color 7: Print
    If ListFiles Then
        ' If still not found, list all .BAS files and restart the loop
        Color 12: Print "File not found!": Color 7
        Print "Listing all available .BAS files:"
        Print "------------------------------------------------"
        Files "*.BAS"
        Print "------------------------------------------------"
    End If

    Input "Source File: ", inF$
    inF$ = UCase$(inF$)
    If inF$ = "" Then End

    ' 1. Check for file exactly as typed
    ' 2. Check for file with .BAS added
    ' 3. If neither exist, show the error and list files
    If _FileExists(inF$) Then
        Exit Do
    Else
        tryInF$ = inF$ + ".BAS"
        If _FileExists(tryInF$) Then
            inF$ = tryInF$
            Color 10: Print "Found file: "; inF$: Color 7
            Exit Do
        Else
            ListFiles = -1 ' Set flag for file List
        End If
    End If
Loop

' --- COMPRESSED BASIC DETECTION ---
' Check if the file is a tokenized binary (starts with 0xFF / 255)
Dim firstByte As _Unsigned _Byte
Open inF$ For Binary Access Read As #1
Get #1, 1, firstByte
Close #1

If firstByte = 255 Then
    Color 12: Print: Print "Error: '"; inF$; "' is a Compressed BASIC file."
    Print "Please save it as 'ASCII' or 'Plain Text' before renumbering.": Color 7
    Print "Press any key to choose another file..."
    Sleep: GoTo GetSource
End If

' --- 2-DIGIT AUTO-VERSIONING (CAPS ENFORCED) ---
Set_output:
extPos = InStr(inF$, ".")
If extPos > 0 Then baseName$ = Left$(inF$, extPos - 1) Else baseName$ = inF$

' --- Scan from right-to-left to find the start of a numeric "tail" ---
i = Len(baseName$)
digitStr$ = ""
While i > 0
    c$ = Mid$(baseName$, i, 1)
    If c$ >= "0" And c$ <= "9" Then
        digitStr$ = c$ + digitStr$
        i = i - 1
    Else
        ' Stop once we hit a non-digit (like 'V', '_', or a letter)
        Exit While
    End If
Wend

' --- Determine base name without the old version number ---
If Len(digitStr$) > 0 Then
    strippedBase$ = Left$(baseName$, i)
    vNum = Val(digitStr$) + 1 ' Increment Version number
Else
    strippedBase$ = baseName$
    vNum = 1
End If

' --- Increment version until we find a name that isn't taken ---
Do
    vStr$ = LTrim$(Str$(vNum))
    If Len(vStr$) < 2 Then vStr$ = "0" + vStr$ ' Force at least 2-digit format (01, 02, etc.)
    sug$ = UCase$(strippedBase$ + vStr$ + ".BAS")

    If _FileExists(sug$) = 0 Then Exit Do ' Found a name that isn't taken
    vNum = vNum + 1
Loop

Print "Output File (Enter for "; sug$; "): ";
Input "", outF$: If outF$ = "" Then outF$ = sug$
outF$ = UCase$(outF$) ' Ensure manual input is also capitalized

' --- Case-insensitive check to prevent overwriting source ---
If UCase$(inF$) = UCase$(outF$) Then
    Color 12: Print "Error: Output file must be different than Input file!": Color 7
    GoTo Set_output
End If

If _FileExists(outF$) Then
    Color 14: Print "Warning: File '"; outF$; "' already exists.";
    Input " Overwrite? (y/n): ", choice$
    If UCase$(choice$) <> "Y" Then GoTo Set_output
End If

' 2. INTERACTIVE INPUT LOOP
Do
    isValid = 0
    tLinesInRange& = 0

    Print: Color 14: Print "--- RENUMBERING OPTIONS ---": Color 7
    Input "Starting New Line Number (Default 100): ", startNum&: If startNum& = 0 Then startNum& = 100
    If startNum& < 1 Then Print "Let's try that again": GoTo continue

    Input "Increment/Step (Default 10): ", stepNum&: If stepNum& = 0 Then stepNum& = 10
    If stepNum& < 1 Then Print "Let's try that again": GoTo continue

    Print "--- RANGE SELECTION (0 for All) ---"
    Input "Start at original line: ", rangeStart&: If rangeStart& < 0 Then rangeStart& = 0
    If rangeStart& <> 0 Then
        Input "Stop at original line (Default End):  ", rangeStop&: If rangeStop& <= 0 Then rangeStop& = 999999
    Else
        rangeStop& = 0
    End If

    ' 3. PRE-SCAN THE SPECIFIC RANGE
    Print "Validating range..."
    Open inF$ For Input As #1
    Do While Not EOF(1)
        Line Input #1, L$
        ' Robust extraction to count lines correctly
        i = 1: Do While i <= Len(L$) And (Mid$(L$, i, 1) = " " Or Mid$(L$, i, 1) = Chr$(9)): i = i + 1: Loop
        num$ = ""
        Do While i <= Len(L$) And Mid$(L$, i, 1) >= "0" And Mid$(L$, i, 1) <= "9"
            num$ = num$ + Mid$(L$, i, 1): i = i + 1
        Loop
        v& = Val(num$)
        If v& > 0 Then
            If (rangeStart& = 0) Or (v& >= rangeStart& And (rangeStop& = 0 Or v& <= rangeStop&)) Then
                tLinesInRange& = tLinesInRange& + 1
            End If
        End If
    Loop
    Close #1

    ' 4. VALIDATION MATH
    lastLineValue& = startNum& + (tLinesInRange& - 1) * stepNum&

    If tLinesInRange& = 0 Then
        Color 12: Print "Warning: No lines found in that range!": Color 7
    ElseIf lastLineValue& > 65535 Then
        Color 12: Print: Print "!!! SAFETY WARNING: Possible 65535 Limit Exceeded !!!"
        Print "Ends at ="; lastLineValue&
        maxAllowedStep& = Int((65535 - startNum&) / tLinesInRange&)
        If maxAllowedStep& > 100 Then maxAllowedStep& = 100
        Print "SUGGESTION: Use a Step of"; maxAllowedStep&; " or less."
        Color 7: Input "Would you like to Continue, New limits, or Abort ", choice$: choice$ = Ucase$(LEFT$(choice$, 1))
        If choice$ = "C" Then isValid = -1
        If choice$ = "N" Then GoTo continue
        If choice$ = "A" Then GoTo GetSource
    Else
        isValid = -1
    End If
    continue:
Loop Until isValid = -1

' Make an Errorlog file:
Dim Shared JumpError$, ErrFound ' To communicate back from the Function
Open "RENUMBER.LOG" For Output As #3
Print #3, "--- RENUMBER ERROR LOG: "; Date$; " "; Time$; " ---"
Print #3, "Processing: "; inF$; " -> "; outF$
ErrFound = 0

Print: Print "Verified. Mapping"; tLinesInRange&; "lines and building file..."

' 5. PASS 2: MAPPING & RECONSTRUCT
ReDim O&(tLinesInRange& + 10), N&(tLinesInRange& + 10)
count = 0: currentNew& = startNum&

Open inF$ For Input As #1
Do While Not EOF(1)
    Line Input #1, L$
    ' UPDATED: Skip both Spaces and Tabs during mapping
    i = 1: Do While i <= Len(L$) And (Mid$(L$, i, 1) = " " Or Mid$(L$, i, 1) = Chr$(9)): i = i + 1: Loop
    num$ = ""
    Do While i <= Len(L$) And Mid$(L$, i, 1) >= "0" And Mid$(L$, i, 1) <= "9"
        num$ = num$ + Mid$(L$, i, 1): i = i + 1
    Loop
    v& = Val(num$)
    If v& > 0 Then
        If (rangeStart& = 0) Or (v& >= rangeStart& And (rangeStop& = 0 Or v& <= rangeStop&)) Then
            count = count + 1
            O&(count) = v&: N&(count) = currentNew&
            currentNew& = currentNew& + stepNum&
        End If
    End If
Loop
Close #1

' --- BUILD THE FINAL FILE ---
physicalLine = 0
Open outF$ For Output As #2
Open inF$ For Input As #1
Do While Not EOF(1)
    physicalLine = physicalLine + 1 ' Count the Physical lines even if blank
    JumpError$ = "" ' Reset for this line
    leadSpaces$ = "" ' Reset leading space buffer for every single line
    Line Input #1, L$

    If LTrim$(RTrim$(L$)) = "" Then Print #2, "": GoTo SkipLine

    ' Identify leading (Spaces or Tabs) and line number and the rest of the line
    i = 1
    Do While i <= Len(L$) And (Mid$(L$, i, 1) = " " Or Mid$(L$, i, 1) = Chr$(9))
        ' Check for Space (32) or Tab (9)
        If c$ = " " Or c$ = Chr$(9) Then
            leadSpaces$ = leadSpaces$ + c$ ' Capture the Space or Tab
            i = i + 1
        Else
            ' Exit as soon as we hit a line number or code
            Exit Do
        End If
    Loop

    oldHead$ = ""
    Do While i <= Len(L$) And Mid$(L$, i, 1) >= "0" And Mid$(L$, i, 1) <= "9"
        oldHead$ = oldHead$ + Mid$(L$, i, 1)
        i = i + 1
    Loop

    ' codeBody$ is everything after the line number (e.g., '20 Print... or  Print...)
    codeBody$ = Mid$(L$, i)

    newHead$ = ""
    If oldHead$ <> "" Then
        v& = Val(oldHead$)
        ' Check if this specific line number needs to be updated
        For k = 1 To count
            If O&(k) = v& Then
                newHead$ = LTrim$(Str$(N&(k)))
                Exit For
            End If
        Next k
    End If

    ' We run ProcessJumps on EVERY line's body, whether it starts with a quote or not.
    ' This ensures 'GOTO 40 becomes 'GOTO 50 even inside a comment.
    finalBody$ = ProcessJumps$(codeBody$, count, O&(), N&())

    ' Write to log if an error was flagged
    If JumpError$ <> "" Then
        Print #3, "Line"; physicalLine; ": "; JumpError$
        ErrFound = ErrFound + 1 ' Increment Error flag
        '        Print     "Line"; physicalLine; ": "; JumpError$ ' Debug
    End If

    If newHead$ <> "" Then
        ' UPDATED: Prepend leadSpaces$ to keep the original indentation before the number
        ' Print the new number + the processed body (preserving the ' if it was there)
        Print #2, leadSpaces$; newHead$; finalBody$
    Else
        ' If the line had no number (rare in old BASIC), still process jumps just in case
        ' UPDATED: Using L$ directly here preserves the spaces found in the original line
        Print #2, ProcessJumps$(L$, count, O&(), N&())
    End If

    SkipLine:
Loop
Close #1: Close #2: Close #3 ' Close files
If ErrFound = 0 Then
    Kill ("RENUMBER.LOG")
    Color 10: Print " Done! File saved as: "; outF$: Color 7
Else
    Color 10: Print " Done! File saved as: "; outF$; " With "; ErrFound; " Errors, see RENUMBER.LOG": Color 7
End If

'Color 10: Print " Done! Launching Notepad++...": Color 7
'Shell "start notepad++ " + outF$
End

' --- ERROR TRAPPING FOR PERMISSION DENIED ---

GlobalHandler:
errNum = Err
Color 12: Print: Print "--- SYSTEM ERROR ---"
If errNum = 70 Then
    Print "Permission Denied! The file '"; outF$; "' might be open in another program."
    Print "Close the file and press any key to try again."
    Sleep: Resume
ElseIf errNum = 53 Then
    Print "Source file disappeared during processing."
    Resume GetSource
Else
    Print "Error"; errNum; " occurred at line"; _ErrorLine
    End
End If

' --- SUBROUTINES & FUNCTIONS ---

Function ProcessJumps$ (txt$, total, oldArr&(), newArr&())
    res$ = txt$

    ' --- QUOTE MASKING ---
    ' We create a version of the string where quoted text is replaced by spaces.
    ' This prevents the keyword search from finding "GOTO" inside PRINT statements.
    mask$ = res$
    inQuotes = 0
    For m = 1 To Len(mask$)
        c$ = Mid$(mask$, m, 1)
        If c$ = Chr$(34) Then
            inQuotes = Not inQuotes
            Mid$(mask$, m, 1) = " " ' Mask the quote character
        ElseIf inQuotes Then
            Mid$(mask$, m, 1) = " " ' Mask the character inside quotes
        End If
    Next m

    ' Keywords that precede line numbers (including REM and ' for commented-out code)
    Keywords = 12
    Dim k$(Keywords)
    k$(1) = "GOTO ": k$(2) = "GOSUB ": k$(3) = "THEN ": k$(4) = "ELSE "
    k$(5) = "RESTORE ": k$(6) = "RUN ": k$(7) = "RESUME ": k$(8) = "ERROR GOTO "
    k$(9) = "LIST ": k$(10) = "REM ": k$(11) = "'": k$(12) = "ERL "

    For i = 1 To Keywords
        ' Search the MASK to find the keyword location
        p = InStr(UCase$(mask$), k$(i))
        Do While p > 0
            ' Find the start of the number immediately following the keyword
            ptr = p + Len(k$(i))

            ' Sub-loop to handle comma-separated lists (e.g., ON X GOTO 10, 20, 30)
            Do
                ' Skip any leading spaces and Skip spaces after keyword or comma
                Do While ptr <= Len(res$) And (Mid$(res$, ptr, 1) = " " Or Mid$(res$, ptr, 1) = Chr$(9))
                    ptr = ptr + 1
                Loop

                ' Extract potential line number
                numStr$ = ""
                tempPtr = ptr
                Do While tempPtr <= Len(res$) And Mid$(res$, tempPtr, 1) >= "0" And Mid$(res$, tempPtr, 1) <= "9"
                    numStr$ = numStr$ + Mid$(res$, tempPtr, 1)
                    tempPtr = tempPtr + 1
                Loop

                ' If we found a number, check if it's in our renumbering map
                If numStr$ <> "" Then
                    v& = Val(numStr$)
                    found = 0
                    For m = 1 To total
                        If oldArr&(m) = v& Then
                            newNum$ = LTrim$(Str$(newArr&(m)))
                            ' Splice in the new number and discard the ENTIRE old number string
                            res$ = Left$(res$, ptr - 1) + newNum$ + Mid$(res$, tempPtr)
                            
                            ' SYNC THE MASK: Replace the old number area with spaces to keep pointers aligned
                            mask$ = Left$(mask$, ptr - 1) + Space$(Len(newNum$)) + Mid$(mask$, tempPtr)
                            
                            ' Move pointer past the newly inserted number to avoid infinite loops
                            ptr = ptr + Len(newNum$)
                            found = -1
                            Exit For
                        End If
                    Next m
                    
                    ' If the target wasn't found in the renumbering map
                    If Not found Then
                        JumpError$ = JumpError$ + " [Target " + numStr$ + " not found]"
                        ptr = tempPtr ' Even if not found, move ptr past the old number
                    End If
                Else
                    Exit Do ' No number found at ptr, exit the comma loop
                End If

                ' --- COMMA HANDLING ---
                ' Look ahead to see if there is a comma before the next keyword
                checkComma = ptr
                Do While checkComma <= Len(res$) And (Mid$(res$, checkComma, 1) = " " Or Mid$(res$, checkComma, 1) = Chr$(9))
                    checkComma = checkComma + 1
                Loop

                If checkComma <= Len(res$) And Mid$(res$, checkComma, 1) = "," Then
                    ptr = checkComma + 1 ' Move past comma and stay in the "Do" loop
                Else
                    Exit Do ' No comma, end of the list for this keyword
                End If
            Loop

            p = InStr(ptr, UCase$(mask$), k$(i)) ' Search for next instance of this keyword in the MASK
        Loop
    Next i
    ProcessJumps$ = res$
End Function
