Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.Globalization
Imports System.IO
Imports System.Text.RegularExpressions
Imports System.Web.Script.Serialization
Imports System.Windows.Forms

Module Program

    <STAThread()>
    Sub Main(args As String())
        Application.EnableVisualStyles()
        Application.SetCompatibleTextRenderingDefault(False)

        If args.Length = 0 OrElse Not File.Exists(args(0)) Then
            MessageBox.Show("実行するスクリプトファイルのパスを引数に指定してください。", "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Return
        End If

        Dim engine As ScriptInterpreter = Nothing
        Try
            Dim scriptPath As String = Path.GetFullPath(args(0))
            Dim baseDir As String = Path.GetDirectoryName(scriptPath)
            Dim lines As String() = File.ReadAllLines(scriptPath)

            engine = New ScriptInterpreter(baseDir)
            engine.Execute(lines)

            If Not engine.ExitRequested AndAlso engine.TargetForm IsNot Nothing AndAlso Not engine.TargetForm.IsDisposed Then
                Application.Run(engine.TargetForm)
            End If
        Catch ex As Exception
            If engine IsNot Nothing Then
                engine.HandleRuntimeError(ex)
            Else
                MessageBox.Show("実行時エラー:" & vbCrLf & ex.Message, "インタプリタエラー", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End If
        End Try
    End Sub

End Module

''' <summary>
''' エラー制御モード
''' </summary>
Public Enum ErrorControlMode
    ExitPopup = 0        ' ポップアップ表示して終了
    ExitSilent = 1       ' ポップアップ表示無しで終了
    ContinuePopup = 2    ' ポップアップ表示してエラーメッセージを変数に格納して続行
    ContinueSilent = 3   ' ポップアップ表示無しでエラーメッセージを変数に格納して処理続行
End Enum

''' <summary>
''' サブルーチン範囲・引数情報
''' </summary>
Public Class SubRoutineInfo
    Public Property Name As String
    Public Property Parameters As List(Of String)
    Public Property StartLine As Integer
    Public Property EndLine As Integer
End Class

''' <summary>
''' スクリプト用1次元配列（下限・上限インデックス対応）
''' </summary>
Public Class ScriptArray
    Private _items As Object()

    Public Property LowerBound As Integer
    Public Property UpperBound As Integer

    Public Sub New(lowerBound As Integer, upperBound As Integer)
        If upperBound < lowerBound - 1 Then
            Throw New ArgumentException("配列の上限値が不正です。")
        End If
        Me.LowerBound = lowerBound
        Me.UpperBound = upperBound
        Dim length = Math.Max(0, upperBound - lowerBound + 1)
        _items = New Object(length - 1) {}
    End Sub

    Default Public Property Item(index As Integer) As Object
        Get
            If index < LowerBound OrElse index > UpperBound Then
                Throw New IndexOutOfRangeException($"配列インデックスが範囲外です: {index} ({LowerBound}..{UpperBound})")
            End If
            Return _items(index - LowerBound)
        End Get
        Set(value As Object)
            If index < LowerBound OrElse index > UpperBound Then
                Throw New IndexOutOfRangeException($"配列インデックスが範囲外です: {index} ({LowerBound}..{UpperBound})")
            End If
            _items(index - LowerBound) = value
        End Set
    End Property

    Public Sub ResizeArray(newUpper As Integer, Optional newLower As Integer? = Nothing)
        Dim targetLower = If(newLower.HasValue, newLower.Value, LowerBound)
        If newUpper < targetLower - 1 Then
            Throw New ArgumentException("ReDim の上限値が不正です。")
        End If

        Dim newLength = Math.Max(0, newUpper - targetLower + 1)
        Dim newItems = New Object(newLength - 1) {}

        For idx = Math.Max(LowerBound, targetLower) To Math.Min(UpperBound, newUpper)
            newItems(idx - targetLower) = _items(idx - LowerBound)
        Next

        _items = newItems
        LowerBound = targetLower
        UpperBound = newUpper
    End Sub

    Public Function ToByteArray() As Byte()
        Dim count = Math.Max(0, UpperBound - LowerBound + 1)
        Dim bytes(count - 1) As Byte
        For i = 0 To count - 1
            Dim rawVal = _items(i)
            Dim numVal As Integer = If(rawVal Is Nothing, 0, Convert.ToInt32(Math.Floor(Convert.ToDouble(rawVal))))
            If numVal < 0 OrElse numVal > 255 Then
                Throw New OverflowException($"バイト値の範囲外です (0..255): {numVal}")
            End If
            bytes(i) = CByte(numVal)
        Next
        Return bytes
    End Function

    Public Shared Function FromByteArray(bytes As Byte()) As ScriptArray
        If bytes Is Nothing OrElse bytes.Length = 0 Then
            Return New ScriptArray(0, -1)
        End If
        Dim arr As New ScriptArray(0, bytes.Length - 1)
        For i = 0 To bytes.Length - 1
            arr(i) = CInt(bytes(i))
        Next
        Return arr
    End Function
End Class

''' <summary>
''' 簡易スクリプトインタプリタ本体
''' </summary>
Public Class ScriptInterpreter
    Private ReadOnly _baseDir As String
    Private ReadOnly _variables As New Dictionary(Of String, Object)(StringComparer.OrdinalIgnoreCase)
    Private ReadOnly _controls As New Dictionary(Of String, Control)(StringComparer.OrdinalIgnoreCase)
    Private ReadOnly _subRoutines As New Dictionary(Of String, SubRoutineInfo)(StringComparer.OrdinalIgnoreCase)
    Private ReadOnly _rng As New Random()
    Private _lines As List(Of String)
    Private _lineNumbers As List(Of Integer)
    Private _returnFromSub As Boolean = False
    Private _textEncoding As System.Text.Encoding = New System.Text.UTF8Encoding(False)
    Private _switchingForm As Boolean = False

    Public Property TargetForm As Form
    Public Property ExitRequested As Boolean = False
    Public Property CurrentErrorMode As ErrorControlMode = ErrorControlMode.ExitPopup
    Public Property ErrorVariableName As String = "LastError"
    Public Property ErrorLineVariableName As String = "LastErrorLine"

    Public Sub New(baseDir As String)
        _baseDir = baseDir
        _variables(ErrorVariableName) = ""
        _variables(ErrorLineVariableName) = 0
    End Sub

    Public Sub Execute(rawLines As String())
        _returnFromSub = False
        ExitRequested = False

        ' 空行とコメント(')を除去して整形（元の1始まり行番号も保持）
        _lines = New List(Of String)
        _lineNumbers = New List(Of Integer)
        For rawIdx = 0 To rawLines.Length - 1
            Dim trimmed = rawLines(rawIdx).Trim()
            If trimmed <> "" AndAlso Not trimmed.StartsWith("'") Then
                _lines.Add(trimmed)
                _lineNumbers.Add(rawIdx + 1)
            End If
        Next

        ' Sub ... End Sub の位置を事前登録
        RegisterSubRoutines()

        ' トップレベル文を実行（Sub 定義ブロックはスキップ）
        ExecuteBlock(_lines, 0, _lines.Count - 1)
    End Sub

    Private Function GetScriptLineNumber(lineIndex As Integer) As Integer
        If _lineNumbers IsNot Nothing AndAlso lineIndex >= 0 AndAlso lineIndex < _lineNumbers.Count Then
            Return _lineNumbers(lineIndex)
        End If
        Return If(lineIndex >= 0, lineIndex + 1, 0)
    End Function

    ''' <summary>
    ''' エラー制御モードの解析
    ''' </summary>
    Public Function ParseErrorMode(rawMode As Object) As ErrorControlMode
        If rawMode Is Nothing Then
            Throw New ArgumentException("ErrorMode が指定されていません。")
        End If

        Dim s = Convert.ToString(rawMode).Trim()
        Select Case s.ToLowerInvariant().Replace("_", "").Replace("-", "").Replace(" ", "")
            Case "0", "exitpopup", "popupexit"
                Return ErrorControlMode.ExitPopup
            Case "1", "exitsilent", "silentexit", "noexitpopup"
                Return ErrorControlMode.ExitSilent
            Case "2", "continuepopup", "popupcontinue"
                Return ErrorControlMode.ContinuePopup
            Case "3", "continuesilent", "silentcontinue", "nocontinuepopup"
                Return ErrorControlMode.ContinueSilent
            Case Else
                Throw New ArgumentException($"不明な ErrorMode です: {s} (ExitPopup / ExitSilent / ContinuePopup / ContinueSilent)")
        End Select
    End Function

    ''' <summary>
    ''' ランタイムエラーの制御（続行可能なら True、終了すべきなら False を返す）
    ''' </summary>
    Public Function HandleRuntimeError(ex As Exception, Optional lineNumber As Integer = 0) As Boolean
        Dim errMsg = If(ex Is Nothing, "", ex.Message)
        _variables(ErrorVariableName) = errMsg
        _variables(ErrorLineVariableName) = lineNumber

        Dim lineInfo = If(lineNumber > 0, $" (行 {lineNumber})", "")

        Select Case CurrentErrorMode
            Case ErrorControlMode.ExitPopup
                MessageBox.Show($"実行時エラー{lineInfo}:" & vbCrLf & errMsg, "インタプリタエラー", MessageBoxButtons.OK, MessageBoxIcon.Error)
                RequestProgramExit()
                Return False

            Case ErrorControlMode.ExitSilent
                RequestProgramExit()
                Return False

            Case ErrorControlMode.ContinuePopup
                MessageBox.Show($"実行時エラー（処理続行）{lineInfo}:" & vbCrLf & errMsg, "エラー通知", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return True

            Case ErrorControlMode.ContinueSilent
                Return True

            Case Else
                MessageBox.Show($"実行時エラー{lineInfo}:" & vbCrLf & errMsg, "インタプリタエラー", MessageBoxButtons.OK, MessageBoxIcon.Error)
                RequestProgramExit()
                Return False
        End Select
    End Function

    ''' <summary>
    ''' スクリプト内の Sub 定義をスキャンして登録（引数リスト対応）
    ''' </summary>
    Private Sub RegisterSubRoutines()
        _subRoutines.Clear()
        Dim i As Integer = 0
        While i < _lines.Count
            Dim line = _lines(i)
            Dim m = Regex.Match(line, "^Sub\s+([a-zA-Z_][a-zA-Z0-9_]*)(?:\s*\((.*)\))?$", RegexOptions.IgnoreCase)
            If m.Success Then
                Dim subName = m.Groups(1).Value
                Dim paramList As New List(Of String)
                If m.Groups(2).Success AndAlso m.Groups(2).Value.Trim() <> "" Then
                    For Each rawParam In m.Groups(2).Value.Split(","c)
                        Dim pName = rawParam.Trim()
                        If pName <> "" Then paramList.Add(pName)
                    Next
                End If

                Dim endSubIdx = FindMatchingEndSub(_lines, i, _lines.Count - 1)
                _subRoutines(subName) = New SubRoutineInfo With {
                    .Name = subName,
                    .Parameters = paramList,
                    .StartLine = i + 1,
                    .EndLine = endSubIdx - 1
                }
                i = endSubIdx + 1
            Else
                i += 1
            End If
        End While
    End Sub

    ''' <summary>
    ''' 指定した Sub 名のサブルーチンを実行（引数受け渡し対応）
    ''' </summary>
    Public Overloads Sub InvokeSub(subName As String)
        InvokeSub(subName, New List(Of Object)())
    End Sub

    Public Overloads Sub InvokeSub(subName As String, callArgs As List(Of Object))
        If ExitRequested Then Return

        If Not _subRoutines.ContainsKey(subName) Then
            HandleRuntimeError(New Exception($"サブルーチン '{subName}' が見つかりません。"))
            Return
        End If

        Dim info = _subRoutines(subName)
        Dim savedValues As New Dictionary(Of String, Object)(StringComparer.OrdinalIgnoreCase)
        Dim existedKeys As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)

        For idx = 0 To info.Parameters.Count - 1
            Dim pName = info.Parameters(idx)
            If _variables.ContainsKey(pName) Then
                existedKeys.Add(pName)
                savedValues(pName) = _variables(pName)
            End If
            _variables(pName) = If(idx < callArgs.Count, callArgs(idx), Nothing)
        Next

        Dim prevReturnFlag = _returnFromSub
        _returnFromSub = False
        Try
            If info.StartLine <= info.EndLine Then
                ExecuteBlock(_lines, info.StartLine, info.EndLine)
            End If
        Finally
            _returnFromSub = prevReturnFlag
            For Each pName In info.Parameters
                If existedKeys.Contains(pName) Then
                    _variables(pName) = savedValues(pName)
                Else
                    _variables.Remove(pName)
                End If
            Next
        End Try
    End Sub

    ''' <summary>
    ''' プログラム全体の終了要求
    ''' </summary>
    Private Sub RequestProgramExit()
        ExitRequested = True
        _returnFromSub = True

        If TargetForm IsNot Nothing Then
            If TargetForm.InvokeRequired Then
                TargetForm.BeginInvoke(New Action(AddressOf CloseTargetForm))
            Else
                CloseTargetForm()
            End If
        End If
    End Sub

    Private Sub CloseTargetForm()
        If TargetForm IsNot Nothing AndAlso Not TargetForm.IsDisposed Then
            TargetForm.Close()
        End If
        Application.Exit()
    End Sub

    ''' <summary>
    ''' Form(path, [formname]) または Form = "path" の構文か判定
    ''' </summary>
    Private Function IsFormLoadStatement(line As String) As Boolean
        If Regex.IsMatch(line, "^Form\s*=", RegexOptions.IgnoreCase) Then
            Return True
        End If
        Dim m = Regex.Match(line, "^Form\s*\((.*)\)$", RegexOptions.IgnoreCase)
        Return m.Success
    End Function

    ''' <summary>
    ''' Form(path, [formname]) / Form = "path" の実行
    ''' </summary>
    Private Sub ExecuteFormLoadStatement(line As String)
        Dim jsonFileName As String = ""
        Dim targetFormName As String = Nothing

        Dim mCall = Regex.Match(line, "^Form\s*\((.*)\)$", RegexOptions.IgnoreCase)
        If mCall.Success Then
            Dim rawArgs = mCall.Groups(1).Value.Trim()
            If rawArgs = "" Then
                Throw New ArgumentException("Form にはファイルパスを指定してください。構文: Form(path, [formname])")
            End If

            Dim argParts = SplitTopLevelArgs(rawArgs)
            If argParts.Count < 1 OrElse argParts.Count > 2 Then
                Throw New ArgumentException("Form の引数が不正です。構文: Form(path, [formname])")
            End If

            Dim firstArgExpr = argParts(0).Trim()
            If firstArgExpr = "" Then
                Throw New ArgumentException("Form のパス引数が空です。")
            End If
            jsonFileName = Convert.ToString(EvaluateExpression(firstArgExpr))

            If argParts.Count = 2 Then
                Dim secondArgExpr = argParts(1).Trim()
                If secondArgExpr <> "" Then
                    Dim rawFormName = EvaluateExpression(secondArgExpr)
                    If rawFormName IsNot Nothing Then
                        targetFormName = Convert.ToString(rawFormName).Trim()
                    End If
                End If
            End If
        Else
            Dim exprStr = line.Substring(line.IndexOf("="c) + 1).Trim()
            jsonFileName = Convert.ToString(EvaluateExpression(exprStr))
        End If

        LoadFormFromJson(jsonFileName, targetFormName)
    End Sub

    ''' <summary>
    ''' 指定範囲の行ブロックを実行（エラーモードに応じた制御対応）
    ''' </summary>
    Private Sub ExecuteBlock(lines As List(Of String), startIdx As Integer, endIdx As Integer)
        Dim i As Integer = startIdx
        While i <= endIdx
            If ExitRequested OrElse _returnFromSub Then Exit While

            Dim line As String = lines(i)

            Try
                ' Sub 定義ブロックはトップレベル実行時にスキップ
                If Regex.IsMatch(line, "^Sub\s+[a-zA-Z_][a-zA-Z0-9_]*(?:\s*\(.*\))?$", RegexOptions.IgnoreCase) Then
                    i = FindMatchingEndSub(lines, i, endIdx) + 1
                    Continue While
                End If

                ' 0. Exit / Return 文
                If line.Equals("Exit", StringComparison.OrdinalIgnoreCase) Then
                    RequestProgramExit()
                    Exit While
                ElseIf line.Equals("Return", StringComparison.OrdinalIgnoreCase) Then
                    _returnFromSub = True
                    Exit While

                    ' 1. Form(path, [formname]) または Form = "xxx.json" の処理
                ElseIf IsFormLoadStatement(line) Then
                    ExecuteFormLoadStatement(line)
                    i += 1

                    ' 2. Dim 変数 / 配列宣言
                ElseIf line.StartsWith("Dim ", StringComparison.OrdinalIgnoreCase) Then
                    ExecuteDimStatement(line.Substring(4).Trim())
                    i += 1

                    ' 2b. ReDim 配列サイズ変更
                ElseIf line.StartsWith("ReDim ", StringComparison.OrdinalIgnoreCase) Then
                    ExecuteResizeArrayStatement(line.Substring(6).Trim())
                    i += 1

                    ' 3. For ループ
                ElseIf line.StartsWith("For ", StringComparison.OrdinalIgnoreCase) Then
                    Dim nextIdx = FindMatchingNext(lines, i, endIdx)
                    ExecuteForLoop(lines, i, nextIdx)
                    i = nextIdx + 1

                    ' 4. If 分岐
                ElseIf line.StartsWith("If ", StringComparison.OrdinalIgnoreCase) Then
                    Dim endIfIdx = FindMatchingEndIf(lines, i, endIdx)
                    ExecuteIfBlock(lines, i, endIfIdx)
                    i = endIfIdx + 1

                    ' 5. Call 関数名 / Call 関数名(引数...) または登録済み Sub の直接呼び出し
                ElseIf IsSubCallStatement(line) Then
                    ExecuteSubCallStatement(line)
                    i += 1

                    ' 6. 組み込み関数の単独文呼び出し
                ElseIf IsStandaloneFunctionCall(line) Then
                    EvaluateExpression(line)
                    i += 1

                    ' 7. 代入文 (ErrorMode / 変数 / 配列要素 / コントロール.プロパティ)
                ElseIf line.Contains("=") Then
                    Dim eqIdx = line.IndexOf("="c)
                    Dim lhs = line.Substring(0, eqIdx).Trim()
                    Dim rhs = line.Substring(eqIdx + 1).Trim()
                    Dim val = EvaluateExpression(rhs)

                    If lhs.Equals("ErrorMode", StringComparison.OrdinalIgnoreCase) Then
                        CurrentErrorMode = ParseErrorMode(val)
                    ElseIf lhs.Contains(".") Then
                        SetControlProperty(lhs, val)
                    Else
                        Dim mArr = Regex.Match(lhs, "^([a-zA-Z_][a-zA-Z0-9_]*)\((.+)\)$")
                        If mArr.Success Then
                            SetArrayElement(mArr.Groups(1).Value, mArr.Groups(2).Value.Trim(), val)
                        Else
                            _variables(lhs) = val
                        End If
                    End If
                    i += 1
                Else
                    Throw New Exception($"構文エラー: {line}")
                End If

            Catch ex As Exception
                Dim errLine = GetScriptLineNumber(i)
                If HandleRuntimeError(ex, errLine) Then
                    ' 続行モード時は現在の行をスキップして次の行へ進む
                    i += 1
                Else
                    Exit While
                End If
            End Try
        End While
    End Sub

    Private Sub ExecuteDimStatement(rest As String)
        Dim mArr = Regex.Match(rest, "^([a-zA-Z_][a-zA-Z0-9_]*)\s*\((.*)\)$")
        If mArr.Success Then
            Dim arrName = mArr.Groups(1).Value
            Dim boundSpec = mArr.Groups(2).Value.Trim()
            _variables(arrName) = CreateScriptArrayFromSpec(boundSpec)
            Return
        End If

        Dim eqIdx = rest.IndexOf("="c)
        If eqIdx > 0 Then
            Dim varName = rest.Substring(0, eqIdx).Trim()
            Dim exprStr = rest.Substring(eqIdx + 1).Trim()
            _variables(varName) = EvaluateExpression(exprStr)
        Else
            _variables(rest) = Nothing
        End If
    End Sub

    Private Sub ExecuteResizeArrayStatement(rest As String)
        Dim mArr = Regex.Match(rest, "^([a-zA-Z_][a-zA-Z0-9_]*)\s*\((.+)\)$")
        If Not mArr.Success Then
            Throw New Exception($"ReDim の構文が不正です: ReDim {rest}")
        End If

        Dim arrName = mArr.Groups(1).Value
        Dim boundSpec = mArr.Groups(2).Value.Trim()
        If Not _variables.ContainsKey(arrName) OrElse Not (TypeOf _variables(arrName) Is ScriptArray) Then
            Throw New Exception($"'{arrName}' は配列変数ではありません。")
        End If

        Dim arr = DirectCast(_variables(arrName), ScriptArray)
        Dim mRange = Regex.Match(boundSpec, "^(.+?)\s+To\s+(.+)$", RegexOptions.IgnoreCase)
        If mRange.Success Then
            Dim newLower = Convert.ToInt32(Math.Floor(Convert.ToDouble(EvaluateExpression(mRange.Groups(1).Value.Trim()))))
            Dim newUpper = Convert.ToInt32(Math.Floor(Convert.ToDouble(EvaluateExpression(mRange.Groups(2).Value.Trim()))))
            arr.ResizeArray(newUpper, newLower)
        Else
            Dim newUpper = Convert.ToInt32(Math.Floor(Convert.ToDouble(EvaluateExpression(boundSpec))))
            arr.ResizeArray(newUpper)
        End If
    End Sub

    Private Function CreateScriptArrayFromSpec(boundSpec As String) As ScriptArray
        If boundSpec = "" Then
            Return New ScriptArray(0, -1)
        End If

        Dim mRange = Regex.Match(boundSpec, "^(.+?)\s+To\s+(.+)$", RegexOptions.IgnoreCase)
        If mRange.Success Then
            Dim lowerBound = Convert.ToInt32(Math.Floor(Convert.ToDouble(EvaluateExpression(mRange.Groups(1).Value.Trim()))))
            Dim upperBound = Convert.ToInt32(Math.Floor(Convert.ToDouble(EvaluateExpression(mRange.Groups(2).Value.Trim()))))
            Return New ScriptArray(lowerBound, upperBound)
        End If

        Dim upper = Convert.ToInt32(Math.Floor(Convert.ToDouble(EvaluateExpression(boundSpec))))
        Return New ScriptArray(0, upper)
    End Function

    Private Sub SetArrayElement(arrName As String, indexExpr As String, value As Object)
        If Not _variables.ContainsKey(arrName) OrElse Not (TypeOf _variables(arrName) Is ScriptArray) Then
            Throw New Exception($"配列 '{arrName}' が見つかりません。")
        End If
        Dim arr = DirectCast(_variables(arrName), ScriptArray)
        Dim idx = Convert.ToInt32(Math.Floor(Convert.ToDouble(EvaluateExpression(indexExpr))))
        arr(idx) = value
    End Sub

    Private Function IsSubCallStatement(line As String) As Boolean
        Dim mCall = Regex.Match(line, "^Call\s+([a-zA-Z_][a-zA-Z0-9_]*)(?:\s*\((.*)\))?$", RegexOptions.IgnoreCase)
        If mCall.Success Then
            Return _subRoutines.ContainsKey(mCall.Groups(1).Value)
        End If

        If _subRoutines.ContainsKey(line.Trim()) Then
            Return True
        End If

        Dim mDirect = Regex.Match(line, "^([a-zA-Z_][a-zA-Z0-9_]*)\s*\((.*)\)$")
        If mDirect.Success Then
            Return _subRoutines.ContainsKey(mDirect.Groups(1).Value)
        End If

        Return False
    End Function

    Private Sub ExecuteSubCallStatement(line As String)
        Dim targetSub As String = ""
        Dim rawArgs As String = Nothing

        Dim mCall = Regex.Match(line, "^Call\s+([a-zA-Z_][a-zA-Z0-9_]*)(?:\s*\((.*)\))?$", RegexOptions.IgnoreCase)
        If mCall.Success Then
            targetSub = mCall.Groups(1).Value
            If mCall.Groups(2).Success Then rawArgs = mCall.Groups(2).Value
        Else
            Dim mDirect = Regex.Match(line, "^([a-zA-Z_][a-zA-Z0-9_]*)\s*\((.*)\)$")
            If mDirect.Success Then
                targetSub = mDirect.Groups(1).Value
                If mDirect.Groups(2).Success Then rawArgs = mDirect.Groups(2).Value
            Else
                targetSub = line.Trim()
            End If
        End If

        Dim evaluatedArgs As New List(Of Object)
        If rawArgs IsNot Nothing Then
            For Each argExpr In SplitTopLevelArgs(rawArgs)
                If argExpr.Trim() <> "" Then
                    evaluatedArgs.Add(EvaluateExpression(argExpr.Trim()))
                End If
            Next
        End If

        InvokeSub(targetSub, evaluatedArgs)
    End Sub

    Private Function SplitTopLevelArgs(rawArgs As String) As List(Of String)
        Dim result As New List(Of String)
        Dim depth As Integer = 0
        Dim inQuotes As Boolean = False
        Dim startPos As Integer = 0

        For idx = 0 To rawArgs.Length - 1
            Dim ch = rawArgs(idx)
            If ch = """"c Then
                inQuotes = Not inQuotes
            ElseIf Not inQuotes Then
                If ch = "("c Then
                    depth += 1
                ElseIf ch = ")"c Then
                    depth -= 1
                ElseIf ch = ","c AndAlso depth = 0 Then
                    result.Add(rawArgs.Substring(startPos, idx - startPos))
                    startPos = idx + 1
                End If
            End If
        Next

        result.Add(rawArgs.Substring(startPos))
        Return result
    End Function

    Private Function IsStandaloneFunctionCall(line As String) As Boolean
        Dim m = Regex.Match(line, "^([a-zA-Z_][a-zA-Z0-9_]*)\((.*)\)$")
        If Not m.Success Then Return False
        Dim funcName = m.Groups(1).Value
        Return IsBuiltInFunction(funcName)
    End Function

    Private Function IsBuiltInFunction(name As String) As Boolean
        Select Case name.ToLower()
            Case "msgbox", "cint", "cdbl", "cstr", "val", "len", "mid", "instr",
                 "encode", "readtext", "writetext", "appendtext",
                 "readbyte", "writebyte",
                 "process", "sleep", "exist", "chr", "asc",
                 "lbound", "ubound",
                 "errormode", "errorvar", "clearerror",
                 "rand", "datetime"
                Return True
            Case Else
                Return False
        End Select
    End Function

    Private Function InvokeBuiltInFunction(name As String, argsList As List(Of Object)) As Object
        Select Case name.ToLower()
            Case "msgbox"
                If argsList.Count < 1 Then Throw New Exception("MsgBox にはメッセージ引数が必要です。")
                Dim msg = If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0)))
                Dim title = If(argsList.Count >= 2 AndAlso argsList(1) IsNot Nothing, Convert.ToString(argsList(1)), "Message")
                Dim res = MessageBox.Show(msg, title, MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return res.ToString()

            Case "cint"
                If argsList.Count <> 1 Then Throw New Exception("CInt には引数が1つ必要です。")
                Return Convert.ToInt32(Math.Round(Convert.ToDouble(argsList(0))))

            Case "cdbl"
                If argsList.Count <> 1 Then Throw New Exception("CDbl には引数が1つ必要です。")
                Return Convert.ToDouble(argsList(0))

            Case "cstr"
                If argsList.Count <> 1 Then Throw New Exception("CStr には引数が1つ必要です。")
                Return If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0)))

            Case "val"
                If argsList.Count <> 1 Then Throw New Exception("Val には引数が1つ必要です。")
                If argsList(0) Is Nothing Then Return 0.0
                If TypeOf argsList(0) Is Double OrElse TypeOf argsList(0) Is Integer OrElse TypeOf argsList(0) Is Long Then
                    Return Convert.ToDouble(argsList(0))
                End If
                Dim s = Convert.ToString(argsList(0)).Trim()
                Dim m = Regex.Match(s, "^[+-]?\d+(\.\d+)?")
                If m.Success Then
                    Return Double.Parse(m.Value, Globalization.CultureInfo.InvariantCulture)
                End If
                Return 0.0

            Case "len"
                If argsList.Count <> 1 Then Throw New Exception("Len には引数が1つ必要です。")
                Return If(argsList(0) Is Nothing, 0, Convert.ToString(argsList(0)).Length)

            Case "mid"
                If argsList.Count < 2 OrElse argsList.Count > 3 Then
                    Throw New Exception("Mid には (文字列, 開始位置[, 文字数]) を指定してください。")
                End If
                Dim s = If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0)))
                Dim startPos = Convert.ToInt32(Math.Floor(Convert.ToDouble(argsList(1))))
                If startPos < 1 Then startPos = 1
                Dim zeroBasedStart = startPos - 1
                If zeroBasedStart >= s.Length Then Return ""

                If argsList.Count = 3 Then
                    Dim length = Convert.ToInt32(Math.Floor(Convert.ToDouble(argsList(2))))
                    If length <= 0 Then Return ""
                    Dim actualLen = Math.Min(length, s.Length - zeroBasedStart)
                    Return s.Substring(zeroBasedStart, actualLen)
                Else
                    Return s.Substring(zeroBasedStart)
                End If

            Case "instr"
                If argsList.Count <> 2 Then
                    Throw New Exception("InStr には (文字列, 検索文字列) を指定してください。")
                End If
                Dim targetStr = If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0)))
                Dim findStr = If(argsList(1) Is Nothing, "", Convert.ToString(argsList(1)))
                If findStr.Length = 0 Then Return 1
                Dim idx = targetStr.IndexOf(findStr, StringComparison.Ordinal)
                Return If(idx >= 0, idx + 1, 0)

            Case "encode"
                If argsList.Count <> 1 Then
                    Throw New Exception("Encode にはエンコード名を指定してください。")
                End If
                Dim encName = If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0)).Trim())
                _textEncoding = ResolveEncoding(encName)
                Return _textEncoding.WebName

            Case "readtext"
                If argsList.Count <> 1 Then
                    Throw New Exception("ReadText にはファイルパスを指定してください。")
                End If
                Dim targetPath = ResolveFilePath(If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0))))
                If Not File.Exists(targetPath) Then
                    Throw New FileNotFoundException($"テキストファイルが見つかりません: {targetPath}")
                End If
                Return File.ReadAllText(targetPath, _textEncoding)

            Case "writetext"
                If argsList.Count <> 2 Then
                    Throw New Exception("WriteText には (パス, 文字列) を指定してください。")
                End If
                Dim targetPath = ResolveFilePath(If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0))))
                Dim content = If(argsList(1) Is Nothing, "", Convert.ToString(argsList(1)))
                File.WriteAllText(targetPath, content, _textEncoding)
                Return True

            Case "appendtext"
                If argsList.Count <> 2 Then
                    Throw New Exception("AppendText には (パス, 文字列) を指定してください。")
                End If
                Dim targetPath = ResolveFilePath(If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0))))
                Dim content = If(argsList(1) Is Nothing, "", Convert.ToString(argsList(1)))
                File.AppendAllText(targetPath, content, _textEncoding)
                Return True

            Case "readbyte"
                If argsList.Count <> 1 Then
                    Throw New Exception("ReadByte にはファイルパスを指定してください。")
                End If
                Dim targetPath = ResolveFilePath(If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0))))
                If Not File.Exists(targetPath) Then
                    Throw New FileNotFoundException($"バイナリファイルが見つかりません: {targetPath}")
                End If
                Dim rawBytes = File.ReadAllBytes(targetPath)
                Return ScriptArray.FromByteArray(rawBytes)

            Case "writebyte"
                If argsList.Count <> 2 Then
                    Throw New Exception("WriteByte には (パス, 配列) を指定してください。")
                End If
                Dim targetPath = ResolveFilePath(If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0))))
                If Not (TypeOf argsList(1) Is ScriptArray) Then
                    Throw New ArgumentException("WriteByte の第2引数には配列を指定してください。")
                End If
                Dim byteArr = DirectCast(argsList(1), ScriptArray).ToByteArray()
                File.WriteAllBytes(targetPath, byteArr)
                Return True

            Case "process"
                If argsList.Count < 1 OrElse argsList.Count > 2 Then
                    Throw New Exception("Process には (パス[, 引数]) を指定してください。")
                End If
                Dim rawPath = If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0)).Trim())
                If String.IsNullOrWhiteSpace(rawPath) Then
                    Throw New ArgumentException("起動するプログラムのパスが空です。")
                End If

                Dim candidatePath = If(Path.IsPathRooted(rawPath), rawPath, Path.Combine(_baseDir, rawPath))
                Dim execTarget = If(File.Exists(candidatePath), candidatePath, rawPath)

                If argsList.Count = 2 Then
                    Dim procArgs = If(argsList(1) Is Nothing, "", Convert.ToString(argsList(1)))
                    System.Diagnostics.Process.Start(execTarget, procArgs)
                Else
                    System.Diagnostics.Process.Start(execTarget)
                End If
                Return True

            Case "sleep"
                If argsList.Count <> 1 Then
                    Throw New Exception("Sleep には待機時間（ミリ秒）を指定してください。")
                End If
                Dim ms = Convert.ToInt32(Math.Floor(Convert.ToDouble(argsList(0))))
                If ms <= 0 Then Return True

                Dim sw As Stopwatch = Stopwatch.StartNew()
                While sw.ElapsedMilliseconds < ms
                    If ExitRequested Then Exit While
                    Application.DoEvents()
                    Dim remaining = CInt(ms - sw.ElapsedMilliseconds)
                    If remaining > 0 Then
                        Threading.Thread.Sleep(Math.Min(15, remaining))
                    End If
                End While
                Return True

            Case "exist"
                If argsList.Count <> 1 Then
                    Throw New Exception("Exist にはファイルパスを指定してください。")
                End If
                Dim rawPath = If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0)))
                If String.IsNullOrWhiteSpace(rawPath) Then Return False
                Dim targetPath = ResolveFilePath(rawPath)
                Return File.Exists(targetPath)

            Case "chr"
                If argsList.Count <> 1 Then
                    Throw New Exception("CHR には文字コードを指定してください。")
                End If
                Dim code = Convert.ToInt32(Math.Floor(Convert.ToDouble(argsList(0))))
                If code < 0 OrElse code > &H10FFFF Then
                    Throw New ArgumentOutOfRangeException("code", $"文字コードが範囲外です: {code}")
                End If
                Return Char.ConvertFromUtf32(code)

            Case "asc"
                If argsList.Count <> 1 Then
                    Throw New Exception("ASC には文字列を指定してください。")
                End If
                Dim s = If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0)))
                If s.Length = 0 Then Return 0
                If s.Length >= 2 AndAlso Char.IsHighSurrogate(s(0)) AndAlso Char.IsLowSurrogate(s(1)) Then
                    Return Char.ConvertToUtf32(s(0), s(1))
                End If
                Return AscW(s(0))

            Case "lbound"
                If argsList.Count <> 1 OrElse Not (TypeOf argsList(0) Is ScriptArray) Then
                    Throw New Exception("LBound には配列を指定してください。")
                End If
                Return DirectCast(argsList(0), ScriptArray).LowerBound

            Case "ubound"
                If argsList.Count <> 1 OrElse Not (TypeOf argsList(0) Is ScriptArray) Then
                    Throw New Exception("UBound には配列を指定してください。")
                End If
                Return DirectCast(argsList(0), ScriptArray).UpperBound

            Case "errormode"
                If argsList.Count <> 1 Then
                    Throw New Exception("ErrorMode にはモードを指定してください。")
                End If
                CurrentErrorMode = ParseErrorMode(argsList(0))
                Return CurrentErrorMode.ToString()

            Case "errorvar"
                If argsList.Count <> 1 Then
                    Throw New Exception("ErrorVar にはエラー格納先の変数名を指定してください。")
                End If
                Dim varName = If(argsList(0) Is Nothing, "", Convert.ToString(argsList(0)).Trim())
                If String.IsNullOrWhiteSpace(varName) Then
                    Throw New ArgumentException("変数名が空です。")
                End If
                Dim prevMsg = If(_variables.ContainsKey(ErrorVariableName), _variables(ErrorVariableName), "")
                ErrorVariableName = varName
                If Not _variables.ContainsKey(ErrorVariableName) Then
                    _variables(ErrorVariableName) = prevMsg
                End If
                Return ErrorVariableName

            Case "clearerror"
                _variables(ErrorVariableName) = ""
                _variables(ErrorLineVariableName) = 0
                Return True

            Case "rand"
                If argsList.Count <> 2 Then
                    Throw New Exception("Rand には (min, max) の2つの引数を指定してください。")
                End If
                Dim minVal = Convert.ToInt32(Math.Floor(Convert.ToDouble(argsList(0))))
                Dim maxVal = Convert.ToInt32(Math.Floor(Convert.ToDouble(argsList(1))))
                If minVal > maxVal Then
                    Throw New ArgumentException($"Rand の min ({minVal}) が max ({maxVal}) を超えています。")
                End If
                If minVal = maxVal Then
                    Return minVal
                End If
                If maxVal = Integer.MaxValue Then
                    Dim span As Long = CLng(maxVal) - CLng(minVal) + 1L
                    Return CInt(CLng(minVal) + CLng(Math.Floor(_rng.NextDouble() * span)))
                End If
                Return _rng.Next(minVal, maxVal + 1)

            Case "datetime"
                If argsList.Count <> 0 Then
                    Throw New Exception("DateTime には引数を指定しないでください。")
                End If
                Return System.DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss", CultureInfo.InvariantCulture)

            Case Else
                Throw New Exception($"未定義の関数です: {name}")
        End Select
    End Function

    Private Function ResolveEncoding(encName As String) As System.Text.Encoding
        Select Case encName.ToUpperInvariant().Replace("-", "").Replace("_", "")
            Case "UTF8"
                Return New System.Text.UTF8Encoding(False)
            Case "UTF8BOM"
                Return New System.Text.UTF8Encoding(True)
            Case "SJIS", "SHIFTJIS"
                Return System.Text.Encoding.GetEncoding("Shift_JIS")
            Case "UTF16", "UNICODE"
                Return System.Text.Encoding.Unicode
            Case "ASCII"
                Return System.Text.Encoding.ASCII
            Case Else
                Return System.Text.Encoding.GetEncoding(encName)
        End Select
    End Function

    Private Function ResolveFilePath(rawPath As String) As String
        If String.IsNullOrWhiteSpace(rawPath) Then
            Throw New ArgumentException("ファイルパスが空です。")
        End If
        Return If(Path.IsPathRooted(rawPath), rawPath, Path.Combine(_baseDir, rawPath))
    End Function

    ''' <summary>
    ''' For ～ Next の実行
    ''' </summary>
    Private Sub ExecuteForLoop(lines As List(Of String), forIdx As Integer, nextIdx As Integer)
        Dim header = lines(forIdx)
        Dim m = Regex.Match(header, "^For\s+([a-zA-Z_][a-zA-Z0-9_]*)\s*=\s*(.+?)\s+To\s+(.+?)(?:\s+Step\s+(.+))?$", RegexOptions.IgnoreCase)
        If Not m.Success Then Throw New Exception($"For文の構文が不正です: {header}")

        Dim varName = m.Groups(1).Value
        Dim startVal = Convert.ToDouble(EvaluateExpression(m.Groups(2).Value))
        Dim endVal = Convert.ToDouble(EvaluateExpression(m.Groups(3).Value))
        Dim stepVal As Double = If(m.Groups(4).Success, Convert.ToDouble(EvaluateExpression(m.Groups(4).Value)), 1.0)

        _variables(varName) = startVal

        While True
            If ExitRequested OrElse _returnFromSub Then Exit While

            Dim current = Convert.ToDouble(_variables(varName))
            If stepVal >= 0 AndAlso current > endVal Then Exit While
            If stepVal < 0 AndAlso current < endVal Then Exit While

            ExecuteBlock(lines, forIdx + 1, nextIdx - 1)

            If ExitRequested OrElse _returnFromSub Then Exit While

            _variables(varName) = Convert.ToDouble(_variables(varName)) + stepVal
        End While
    End Sub

    ''' <summary>
    ''' If ～ Else ～ End If の実行
    ''' </summary>
    Private Sub ExecuteIfBlock(lines As List(Of String), ifIdx As Integer, endIfIdx As Integer)
        Dim header = lines(ifIdx)
        Dim m = Regex.Match(header, "^If\s+(.+?)\s+Then$", RegexOptions.IgnoreCase)
        If Not m.Success Then Throw New Exception($"If文の構文が不正です: {header}")

        Dim condResult = Convert.ToBoolean(EvaluateExpression(m.Groups(1).Value))
        Dim elseIdx = FindMatchingElse(lines, ifIdx, endIfIdx)

        If condResult Then
            Dim blockEnd = If(elseIdx <> -1, elseIdx - 1, endIfIdx - 1)
            ExecuteBlock(lines, ifIdx + 1, blockEnd)
        ElseIf elseIdx <> -1 Then
            ExecuteBlock(lines, elseIdx + 1, endIfIdx - 1)
        End If
    End Sub

    ' --- ブロック終端検索ヘルパー（ネスト対応） ---
    Private Function FindMatchingEndSub(lines As List(Of String), startIdx As Integer, maxIdx As Integer) As Integer
        For i = startIdx + 1 To maxIdx
            If lines(i).Equals("End Sub", StringComparison.OrdinalIgnoreCase) Then
                Return i
            End If
        Next
        Throw New Exception("対応する End Sub が見つかりません。")
    End Function

    Private Function FindMatchingNext(lines As List(Of String), startIdx As Integer, maxIdx As Integer) As Integer
        Dim depth = 0
        For i = startIdx To maxIdx
            If lines(i).StartsWith("For ", StringComparison.OrdinalIgnoreCase) Then depth += 1
            If lines(i).Equals("Next", StringComparison.OrdinalIgnoreCase) OrElse lines(i).StartsWith("Next ", StringComparison.OrdinalIgnoreCase) Then
                depth -= 1
                If depth = 0 Then Return i
            End If
        Next
        Throw New Exception("対応する Next が見つかりません。")
    End Function

    Private Function FindMatchingEndIf(lines As List(Of String), startIdx As Integer, maxIdx As Integer) As Integer
        Dim depth = 0
        For i = startIdx To maxIdx
            If lines(i).StartsWith("If ", StringComparison.OrdinalIgnoreCase) Then depth += 1
            If lines(i).Equals("End If", StringComparison.OrdinalIgnoreCase) Then
                depth -= 1
                If depth = 0 Then Return i
            End If
        Next
        Throw New Exception("対応する End If が見つかりません。")
    End Function

    Private Function FindMatchingElse(lines As List(Of String), ifIdx As Integer, endIfIdx As Integer) As Integer
        Dim depth = 0
        For i = ifIdx To endIfIdx
            If lines(i).StartsWith("If ", StringComparison.OrdinalIgnoreCase) Then depth += 1
            If lines(i).Equals("End If", StringComparison.OrdinalIgnoreCase) Then depth -= 1
            If depth = 1 AndAlso lines(i).Equals("Else", StringComparison.OrdinalIgnoreCase) Then
                Return i
            End If
        Next
        Return -1
    End Function

    ''' <summary>
    ''' JSON定義ファイルから指定フォーム（省略時は先頭フォーム）とコントロールを動的生成
    ''' </summary>
    Private Overloads Sub LoadFormFromJson(jsonPath As String)
        LoadFormFromJson(jsonPath, Nothing)
    End Sub

    Private Overloads Sub LoadFormFromJson(jsonPath As String, targetFormName As String)
        Dim fullPath = If(Path.IsPathRooted(jsonPath), jsonPath, Path.Combine(_baseDir, jsonPath))
        If Not File.Exists(fullPath) Then
            Throw New FileNotFoundException($"フォーム定義ファイルが見つかりません: {fullPath}")
        End If

        Dim jsonText = File.ReadAllText(fullPath)
        jsonText = Regex.Replace(jsonText, """\s*\r?\n\s*""", """," & vbCrLf & """")

        Dim serializer As New JavaScriptSerializer()
        Dim root = serializer.Deserialize(Of Dictionary(Of String, Object))(jsonText)
        If root Is Nothing OrElse root.Count = 0 Then
            Throw New Exception($"フォーム定義が空です: {fullPath}")
        End If

        Dim selectedKey As String = Nothing
        Dim selectedProps As Dictionary(Of String, Object) = Nothing

        If String.IsNullOrWhiteSpace(targetFormName) Then
            For Each formEntry In root
                Dim props = TryCast(formEntry.Value, Dictionary(Of String, Object))
                If props IsNot Nothing Then
                    selectedKey = formEntry.Key
                    selectedProps = props
                    Exit For
                End If
            Next
        Else
            For Each formEntry In root
                If formEntry.Key.Equals(targetFormName, StringComparison.OrdinalIgnoreCase) Then
                    selectedKey = formEntry.Key
                    selectedProps = TryCast(formEntry.Value, Dictionary(Of String, Object))
                    Exit For
                End If
            Next

            If selectedProps Is Nothing Then
                Throw New Exception($"指定されたフォーム '{targetFormName}' が見つかりません: {fullPath}")
            End If
        End If

        If selectedProps Is Nothing Then
            Throw New Exception($"有効なフォーム定義が見つかりません: {fullPath}")
        End If

        ' 既存フォームがある場合はクローズ（終了フラグは立てない）
        If TargetForm IsNot Nothing AndAlso Not TargetForm.IsDisposed Then
            _switchingForm = True
            Try
                TargetForm.Close()
            Finally
                _switchingForm = False
            End Try
        End If

        _controls.Clear()

        Dim frm As New Form()
        frm.Name = selectedKey
        AddHandler frm.FormClosed, Sub(sender, e)
                                       If Not _switchingForm Then
                                           ExitRequested = True
                                           Application.ExitThread()
                                       End If
                                   End Sub

        If selectedProps.ContainsKey("Size") Then
            frm.ClientSize = ParseSize(CStr(selectedProps("Size")))
        End If
        If selectedProps.ContainsKey("Text") Then
            frm.Text = CStr(selectedProps("Text"))
        End If
        If selectedProps.ContainsKey("BackColor") Then
            frm.BackColor = ParseColorProp(selectedProps("BackColor"))
        End If

        If selectedProps.ContainsKey("Object") Then
            Dim objects = TryCast(selectedProps("Object"), Dictionary(Of String, Object))
            If objects IsNot Nothing Then
                For Each objEntry In objects
                    Dim ctrlProps = TryCast(objEntry.Value, Dictionary(Of String, Object))
                    If ctrlProps Is Nothing Then Continue For

                    Dim ctrlType = If(ctrlProps.ContainsKey("Type"), CStr(ctrlProps("Type")), "Label")
                    Dim ctrl As Control = CreateControlByType(ctrlType)
                    ctrl.Name = objEntry.Key

                    If ctrlProps.ContainsKey("Location") Then
                        ctrl.Location = ParsePoint(CStr(ctrlProps("Location")))
                    End If
                    If ctrlProps.ContainsKey("Size") Then
                        ctrl.Size = ParseSize(CStr(ctrlProps("Size")))
                    ElseIf TypeOf ctrl Is Label Then
                        ctrl.AutoSize = True
                    End If

                    ' TextBox のマルチライン・スクロールバー・ワードラップ設定
                    If TypeOf ctrl Is TextBox Then
                        Dim tb = DirectCast(ctrl, TextBox)
                        Dim isMulti As Boolean = False
                        If ctrlProps.ContainsKey("Multiline") Then
                            isMulti = ParseBooleanProp(ctrlProps("Multiline"))
                            tb.Multiline = isMulti
                        End If
                        If ctrlProps.ContainsKey("WordWrap") Then
                            tb.WordWrap = ParseBooleanProp(ctrlProps("WordWrap"))
                        End If
                        If ctrlProps.ContainsKey("ScrollBars") Then
                            tb.ScrollBars = ParseScrollBarsProp(ctrlProps("ScrollBars"))
                        ElseIf isMulti Then
                            tb.ScrollBars = ScrollBars.Vertical
                        End If
                    End If

                    ' フォントサイズ設定
                    If ctrlProps.ContainsKey("FontSize") Then
                        SetControlFontSize(ctrl, ctrlProps("FontSize"))
                    End If

                    ' 文字色・背景色・非表示設定
                    If ctrlProps.ContainsKey("ForeColor") Then
                        ctrl.ForeColor = ParseColorProp(ctrlProps("ForeColor"))
                    End If
                    If ctrlProps.ContainsKey("BackColor") Then
                        ctrl.BackColor = ParseColorProp(ctrlProps("BackColor"))
                    End If
                    If ctrlProps.ContainsKey("Visible") Then
                        ctrl.Visible = ParseBooleanProp(ctrlProps("Visible"))
                    End If

                    If ctrlProps.ContainsKey("Text") Then
                        ctrl.Text = CStr(ctrlProps("Text"))
                    End If

                    ' ボタンに Sub 指定がある場合は Click イベントへ紐付け
                    If TypeOf ctrl Is Button AndAlso ctrlProps.ContainsKey("Sub") Then
                        Dim subName = CStr(ctrlProps("Sub")).Trim()
                        If subName <> "" Then
                            AddHandler ctrl.Click, Sub(sender, e)
                                                       Try
                                                           InvokeSub(subName)
                                                       Catch ex As Exception
                                                           HandleRuntimeError(ex)
                                                       End Try
                                                   End Sub
                        End If
                    End If

                    frm.Controls.Add(ctrl)
                    _controls(ctrl.Name) = ctrl
                Next
            End If
        End If

        TargetForm = frm
        frm.Show()
        frm.Refresh()
        Application.DoEvents()
    End Sub

    Private Sub SetControlFontSize(ctrl As Control, rawSize As Object)
        Dim fSize = Convert.ToSingle(Convert.ToDouble(rawSize, CultureInfo.InvariantCulture))
        If fSize <= 0.0F Then
            Throw New ArgumentException($"FontSize は正の数を指定してください: {rawSize}")
        End If
        Dim currentFont = If(ctrl.Font, SystemFonts.DefaultFont)
        ctrl.Font = New Font(currentFont.FontFamily, fSize, currentFont.Style, GraphicsUnit.Point)
    End Sub

    Private Function ParseColorProp(rawColor As Object) As Color
        If rawColor Is Nothing Then
            Throw New ArgumentException("色指定が空です。")
        End If
        If TypeOf rawColor Is Color Then
            Return DirectCast(rawColor, Color)
        End If

        Dim s = Convert.ToString(rawColor).Trim()
        If s = "" Then
            Throw New ArgumentException("色指定が空です。")
        End If

        ' 16進カラー (#RRGGBB / #AARRGGBB / 0xRRGGBB)
        Dim hexStr = s
        If hexStr.StartsWith("#") Then
            hexStr = hexStr.Substring(1)
        ElseIf hexStr.StartsWith("0x", StringComparison.OrdinalIgnoreCase) Then
            hexStr = hexStr.Substring(2)
        End If

        If Regex.IsMatch(hexStr, "^[0-9a-fA-F]{6}$") Then
            Dim r = Convert.ToInt32(hexStr.Substring(0, 2), 16)
            Dim g = Convert.ToInt32(hexStr.Substring(2, 2), 16)
            Dim b = Convert.ToInt32(hexStr.Substring(4, 2), 16)
            Return Color.FromArgb(r, g, b)
        ElseIf Regex.IsMatch(hexStr, "^[0-9a-fA-F]{8}$") Then
            Dim a = Convert.ToInt32(hexStr.Substring(0, 2), 16)
            Dim r = Convert.ToInt32(hexStr.Substring(2, 2), 16)
            Dim g = Convert.ToInt32(hexStr.Substring(4, 2), 16)
            Dim b = Convert.ToInt32(hexStr.Substring(6, 2), 16)
            Return Color.FromArgb(a, r, g, b)
        End If

        ' RGB カンマ区切り ("255, 128, 0" または "255, 128, 0, 255")
        If s.Contains(","c) Then
            Dim parts = s.Split(","c)
            If parts.Length = 3 Then
                Return Color.FromArgb(
                    Integer.Parse(parts(0).Trim()),
                    Integer.Parse(parts(1).Trim()),
                    Integer.Parse(parts(2).Trim())
                )
            ElseIf parts.Length = 4 Then
                Return Color.FromArgb(
                    Integer.Parse(parts(3).Trim()),
                    Integer.Parse(parts(0).Trim()),
                    Integer.Parse(parts(1).Trim()),
                    Integer.Parse(parts(2).Trim())
                )
            End If
        End If

        ' 既知の色名 (Red, Blue, DarkGray, Transparent など)
        Dim named = Color.FromName(s)
        If named.IsKnownColor OrElse named.A <> 0 Then
            Return named
        End If

        Throw New ArgumentException($"不明な色指定です: {s}")
    End Function

    Private Function ParseBooleanProp(rawVal As Object) As Boolean
        If rawVal Is Nothing Then Return False
        If TypeOf rawVal Is Boolean Then Return CBool(rawVal)
        Dim s = Convert.ToString(rawVal).Trim().ToLowerInvariant()
        Return s = "true" OrElse s = "1" OrElse s = "yes" OrElse s = "on"
    End Function

    Private Function ParseScrollBarsProp(rawVal As Object) As ScrollBars
        If rawVal Is Nothing Then Return ScrollBars.None
        Dim s = Convert.ToString(rawVal).Trim().ToLowerInvariant()
        Select Case s
            Case "none", "0" : Return ScrollBars.None
            Case "horizontal", "h", "1" : Return ScrollBars.Horizontal
            Case "vertical", "v", "2" : Return ScrollBars.Vertical
            Case "both", "hv", "vh", "3" : Return ScrollBars.Both
            Case Else : Throw New Exception($"未対応の ScrollBars 指定です: {rawVal}")
        End Select
    End Function

    Private Function CreateControlByType(typeName As String) As Control
        Select Case typeName.ToLower()
            Case "label" : Return New Label()
            Case "button" : Return New Button()
            Case "textbox" : Return New TextBox()
            Case Else : Throw New Exception($"未対応のコントロール型です: {typeName}")
        End Select
    End Function

    Private Function ParseSize(val As String) As Size
        Dim parts = val.Split(","c)
        Return New Size(Integer.Parse(parts(0).Trim()), Integer.Parse(parts(1).Trim()))
    End Function

    Private Function ParsePoint(val As String) As Point
        Dim parts = val.Split(","c)
        Return New Point(Integer.Parse(parts(0).Trim()), Integer.Parse(parts(1).Trim()))
    End Function

    ''' <summary>
    ''' コントロールのプロパティ設定 (例: Result.Text = "OK", Lbl.FontSize = 14, Lbl.Visible = False)
    ''' </summary>
    Private Sub SetControlProperty(target As String, value As Object)
        Dim parts = target.Split("."c)
        Dim ctrlName = parts(0).Trim()
        Dim propName = parts(1).Trim()

        If Not _controls.ContainsKey(ctrlName) Then
            Throw New Exception($"コントロール '{ctrlName}' が見つかりません。")
        End If

        Dim ctrl = _controls(ctrlName)

        Select Case propName.ToLowerInvariant()
            Case "fontsize"
                SetControlFontSize(ctrl, value)
            Case "forecolor"
                ctrl.ForeColor = ParseColorProp(value)
            Case "backcolor"
                ctrl.BackColor = ParseColorProp(value)
            Case "visible"
                ctrl.Visible = ParseBooleanProp(value)
            Case Else
                Dim propInfo = ctrl.GetType().GetProperty(propName, Reflection.BindingFlags.IgnoreCase Or Reflection.BindingFlags.Public Or Reflection.BindingFlags.Instance)
                If propInfo Is Nothing Then
                    Throw New Exception($"プロパティ '{propName}' が見つかりません。")
                End If

                Dim convertedVal = Convert.ChangeType(value, propInfo.PropertyType)
                propInfo.SetValue(ctrl, convertedVal, Nothing)
        End Select

        ' 変更直後の状態を画面へ即時反映（Sleep 中に途中経過を見えるようにする）
        If TargetForm IsNot Nothing AndAlso Not TargetForm.IsDisposed Then
            TargetForm.Refresh()
        End If
        If Not ctrl.IsDisposed Then
            ctrl.Refresh()
        End If
        Application.DoEvents()
    End Sub

    ''' <summary>
    ''' 式評価エンジン（配列アクセス・関数呼び出し・比較・四則演算・文字列・変数・コントロールプロパティ対応）
    ''' </summary>
    Private Function EvaluateExpression(expr As String) As Object
        Dim tokens = Tokenize(expr)
        Dim pos As Integer = 0
        Return ParseComparison(tokens, pos)
    End Function

    Private Function Tokenize(expr As String) As List(Of String)
        Dim tokens As New List(Of String)
        Dim pattern = "(""[^""]*"")|(<>|<=|>=|=|<|>|\+|-|\*|/|&|\(|\)|,)|([^\s""<>=\+\-\*/&\(\),]+)"
        For Each m As Match In Regex.Matches(expr, pattern)
            tokens.Add(m.Value)
        Next
        Return tokens
    End Function

    Private Function ParseComparison(tokens As List(Of String), ByRef pos As Integer) As Object
        Dim left = ParseAddSub(tokens, pos)
        If pos < tokens.Count Then
            Dim op = tokens(pos)
            If op = "=" OrElse op = "<>" OrElse op = "<" OrElse op = ">" OrElse op = "<=" OrElse op = ">=" Then
                pos += 1
                Dim right = ParseAddSub(tokens, pos)
                Return CompareValues(left, right, op)
            End If
        End If
        Return left
    End Function

    Private Function ParseAddSub(tokens As List(Of String), ByRef pos As Integer) As Object
        Dim left = ParseMulDiv(tokens, pos)
        While pos < tokens.Count AndAlso (tokens(pos) = "+" OrElse tokens(pos) = "-" OrElse tokens(pos) = "&")
            Dim op = tokens(pos)
            pos += 1
            Dim right = ParseMulDiv(tokens, pos)
            If op = "&" OrElse (op = "+" AndAlso (TypeOf left Is String OrElse TypeOf right Is String)) Then
                left = Convert.ToString(left) & Convert.ToString(right)
            ElseIf op = "+" Then
                left = Convert.ToDouble(left) + Convert.ToDouble(right)
            Else
                left = Convert.ToDouble(left) - Convert.ToDouble(right)
            End If
        End While
        Return left
    End Function

    Private Function ParseMulDiv(tokens As List(Of String), ByRef pos As Integer) As Object
        Dim left = ParsePrimary(tokens, pos)
        While pos < tokens.Count AndAlso (tokens(pos) = "*" OrElse tokens(pos) = "/")
            Dim op = tokens(pos)
            pos += 1
            Dim right = ParsePrimary(tokens, pos)
            If op = "*" Then
                left = Convert.ToDouble(left) * Convert.ToDouble(right)
            Else
                left = Convert.ToDouble(left) / Convert.ToDouble(right)
            End If
        End While
        Return left
    End Function

    Private Function ParsePrimary(tokens As List(Of String), ByRef pos As Integer) As Object
        If pos >= tokens.Count Then Throw New Exception("式が途中で終了しています。")
        Dim tok = tokens(pos)
        pos += 1

        If tok = "(" Then
            Dim val = ParseComparison(tokens, pos)
            If pos >= tokens.Count OrElse tokens(pos) <> ")" Then Throw New Exception("閉じ括弧 ')' がありません。")
            pos += 1
            Return val
        End If

        If tok.StartsWith("""") AndAlso tok.EndsWith("""") Then
            Return tok.Substring(1, tok.Length - 2)
        End If

        Dim num As Double
        If Double.TryParse(tok, num) Then
            Return num
        End If

        If tok.Equals("True", StringComparison.OrdinalIgnoreCase) Then Return True
        If tok.Equals("False", StringComparison.OrdinalIgnoreCase) Then Return False

        ' 配列要素アクセスまたは関数呼び出し: Identifier ( arg1, arg2, ... )
        If pos < tokens.Count AndAlso tokens(pos) = "(" AndAlso Not tok.Contains(".") Then
            pos += 1 ' '(' を消費
            Dim args As New List(Of Object)
            If pos < tokens.Count AndAlso tokens(pos) <> ")" Then
                While True
                    args.Add(ParseComparison(tokens, pos))
                    If pos < tokens.Count AndAlso tokens(pos) = "," Then
                        pos += 1
                    Else
                        Exit While
                    End If
                End While
            End If
            If pos >= tokens.Count OrElse tokens(pos) <> ")" Then
                Throw New Exception($"'{tok}' の閉じ括弧 ')' がありません。")
            End If
            pos += 1 ' ')' を消費

            If _variables.ContainsKey(tok) AndAlso TypeOf _variables(tok) Is ScriptArray Then
                If args.Count <> 1 Then
                    Throw New Exception($"配列 '{tok}' の添字は1つ指定してください。")
                End If
                Dim arr = DirectCast(_variables(tok), ScriptArray)
                Dim idx = Convert.ToInt32(Math.Floor(Convert.ToDouble(args(0))))
                Return arr(idx)
            End If

            Return InvokeBuiltInFunction(tok, args)
        End If

        If tok.Contains(".") Then
            Dim parts = tok.Split("."c)
            Dim ctrlName = parts(0)
            Dim propName = parts(1)
            If _controls.ContainsKey(ctrlName) Then
                Dim ctrl = _controls(ctrlName)
                If propName.Equals("FontSize", StringComparison.OrdinalIgnoreCase) Then
                    Return CDbl(If(ctrl.Font, SystemFonts.DefaultFont).Size)
                End If
                Dim propInfo = ctrl.GetType().GetProperty(propName, Reflection.BindingFlags.IgnoreCase Or Reflection.BindingFlags.Public Or Reflection.BindingFlags.Instance)
                If propInfo IsNot Nothing Then Return propInfo.GetValue(ctrl, Nothing)
            End If
        End If

        If _variables.ContainsKey(tok) Then
            Return _variables(tok)
        End If

        Throw New Exception($"未定義の変数または識別子です: {tok}")
    End Function

    Private Function CompareValues(left As Object, right As Object, op As String) As Boolean
        Dim dLeft, dRight As Double
        If Double.TryParse(Convert.ToString(left), dLeft) AndAlso Double.TryParse(Convert.ToString(right), dRight) Then
            Select Case op
                Case "=" : Return dLeft = dRight
                Case "<>" : Return dLeft <> dRight
                Case "<" : Return dLeft < dRight
                Case ">" : Return dLeft > dRight
                Case "<=" : Return dLeft <= dRight
                Case ">=" : Return dLeft >= dRight
            End Select
        Else
            Dim sLeft = Convert.ToString(left)
            Dim sRight = Convert.ToString(right)
            Select Case op
                Case "=" : Return sLeft = sRight
                Case "<>" : Return sLeft <> sRight
                Case "<" : Return String.Compare(sLeft, sRight) < 0
                Case ">" : Return String.Compare(sLeft, sRight) > 0
                Case "<=" : Return String.Compare(sLeft, sRight) <= 0
                Case ">=" : Return String.Compare(sLeft, sRight) >= 0
            End Select
        End If
        Return False
    End Function

End Class