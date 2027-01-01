Option Strict On
Option Explicit On
Imports System
Imports System.Collections.Generic

Namespace Core
' hub 361: 検出箇所の行番号・前後文を保持し、一覧から該当行へ移動するための補助ロジック。
' CharChecker の検出ロジックには触らず、走査結果 (Finding) に文脈情報を付け足すだけにする。
Public Module FindingContext
Private Const DefaultRadius As Integer = 20

' 対象文字の前後 radius 文字を抜き出し、対象文字を で囲んだ文字列を返す。
' 前後に続きがある場合は … を付ける。
Public Function BuildContext(sourceText As String, position As Integer, targetLength As Integer,
Optional radius As Integer = DefaultRadius) As String
If String.IsNullOrEmpty(sourceText) Then Return ""
If position < 0 Then position = 0
If position > sourceText.Length Then position = sourceText.Length
If targetLength < 1 Then targetLength = 1
If position + targetLength > sourceText.Length Then targetLength = sourceText.Length - position
Dim beforeStart As Integer = Math.Max(0, position - radius)
Dim afterEnd As Integer = Math.Min(sourceText.Length, position + targetLength + radius)
Dim before As String = sourceText.Substring(beforeStart, position - beforeStart)
Dim target As String = sourceText.Substring(position, targetLength)
Dim after As String = sourceText.Substring(position + targetLength, afterEnd - (position + targetLength))
Dim prefix As String = If(beforeStart > 0, "…", "")
Dim suffix As String = If(afterEnd < sourceText.Length, "…", "")
Return prefix & before & "【" & target & "】" & after
End Function

' 複数行テキストの中で、position (0始まり) が何行目か (1始まり) を返す。
Public Function LineNumberAt(sourceText As String, position As Integer) As Integer
If String.IsNullOrEmpty(sourceText) Then Return 1
If position < 0 Then position = 0
If position > sourceText.Length Then position = sourceText.Length
Dim line As Integer = 1
For i As Integer = 0 To position - 1
If sourceText(i) = ChrW(10) Then line += 1
Next
Return line
End Function

' 複数行テキストの中で、position を含む行の全文を返す (改行は含まない)。
Public Function LineTextAt(sourceText As String, position As Integer) As String
If sourceText Is Nothing Then Return ""
If position < 0 Then position = 0
If position > sourceText.Length Then position = sourceText.Length
Dim start As Integer = 0
If position > 0 Then
Dim idx As Integer = sourceText.LastIndexOf(ChrW(10), position - 1)
If idx >= 0 Then start = idx + 1
End If
Dim finish As Integer = sourceText.IndexOf(ChrW(10), position)
If finish < 0 Then finish = sourceText.Length
Dim line As String = sourceText.Substring(start, finish - start)
Return line.TrimEnd(ChrW(13))
End Function

' 複数行テキストの中で、position が行頭から何文字目か (1始まり、文字単位) を返す。
Public Function ColumnNumberAt(sourceText As String, position As Integer) As Integer
If String.IsNullOrEmpty(sourceText) Then Return position + 1
If position < 0 Then position = 0
If position > sourceText.Length Then position = sourceText.Length
Dim start As Integer = 0
If position > 0 Then
Dim idx As Integer = sourceText.LastIndexOf(ChrW(10), position - 1)
If idx >= 0 Then start = idx + 1
End If
Return position - start + 1
End Function

' 走査元の文字列から Finding に行番号・列番号・該当行・前後文を付け足す。
' LineNumber が既に設定されている場合 (FileScanner が実ファイルの行番号を知っている場合) は上書きしない。
Public Sub FillContext(f As Finding, sourceText As String)
If f Is Nothing Then Return
If sourceText Is Nothing Then sourceText = ""
f.LineText = LineTextAt(sourceText, f.Position)
If f.LineNumber <= 0 Then f.LineNumber = LineNumberAt(sourceText, f.Position)
f.ColumnNumber = ColumnNumberAt(sourceText, f.Position)
Dim targetLen As Integer = If(String.IsNullOrEmpty(f.Text), 1, f.Text.Length)
f.ContextText = BuildContext(sourceText, f.Position, targetLen)
End Sub

' 行のリストを改行で連結した文書の中で、lineNumber 行目 (1始まり) が始まる文字位置 (0始まり) を返す。
' 一覧で選んだ検出箇所へ本文表示を移動させるために使う。範囲外の場合は -1。
Public Function LineStartCharIndex(lines As List(Of String), lineNumber As Integer) As Integer
If lines Is Nothing OrElse lineNumber < 1 OrElse lineNumber > lines.Count Then Return -1
Dim index As Integer = 0
For i As Integer = 0 To lineNumber - 2
index += lines(i).Length + Environment.NewLine.Length
Next
Return index
End Function
End Module
End Namespace
