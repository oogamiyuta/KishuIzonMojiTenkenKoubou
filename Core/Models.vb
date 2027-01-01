Option Strict On
Option Explicit On
Imports System
Imports System.Collections.Generic

Namespace Core
' 提出先プロファイル (選択で判定基準が変わる)
Public Enum SubmissionProfile
Cp932Strict ' CP932 (Shift_JIS) で表現できる文字だけを許可
JisX0208Only ' JIS X 0208 の文字だけを許可
EApplication ' 電子申請向け (JIS X 0208 と CP932 の両方を満たす最も厳しい基準)
End Enum

Public Module ProfileInfo
Public Function DisplayName(p As SubmissionProfile) As String
Select Case p
Case SubmissionProfile.Cp932Strict
Return "CP932厳密"
Case SubmissionProfile.JisX0208Only
Return "JIS X 0208のみ"
Case Else
Return "電子申請向け"
End Select
End Function
End Module

' 検出結果1件
Public Class Finding
Public Property FileName As String = ""
Public Property Location As String = "" ' セル位置 (例: Sheet1!B2) / 行番号 (例: 3行目 2列目) / ファイル名
Public Property Position As Integer ' 走査した文字列内での位置 (0始まり、文字単位)
Public Property Text As String = "" ' 対象文字そのもの
Public Property CodePoint As String = "" ' 例: U+9AD9
Public Property Category As String = "" ' 拡張漢字 / Unicode専用文字 / IVS(異体字セレクタ) / 不可視文字 / 半角カナ / JIS X 0208外 / CP932外
Public Property Reason As String = ""
Public Property Suggestion As String = "" ' 置換候補 (承認された分だけが別ファイル保存で使われる。元ファイルは書き換えない)
' --- hub 361: 行番号・列番号・該当行・前後文 (一覧表示と該当行への移動に使う) ---
Public Property LineNumber As Integer = 0 ' ファイル内での行番号 (1始まり。ファイル名やセル位置など行の概念がない場合は 0)
Public Property ColumnNumber As Integer = 0 ' 該当行内での列番号 (1始まり、文字単位)
Public Property LineText As String = "" ' 検出文字を含む行 (またはセル) の全文
Public Property ContextText As String = "" ' 検出文字の前後の文 (対象文字を で囲んだ抜粋)
End Class

' --- hub 375: 文字コード判定の結果 (確信度とプレビュー付き) ---
Public Class EncodingDetectionResult
Public Property EncodingName As String = "" ' 例: UTF-8 (BOM) / UTF-8 / Shift_JIS (CP932) / UTF-16 LE / 不明
Public Property CodePage As Integer = 0
Public Property Confidence As Integer = 0 ' 確信度 (0-100、パーセント)
Public Property Reason As String = "" ' 判定の根拠
Public Property PreviewLines As New List(Of String)() ' 判定した文字コードでデコードした先頭行
Public ReadOnly Property IsLowConfidence As Boolean
Get
Return Confidence < 80
End Get
End Property
Public ReadOnly Property PreviewText As String
Get
Return String.Join(Environment.NewLine, PreviewLines)
End Get
End Property
End Class
End Namespace
