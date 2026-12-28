Option Strict On
Option Explicit On
Imports System

Namespace Core
    ' 提出先プロファイル (選択で判定基準が変わる)
    Public Enum SubmissionProfile
        Cp932Strict      ' CP932 (Shift_JIS) で表現できる文字だけを許可
        JisX0208Only     ' JIS X 0208 の文字だけを許可
        EApplication     ' 電子申請向け (JIS X 0208 と CP932 の両方を満たす最も厳しい基準)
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
        Public Property Location As String = ""   ' セル位置 (例: Sheet1!B2) / 行番号 (例: 3行目 2列目) / ファイル名
        Public Property Position As Integer       ' 走査した文字列内での位置 (0始まり、文字単位)
        Public Property Text As String = ""       ' 対象文字そのもの
        Public Property CodePoint As String = ""  ' 例: U+9AD9
        Public Property Category As String = ""   ' 拡張漢字 / Unicode専用文字 / IVS(異体字セレクタ) / 不可視文字 / 半角カナ / JIS X 0208外 / CP932外
        Public Property Reason As String = ""
        Public Property Suggestion As String = "" ' 置換候補 (承認された分だけが別ファイル保存で使われる。元ファイルは書き換えない)
    End Class
End Namespace
