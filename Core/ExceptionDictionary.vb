Option Strict On
Option Explicit On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Text

Namespace Core
    ' 例外辞書: 人名など「この語に含まれる文字は検出対象から外す」語の一覧。
    ' 形式はテキストファイル (1行1語、# で始まる行はコメント、空行は無視)。
    Public Class ExceptionDictionary
        Private ReadOnly words As New List(Of String)()

        Public ReadOnly Property Count As Integer
            Get
                Return words.Count
            End Get
        End Property

        Public Sub Add(word As String)
            If word Is Nothing Then Return
            Dim w As String = word.Trim()
            If w.Length = 0 Then Return
            If Not words.Contains(w) Then words.Add(w)
        End Sub

        Public Shared Function FromLines(lines As IEnumerable(Of String)) As ExceptionDictionary
            Dim dict As New ExceptionDictionary()
            Try
                If lines Is Nothing Then Return dict
                For Each line In lines
                    If line Is Nothing Then Continue For
                    Dim t As String = line.Trim()
                    If t.Length = 0 Then Continue For
                    If t.StartsWith("#") Then Continue For
                    dict.Add(t)
                Next
            Catch ex As Exception
                AppLog.Write("例外辞書の解析でエラー: " & ex.Message)
            End Try
            Return dict
        End Function

        Public Shared Function Load(path As String) As ExceptionDictionary
            Try
                If String.IsNullOrWhiteSpace(path) OrElse Not File.Exists(path) Then
                    Return New ExceptionDictionary()
                End If
                Dim lines As String() = File.ReadAllLines(path, Encoding.UTF8)
                Dim dict As ExceptionDictionary = FromLines(lines)
                AppLog.Write("例外辞書を読み込みました: " & path & " (" & dict.Count.ToString() & "語)")
                Return dict
            Catch ex As Exception
                AppLog.Write("例外辞書の読み込みでエラー: " & path & " / " & ex.Message)
                Return New ExceptionDictionary()
            End Try
        End Function

        ' text の中で例外語が現れる範囲を True にしたマスクを返す
        Public Function CoveredMask(text As String) As Boolean()
            If text Is Nothing OrElse text.Length = 0 Then Return New Boolean() {}
            Dim mask As Boolean() = New Boolean(text.Length - 1) {}
            Try
                For Each w In words
                    If w.Length = 0 OrElse w.Length > text.Length Then Continue For
                    Dim idx As Integer = 0
                    While idx <= text.Length - w.Length
                        Dim found As Integer = text.IndexOf(w, idx, StringComparison.Ordinal)
                        If found < 0 Then Exit While
                        For k As Integer = found To found + w.Length - 1
                            mask(k) = True
                        Next
                        idx = found + 1
                    End While
                Next
            Catch ex As Exception
                AppLog.Write("例外辞書の照合でエラー: " & ex.Message)
            End Try
            Return mask
        End Function
    End Class
End Namespace
