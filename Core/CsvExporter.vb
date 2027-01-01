Option Strict On
Option Explicit On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Text

Namespace Core
    ' 検出結果のCSV書き出し (UTF-8 BOM付き、Excelでそのまま開ける)
    Public Module CsvExporter
        Public Sub Export(findings As List(Of Finding), path As String)
            Try
                Dim sb As New StringBuilder()
                sb.AppendLine("ファイル名,場所,位置,対象文字,コード,カテゴリ,理由,置換候補,行番号,前後文")
                If findings IsNot Nothing Then
                    For Each f In findings
                        sb.AppendLine(String.Join(",", Escape(f.FileName), Escape(f.Location),
                                                  (f.Position + 1).ToString(), Escape(f.Text),
                                                  Escape(f.CodePoint), Escape(f.Category),
                                                  Escape(f.Reason), Escape(f.Suggestion),
                                                  f.LineNumber.ToString(), Escape(f.ContextText)))
                    Next
                End If
                File.WriteAllText(path, sb.ToString(), New UTF8Encoding(True))
                AppLog.Write("CSVを書き出しました: " & path)
            Catch ex As Exception
                AppLog.Write("CSV書き出しでエラー: " & path & " / " & ex.Message)
                Throw
            End Try
        End Sub

        Private Function Escape(s As String) As String
            If String.IsNullOrEmpty(s) Then Return ""
            If s.Contains(",") OrElse s.Contains("""") OrElse s.Contains(vbCr) OrElse s.Contains(vbLf) Then
                Return """" & s.Replace("""", """""") & """"
            End If
            Return s
        End Function
    End Module
End Namespace
