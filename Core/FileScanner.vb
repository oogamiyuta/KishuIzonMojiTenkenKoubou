Option Strict On
Option Explicit On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Text

Namespace Core
    ' ファイル1件の走査: ファイル名 + 内容 (xlsx / csv / tsv / テキスト)。
    ' 読み取り専用。対象ファイルは一切変更しない。
    Public Module FileScanner
        Public Function ScanFile(path As String, profile As SubmissionProfile,
                                 exceptions As ExceptionDictionary, checker As CharChecker) As List(Of Finding)
            Dim results As New List(Of Finding)()
            Try
                Dim fileName As String = System.IO.Path.GetFileName(path)
                ' (b) ファイル名も走査する
                results.AddRange(checker.ScanText(fileName, fileName, "ファイル名", profile, exceptions))

                Dim ext As String = System.IO.Path.GetExtension(path).ToLowerInvariant()
                If ext = ".xlsx" Then
                    For Each cell In XlsxReader.ReadCells(path)
                        If cell.Text <> "" Then
                            results.AddRange(checker.ScanText(cell.Text, fileName, cell.Sheet & "!" & cell.Ref, profile, exceptions))
                        End If
                    Next
                ElseIf ext = ".csv" OrElse ext = ".tsv" Then
                    Dim delim As Char = If(ext = ".tsv", ControlChars.Tab, ","c)
                    Dim lines As List(Of String) = ReadTextLines(path)
                    For r As Integer = 0 To lines.Count - 1
                        Dim cells As List(Of String) = ParseDelimitedLine(lines(r), delim)
                        For cIdx As Integer = 0 To cells.Count - 1
                            Dim loc As String = (r + 1).ToString() & "行目 " & (cIdx + 1).ToString() & "列目"
                            results.AddRange(checker.ScanText(cells(cIdx), fileName, loc, profile, exceptions))
                        Next
                    Next
                Else
                    Dim lines As List(Of String) = ReadTextLines(path)
                    For r As Integer = 0 To lines.Count - 1
                        results.AddRange(checker.ScanText(lines(r), fileName, (r + 1).ToString() & "行目", profile, exceptions))
                    Next
                End If
                AppLog.Write("点検完了: " & path & " / プロファイル=" & ProfileInfo.DisplayName(profile) & " / 検出=" & results.Count.ToString() & "件")
            Catch ex As Exception
                AppLog.Write("ファイル走査でエラー: " & path & " / " & ex.Message)
                Throw
            End Try
            Return results
        End Function

        ' テキスト読み取り: BOM優先、なければ UTF-8 (厳密) -> CP932 の順で解釈する
        Public Function ReadTextLines(path As String) As List(Of String)
            Dim lines As New List(Of String)()
            Try
                Dim bytes As Byte() = File.ReadAllBytes(path)
                Dim text As String
                If bytes.Length >= 3 AndAlso bytes(0) = &HEF AndAlso bytes(1) = &HBB AndAlso bytes(2) = &HBF Then
                    text = Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3)
                ElseIf bytes.Length >= 2 AndAlso bytes(0) = &HFF AndAlso bytes(1) = &HFE Then
                    text = Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2)
                Else
                    Try
                        text = New UTF8Encoding(False, True).GetString(bytes)
                    Catch ex As DecoderFallbackException
                        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)
                        text = Encoding.GetEncoding(932).GetString(bytes)
                    End Try
                End If
                Using sr As New StringReader(text)
                    Dim line As String = sr.ReadLine()
                    While line IsNot Nothing
                        lines.Add(line)
                        line = sr.ReadLine()
                    End While
                End Using
            Catch ex As Exception
                AppLog.Write("テキスト読み取りでエラー: " & path & " / " & ex.Message)
                Throw
            End Try
            Return lines
        End Function

        ' ダブルクォートを考慮した1行分の区切り解析 (改行を含む引用フィールドは対象外)
        Public Function ParseDelimitedLine(line As String, delim As Char) As List(Of String)
            Dim cells As New List(Of String)()
            If line Is Nothing Then
                cells.Add("")
                Return cells
            End If
            Dim sb As New StringBuilder()
            Dim inQuotes As Boolean = False
            Dim i As Integer = 0
            While i < line.Length
                Dim ch As Char = line(i)
                If inQuotes Then
                    If ch = """"c Then
                        If i + 1 < line.Length AndAlso line(i + 1) = """"c Then
                            sb.Append(""""c)
                            i += 1
                        Else
                            inQuotes = False
                        End If
                    Else
                        sb.Append(ch)
                    End If
                Else
                    If ch = """"c Then
                        inQuotes = True
                    ElseIf ch = delim Then
                        cells.Add(sb.ToString())
                        sb.Clear()
                    Else
                        sb.Append(ch)
                    End If
                End If
                i += 1
            End While
            cells.Add(sb.ToString())
            Return cells
        End Function
    End Module
End Namespace
