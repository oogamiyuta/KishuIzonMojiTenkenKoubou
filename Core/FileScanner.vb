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
        ' hub 361: 走査元の文字列と実ファイルの行番号から、検出結果へ行番号・前後文を付け足す。
        Private Sub StampContext(findings As List(Of Finding), sourceText As String, lineNumber As Integer)
            If findings Is Nothing Then Return
            For Each f In findings
                FindingContext.FillContext(f, sourceText)
                If lineNumber > 0 Then f.LineNumber = lineNumber
            Next
        End Sub

        Public Function ScanFile(path As String, profile As SubmissionProfile,
                                 exceptions As ExceptionDictionary, checker As CharChecker) As List(Of Finding)
            Dim results As New List(Of Finding)()
            Try
                Dim fileName As String = System.IO.Path.GetFileName(path)
                ' (b) ファイル名も走査する
                Dim nameFindings As List(Of Finding) = checker.ScanText(fileName, fileName, "ファイル名", profile, exceptions)
                StampContext(nameFindings, fileName, 0)
                For Each f In nameFindings
                    f.LineNumber = 0 ' ファイル名には行番号がない
                Next
                results.AddRange(nameFindings)

                Dim ext As String = System.IO.Path.GetExtension(path).ToLowerInvariant()
                If ext = ".xlsx" Then
                    For Each cell In XlsxReader.ReadCells(path)
                        If cell.Text <> "" Then
                            Dim cellFindings As List(Of Finding) = checker.ScanText(cell.Text, fileName, cell.Sheet & "!" & cell.Ref, profile, exceptions)
                            StampContext(cellFindings, cell.Text, 0)
                            For Each f In cellFindings
                                f.LineNumber = 0 ' セル位置は Location で示す
                            Next
                            results.AddRange(cellFindings)
                        End If
                    Next
                ElseIf ext = ".csv" OrElse ext = ".tsv" Then
                    Dim delim As Char = If(ext = ".tsv", ControlChars.Tab, ","c)
                    Dim lines As List(Of String) = ReadTextLines(path)
                    For r As Integer = 0 To lines.Count - 1
                        Dim cells As List(Of String) = ParseDelimitedLine(lines(r), delim)
                        For cIdx As Integer = 0 To cells.Count - 1
                            Dim loc As String = (r + 1).ToString() & "行目 " & (cIdx + 1).ToString() & "列目"
                            Dim cellFindings As List(Of Finding) = checker.ScanText(cells(cIdx), fileName, loc, profile, exceptions)
                            StampContext(cellFindings, cells(cIdx), r + 1)
                            results.AddRange(cellFindings)
                        Next
                    Next
                Else
                    Dim lines As List(Of String) = ReadTextLines(path)
                    For r As Integer = 0 To lines.Count - 1
                        Dim lineFindings As List(Of Finding) = checker.ScanText(lines(r), fileName, (r + 1).ToString() & "行目", profile, exceptions)
                        StampContext(lineFindings, lines(r), r + 1)
                        results.AddRange(lineFindings)
                    Next
                End If
                AppLog.Write("点検完了: " & path & " / プロファイル=" & ProfileInfo.DisplayName(profile) & " / 検出=" & results.Count.ToString() & "件")
            Catch ex As Exception
                AppLog.Write("ファイル走査でエラー: " & path & " / " & ex.Message)
                Throw
            End Try
            Return results
        End Function

        ' hub 375: 点検前に使う文字コード判定 (確信度とデコードプレビュー付き)
        Public Function DetectFileEncoding(path As String, Optional maxPreviewLines As Integer = 5) As EncodingDetectionResult
            Return EncodingDetection.DetectFromFile(path, maxPreviewLines)
        End Function

        ' hub 375: 指定した文字コードで読み直した先頭行プレビュー (手動選択時の確認用)
        Public Function GetEncodingPreview(path As String, encodingName As String, Optional maxLines As Integer = 5) As List(Of String)
            Dim lines As New List(Of String)()
            Try
                Dim bytes As Byte() = File.ReadAllBytes(path)
                Return EncodingDetection.PreviewLinesFromBytes(bytes, encodingName, maxLines)
            Catch ex As Exception
                AppLog.Write("プレビュー取得でエラー: " & path & " / " & ex.Message)
                Return lines
            End Try
        End Function

        ' テキスト読み取り: BOM優先、なければ UTF-8 (厳密) -> CP932 の順で解釈する
        ' (hub 375以降は EncodingDetection に集約したが、既定の判定順と結果は従来どおり)
        Public Function ReadTextLines(path As String) As List(Of String)
            Return ReadTextLinesWithEncoding(path, "")
        End Function

        ' テキスト読み取り: encodingName が空でなければ、その文字コードで読み直す (hub 375の手動選択用)。
        Public Function ReadTextLinesWithEncoding(path As String, encodingName As String) As List(Of String)
            Dim lines As New List(Of String)()
            Try
                Dim bytes As Byte() = File.ReadAllBytes(path)
                Dim text As String
                If Not String.IsNullOrEmpty(encodingName) Then
                    text = EncodingDetection.DecodeWithName(bytes, encodingName)
                Else
                    Dim detected As EncodingDetectionResult = EncodingDetection.DetectFromBytes(bytes, 0)
                    If detected.EncodingName = EncodingDetection.NameUnknown Then
                        ' 従来のフォールバック: 置換を許して CP932 で読む
                        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)
                        text = Encoding.GetEncoding(932).GetString(bytes)
                    Else
                        text = EncodingDetection.DecodeWithName(bytes, detected.EncodingName)
                    End If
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
