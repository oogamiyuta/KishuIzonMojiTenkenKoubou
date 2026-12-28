Option Strict On
Option Explicit On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Text

Namespace Core
    ' 置換候補1件 (検出文字 -> 候補)。承認されたものだけが別ファイル保存で使われる。
    Public Class ReplacementCandidate
        Public Property SourceText As String = ""    ' 対象文字そのもの
        Public Property CodePoint As String = ""     ' 例: U+9AD9
        Public Property Category As String = ""      ' 検出カテゴリ
        Public Property CandidateText As String = "" ' 置換候補 (削除の場合は空文字)
        Public Property CanApply As Boolean          ' 候補が機械的に適用できるか (候補なし・説明文だけのものは False)
        Public Property Approved As Boolean          ' 既定は False (未承認)。UIで本人が承認したものだけ True になる
    End Class

    ' 承認済み置換だけを別ファイルへ保存する処理 (UIから分離)。
    ' 元ファイルは絶対に上書きしない: 保存先が元ファイルと同じ場合は例外にする。
    ' 対応する保存形式はテキスト系 (txt / csv / tsv / md / log など) のみ。xlsx は対象外。
    Public Module ReplacementSaver
        ' 検出結果から、文字単位の置換候補一覧を作る (同じ文字は1件にまとめる)。
        ' 不可視文字の候補「削除」は空文字への置換として扱う。
        ' 候補が空、または IVS のような説明文だけの候補は CanApply=False にし、適用対象にしない。
        Public Function BuildCandidates(findings As List(Of Finding)) As List(Of ReplacementCandidate)
            Dim result As New List(Of ReplacementCandidate)()
            Try
                If findings Is Nothing Then Return result
                Dim seen As New HashSet(Of String)()
                For Each f In findings
                    If f Is Nothing OrElse String.IsNullOrEmpty(f.Text) Then Continue For
                    Dim key As String = f.Text & "|" & f.CodePoint
                    If seen.Contains(key) Then Continue For
                    seen.Add(key)
                    Dim cand As New ReplacementCandidate With {
                        .SourceText = f.Text,
                        .CodePoint = f.CodePoint,
                        .Category = f.Category,
                        .Approved = False}
                    If f.Category = "不可視文字" AndAlso f.Suggestion = "削除" Then
                        cand.CandidateText = ""
                        cand.CanApply = True
                    ElseIf String.IsNullOrEmpty(f.Suggestion) Then
                        cand.CandidateText = ""
                        cand.CanApply = False
                    ElseIf f.Category = "IVS(異体字セレクタ)" Then
                        ' 候補が説明文のため機械置換はしない (標準字形への置き換えは個別判断が必要)
                        cand.CandidateText = f.Suggestion
                        cand.CanApply = False
                    Else
                        cand.CandidateText = f.Suggestion
                        cand.CanApply = True
                    End If
                    result.Add(cand)
                Next
            Catch ex As Exception
                AppLog.Write("置換候補の作成でエラー: " & ex.Message)
                Throw
            End Try
            Return result
        End Function

        ' 承認済み (Approved=True かつ CanApply=True) の候補だけを文字列へ適用する。
        ' 長い対象文字から先に置換し、サロゲートペアなどの部分一致を避ける。
        Public Function ApplyApproved(text As String, candidates As List(Of ReplacementCandidate)) As String
            If String.IsNullOrEmpty(text) OrElse candidates Is Nothing Then Return If(text, "")
            Dim result As String = text
            Dim ordered As New List(Of ReplacementCandidate)()
            For Each c In candidates
                If c IsNot Nothing AndAlso c.Approved AndAlso c.CanApply AndAlso Not String.IsNullOrEmpty(c.SourceText) Then
                    ordered.Add(c)
                End If
            Next
            ordered.Sort(Function(a, b) b.SourceText.Length.CompareTo(a.SourceText.Length))
            For Each c In ordered
                result = result.Replace(c.SourceText, c.CandidateText)
            Next
            Return result
        End Function

        ' 元ファイルを読んで承認済み置換だけを適用し、別ファイルへ保存する。
        ' 戻り値: 実際に置換が起きた候補の件数。元ファイルは読み取りのみで変更しない。
        Public Function SaveReplacedCopy(sourcePath As String, destPath As String,
                                         candidates As List(Of ReplacementCandidate)) As Integer
            Try
                If String.IsNullOrWhiteSpace(sourcePath) OrElse Not File.Exists(sourcePath) Then
                    Throw New FileNotFoundException("置換元のファイルが見つかりません。", sourcePath)
                End If
                If String.IsNullOrWhiteSpace(destPath) Then
                    Throw New ArgumentException("保存先を指定してください。", NameOf(destPath))
                End If
                Dim srcFull As String = Path.GetFullPath(sourcePath)
                Dim dstFull As String = Path.GetFullPath(destPath)
                If String.Equals(srcFull, dstFull, StringComparison.OrdinalIgnoreCase) Then
                    Throw New InvalidOperationException("元ファイルは上書きできません。別のファイル名で保存してください。")
                End If
                Dim ext As String = Path.GetExtension(srcFull).ToLowerInvariant()
                If ext = ".xlsx" Then
                    Throw New NotSupportedException("xlsx は置換コピー保存の対象外です (テキスト系ファイルのみ対応)。")
                End If
                Dim original As String = ReadAllText(sourcePath)
                Dim replaced As String = ApplyApproved(original, candidates)
                Dim applied As Integer = 0
                If candidates IsNot Nothing Then
                    For Each c In candidates
                        If c IsNot Nothing AndAlso c.Approved AndAlso c.CanApply AndAlso
                           Not String.IsNullOrEmpty(c.SourceText) AndAlso original.Contains(c.SourceText) Then
                            applied += 1
                        End If
                    Next
                End If
                File.WriteAllText(destPath, replaced, New UTF8Encoding(True))
                AppLog.Write("置換コピーを保存: " & sourcePath & " -> " & destPath & " / 適用候補=" & applied.ToString() & "件 (元ファイルは変更なし)")
                Return applied
            Catch ex As Exception
                AppLog.Write("置換コピー保存でエラー: " & ex.Message)
                Throw
            End Try
        End Function

        ' FileScanner.ReadTextLines と同じ解釈 (BOM優先、なければ UTF-8 厳密 -> CP932) で全文を読む。
        ' 行単位ではなく全文を読み、改行はそのまま保持する。
        Private Function ReadAllText(path As String) As String
            Dim bytes As Byte() = File.ReadAllBytes(path)
            If bytes.Length >= 3 AndAlso bytes(0) = &HEF AndAlso bytes(1) = &HBB AndAlso bytes(2) = &HBF Then
                Return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3)
            End If
            If bytes.Length >= 2 AndAlso bytes(0) = &HFF AndAlso bytes(1) = &HFE Then
                Return Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2)
            End If
            Try
                Return New UTF8Encoding(False, True).GetString(bytes)
            Catch ex As DecoderFallbackException
                Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)
                Return Encoding.GetEncoding(932).GetString(bytes)
            End Try
        End Function
    End Module
End Namespace
