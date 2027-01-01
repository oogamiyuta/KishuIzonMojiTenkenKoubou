Option Strict On
Option Explicit On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Text

Namespace Core
    ' hub 375: 文字コード判定に確信度を付け、デコード結果のプレビューを返す。
    ' 既存の自動判定の既定動作 (BOM優先、なければ UTF-8 (厳密) -> CP932) は維持し、
    ' ここではその判定過程を可視化する情報 (確信度・根拠・プレビュー) を付け足す。
    ' 確信度が低い場合は、利用者が手動で文字コードを選び直せるよう DecodeWithName / PreviewLinesFromBytes を用意する。
    Public Module EncodingDetection
        Public Const NameUtf8 As String = "UTF-8"
        Public Const NameUtf8Bom As String = "UTF-8 (BOM)"
        Public Const NameUtf16Le As String = "UTF-16 LE"
        Public Const NameUtf16Be As String = "UTF-16 BE"
        Public Const NameCp932 As String = "Shift_JIS (CP932)"
        Public Const NameUnknown As String = "不明"

        ' 手動選択欄に出す候補 (先頭は自動判定)
        Public ReadOnly ManualChoices As String() = {NameUtf8, NameCp932, NameUtf16Le}

        Private Function StrictEncoding(codepage As Integer) As Encoding
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)
            Return Encoding.GetEncoding(codepage, New EncoderExceptionFallback(), New DecoderExceptionFallback())
        End Function

        ' 指定した名前の文字コードでデコードする (BOMは取り除く)。失敗時は置換文字で読み直す。
        Public Function DecodeWithName(bytes As Byte(), encodingName As String) As String
            If bytes Is Nothing OrElse bytes.Length = 0 Then Return ""
            Try
                If encodingName IsNot Nothing AndAlso encodingName.Contains("UTF-16 LE") Then
                    Dim offset As Integer = If(bytes.Length >= 2 AndAlso bytes(0) = &HFF AndAlso bytes(1) = &HFE, 2, 0)
                    Return Encoding.Unicode.GetString(bytes, offset, bytes.Length - offset)
                End If
                If encodingName IsNot Nothing AndAlso encodingName.Contains("UTF-16 BE") Then
                    Dim offset As Integer = If(bytes.Length >= 2 AndAlso bytes(0) = &HFE AndAlso bytes(1) = &HFF, 2, 0)
                    Return Encoding.BigEndianUnicode.GetString(bytes, offset, bytes.Length - offset)
                End If
                If encodingName IsNot Nothing AndAlso (encodingName.Contains("CP932") OrElse encodingName.Contains("Shift_JIS")) Then
                    Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)
                    Return Encoding.GetEncoding(932).GetString(bytes)
                End If
                ' UTF-8 / UTF-8 (BOM) / 不明 (既定は UTF-8 として読む)
                Dim utf8Offset As Integer = If(bytes.Length >= 3 AndAlso bytes(0) = &HEF AndAlso bytes(1) = &HBB AndAlso bytes(2) = &HBF, 3, 0)
                Return Encoding.UTF8.GetString(bytes, utf8Offset, bytes.Length - utf8Offset)
            Catch ex As Exception
                AppLog.Write("指定文字コードでのデコードでエラー: " & ex.Message)
                Return Encoding.UTF8.GetString(bytes)
            End Try
        End Function

        ' バイト列から文字コードを判定し、確信度・根拠・プレビュー (先頭 maxPreviewLines 行) を返す。
        Public Function DetectFromBytes(bytes As Byte(), Optional maxPreviewLines As Integer = 5) As EncodingDetectionResult
            Dim result As New EncodingDetectionResult()
            Try
                If bytes Is Nothing OrElse bytes.Length = 0 Then
                    result.EncodingName = NameUtf8
                    result.CodePage = 65001
                    result.Confidence = 50
                    result.Reason = "空のファイルのため判定できませんでした"
                    Return result
                End If

                If bytes.Length >= 3 AndAlso bytes(0) = &HEF AndAlso bytes(1) = &HBB AndAlso bytes(2) = &HBF Then
                    result.EncodingName = NameUtf8Bom
                    result.CodePage = 65001
                    result.Confidence = 100
                    result.Reason = "UTF-8のBOM (EF BB BF) が付いています"
                ElseIf bytes.Length >= 2 AndAlso bytes(0) = &HFF AndAlso bytes(1) = &HFE Then
                    result.EncodingName = NameUtf16Le
                    result.CodePage = 1200
                    result.Confidence = 100
                    result.Reason = "UTF-16 LEのBOM (FF FE) が付いています"
                ElseIf bytes.Length >= 2 AndAlso bytes(0) = &HFE AndAlso bytes(1) = &HFF Then
                    result.EncodingName = NameUtf16Be
                    result.CodePage = 1201
                    result.Confidence = 100
                    result.Reason = "UTF-16 BEのBOM (FE FF) が付いています"
                Else
                    Dim isAsciiOnly As Boolean = True
                    For Each b As Byte In bytes
                        If b >= &H80 Then
                            isAsciiOnly = False
                            Exit For
                        End If
                    Next
                    Dim utf8Ok As Boolean = True
                    Try
                        Call New UTF8Encoding(False, True).GetString(bytes)
                    Catch ex As DecoderFallbackException
                        utf8Ok = False
                    End Try
                    If utf8Ok AndAlso isAsciiOnly Then
                        result.EncodingName = NameUtf8
                        result.CodePage = 65001
                        result.Confidence = 60
                        result.Reason = "ASCII文字だけのため、UTF-8とCP932のどちらとも解釈できます (低確信度)"
                    ElseIf utf8Ok Then
                        result.EncodingName = NameUtf8
                        result.CodePage = 65001
                        result.Confidence = 95
                        result.Reason = "UTF-8として厳密にデコードできました"
                    Else
                        Dim cp932Ok As Boolean = True
                        Try
                            Call StrictEncoding(932).GetString(bytes)
                        Catch ex As DecoderFallbackException
                            cp932Ok = False
                        Catch ex As Exception
                            cp932Ok = False
                        End Try
                        If cp932Ok Then
                            result.EncodingName = NameCp932
                            result.CodePage = 932
                            result.Confidence = 85
                            result.Reason = "UTF-8としてデコードできず、CP932としてデコードできました"
                        Else
                            result.EncodingName = NameUnknown
                            result.CodePage = 0
                            result.Confidence = 20
                            result.Reason = "UTF-8でもCP932でも厳密にデコードできませんでした (低確信度)"
                        End If
                    End If
                End If

                If maxPreviewLines > 0 Then
                    result.PreviewLines = PreviewLinesFromBytes(bytes, result.EncodingName, maxPreviewLines)
                End If
            Catch ex As Exception
                AppLog.Write("文字コード判定でエラー: " & ex.Message)
                result.EncodingName = NameUnknown
                result.CodePage = 0
                result.Confidence = 0
                result.Reason = "判定中にエラーが発生しました: " & ex.Message
            End Try
            Return result
        End Function

        ' 指定した文字コードでデコードした先頭 maxLines 行を返す (手動選択時のプレビュー用)。
        Public Function PreviewLinesFromBytes(bytes As Byte(), encodingName As String, maxLines As Integer) As List(Of String)
            Dim lines As New List(Of String)()
            Try
                If bytes Is Nothing OrElse maxLines <= 0 Then Return lines
                Dim text As String = DecodeWithName(bytes, encodingName)
                Using sr As New StringReader(text)
                    Dim line As String = sr.ReadLine()
                    While line IsNot Nothing AndAlso lines.Count < maxLines
                        lines.Add(line)
                        line = sr.ReadLine()
                    End While
                End Using
            Catch ex As Exception
                AppLog.Write("プレビュー生成でエラー: " & ex.Message)
            End Try
            Return lines
        End Function

        ' ファイルを読み取り、文字コード判定 (確信度・プレビュー付き) を返す。
        Public Function DetectFromFile(path As String, Optional maxPreviewLines As Integer = 5) As EncodingDetectionResult
            Try
                Return DetectFromBytes(File.ReadAllBytes(path), maxPreviewLines)
            Catch ex As Exception
                AppLog.Write("文字コード判定でエラー: " & path & " / " & ex.Message)
                Dim result As New EncodingDetectionResult()
                result.EncodingName = NameUnknown
                result.Confidence = 0
                result.Reason = "ファイルの読み取りに失敗しました: " & ex.Message
                Return result
            End Try
        End Function
    End Module
End Namespace
