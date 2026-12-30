Option Strict On
Option Explicit On
Imports System
Imports System.Collections.Generic
Imports System.Text

Namespace Core
    ' 機種依存文字の判定ロジック (UIから分離)。
    ' 検出カテゴリ: 拡張漢字 / Unicode専用文字 / IVS(異体字セレクタ) / 不可視文字 / 半角カナ /
    '               JIS X 0208外 / CP932外 (プロファイル依存)
    ' 判定は読み取り専用: このクラス自体は文字列やファイルを書き換えない。
    ' 置換は ReplacementSaver が、承認された候補だけを別ファイルへの保存時に適用する。
    Public Class CharChecker
        ' 拡張漢字 (CP932のIBM/NEC拡張や互換漢字など) -> 標準字の候補
        Private Shared ReadOnly ExtendedKanji As New Dictionary(Of Integer, String) From {
            {&H9AD9, "高"},   ' 髙
            {&HFA11, "崎"},   ' 﨑
            {&HFA10, "塚"},   ' 塚
            {&HFA12, "晴"},   ' 晴
            {&H5D8C, "島"},   ' 嶌
            {&H20BB7, "吉"}   ' 𠮷
        }

        ' Unicode専用文字のうち、よくあるものの置換候補
        Private Shared ReadOnly UnicodeOnlySuggestions As New Dictionary(Of Integer, String) From {
            {&H32FF, "令和"},  ' ㋿
            {&H3231, "(株)"},  ' ㈱
            {&H3232, "(有)"},  ' ㈲
            {&H3239, "(代)"},  ' ㈹
            {&H33A1, "平方メートル"} ' ㎡
        }

        Private Const HalfwidthChars As String = "｡｢｣､･ｦｧｨｩｪｫｬｭｮｯｰｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜﾝﾞﾟ"
        Private Const FullwidthChars As String = "。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン゛゜"

        Private Shared ReadOnly Cp932Encoding As Encoding = CreateEncoding(932)
        Private Shared ReadOnly EucJpEncoding As Encoding = CreateEncoding(51932) ' EUC-JP (バイト列で JIS X 0208 の範囲を判定する)

        Private Shared Function CreateEncoding(codepage As Integer) As Encoding
            Try
                Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)
                Return Encoding.GetEncoding(codepage, New EncoderExceptionFallback(), New DecoderExceptionFallback())
            Catch ex As Exception
                AppLog.Write("文字コード " & codepage.ToString() & " の初期化に失敗: " & ex.Message)
                Return Nothing
            End Try
        End Function

        Private Shared Function CanEncode(enc As Encoding, s As String) As Boolean
            If enc Is Nothing Then Return True ' 判定できない場合は誤検出を避けて通す (SelfTestで検知する)
            Try
                enc.GetBytes(s)
                Return True
            Catch ex As EncoderFallbackException
                Return False
            Catch ex As Exception
                AppLog.Write("エンコード可否判定でエラー: " & ex.Message)
                Return True
            End Try
        End Function

        ' JIS X 0208 の文字だけかどうかを EUC-JP のバイト列で判定する。
        ' 0x8E は JIS X 0201 (半角カナ)、0x8F は JIS X 0212 の接頭辞で、どちらも JIS X 0208 ではない。
        ' (ISO-2022-JP のエンコーダは .NET では CP932 と同じ文字集合を通してしまうため、判定には使わない)
        ' なお波ダッシュ (U+301C、JIS 1-33) とマイナス (U+2212、JIS 1-29) は JIS X 0208 の文字だが、
        ' .NET の EUC-JP 表では全角チルダ (U+FF5E) / 全角ハイフンマイナス (U+FF0D) 側に寄せられ変換できないため、明示的に含める。
        Private Shared Function IsInJisX0208(s As String, cp As Integer) As Boolean
            If cp = &H301C OrElse cp = &H2212 Then Return True
            If EucJpEncoding Is Nothing Then Return True ' 判定できない場合は誤検出を避けて通す (SelfTestで検知する)
            Try
                Dim bytes As Byte() = EucJpEncoding.GetBytes(s)
                For Each b As Byte In bytes
                    If b = &H8E OrElse b = &H8F Then Return False
                Next
                Return True
            Catch ex As EncoderFallbackException
                Return False
            Catch ex As Exception
                AppLog.Write("JIS X 0208判定でエラー: " & ex.Message)
                Return True
            End Try
        End Function

        Public Shared Function HalfwidthToFullwidth(s As String) As String
            If String.IsNullOrEmpty(s) Then Return ""
            Dim sb As New StringBuilder()
            For Each ch As Char In s
                Dim idx As Integer = HalfwidthChars.IndexOf(ch)
                If idx >= 0 AndAlso idx < FullwidthChars.Length Then
                    sb.Append(FullwidthChars(idx))
                Else
                    sb.Append(ch)
                End If
            Next
            Return sb.ToString()
        End Function

        Private Shared Function IsInvisible(cp As Integer) As Boolean
            Return cp = &H200B OrElse cp = &H200C OrElse cp = &H200D OrElse cp = &HFEFF OrElse
                   cp = &HAD OrElse cp = &H2060 OrElse cp = &H180E
        End Function

        Private Shared Function IsUnicodeOnly(cp As Integer) As Boolean
            Return (cp >= &H2160 AndAlso cp <= &H217F) OrElse   ' ローマ数字
                   (cp >= &H2460 AndAlso cp <= &H24FF) OrElse   ' 囲み英数字 (丸数字など)
                   (cp >= &H3200 AndAlso cp <= &H32FF) OrElse   ' 囲みCJK・元号記号 (㋿など)
                   (cp >= &H3300 AndAlso cp <= &H33FF) OrElse   ' 四角囲みCJK・単位記号
                   (cp >= &H1F300 AndAlso cp <= &H1FAFF)        ' 絵文字など
        End Function

        Private Shared Function IsIvs(cp As Integer) As Boolean
            Return (cp >= &HFE00 AndAlso cp <= &HFE0F) OrElse (cp >= &HE0100 AndAlso cp <= &HE01EF)
        End Function

        ' 1文字 (コードポイント) を分類する。問題なければ Nothing。
        Public Function Classify(singleChar As String, cp As Integer, profile As SubmissionProfile) As Finding
            Try
                If cp < &H20 OrElse cp = &H7F Then Return Nothing

                If ExtendedKanji.ContainsKey(cp) Then
                    Return New Finding With {
                        .Text = singleChar, .CodePoint = FormatCodePoint(cp),
                        .Category = "拡張漢字",
                        .Reason = "提出先のシステムで文字化け・欠落しやすい拡張漢字です",
                        .Suggestion = ExtendedKanji(cp)}
                End If

                If IsIvs(cp) Then
                    Return New Finding With {
                        .Text = singleChar, .CodePoint = FormatCodePoint(cp),
                        .Category = "IVS(異体字セレクタ)",
                        .Reason = "異体字セレクタ付きの字形は提出先で標準字形に戻ったり欠落したりします",
                        .Suggestion = "標準字形への置き換えを検討"}
                End If

                If IsInvisible(cp) Then
                    Return New Finding With {
                        .Text = singleChar, .CodePoint = FormatCodePoint(cp),
                        .Category = "不可視文字",
                        .Reason = "見えない制御文字が混入しています。検索や照合で一致しない原因になります",
                        .Suggestion = "削除"}
                End If

                If cp >= &HFF61 AndAlso cp <= &HFF9F Then
                    Return New Finding With {
                        .Text = singleChar, .CodePoint = FormatCodePoint(cp),
                        .Category = "半角カナ",
                        .Reason = "半角カナは提出先で文字化けや表示崩れの原因になります",
                        .Suggestion = HalfwidthToFullwidth(singleChar)}
                End If

                If IsUnicodeOnly(cp) Then
                    Dim suggestion As String = ""
                    If UnicodeOnlySuggestions.ContainsKey(cp) Then suggestion = UnicodeOnlySuggestions(cp)
                    Return New Finding With {
                        .Text = singleChar, .CodePoint = FormatCodePoint(cp),
                        .Category = "Unicode専用文字",
                        .Reason = "Unicodeでしか表現できない記号・囲み文字です",
                        .Suggestion = suggestion}
                End If

                ' プロファイル依存の汎用判定 (カテゴリ判定で拾った文字はここでは重ねない)
                Dim needsJis As Boolean = (profile = SubmissionProfile.JisX0208Only OrElse profile = SubmissionProfile.EApplication)
                Dim needsCp932 As Boolean = (profile = SubmissionProfile.Cp932Strict OrElse profile = SubmissionProfile.EApplication)
                If needsJis AndAlso Not IsInJisX0208(singleChar, cp) Then
                    Return New Finding With {
                        .Text = singleChar, .CodePoint = FormatCodePoint(cp),
                        .Category = "JIS X 0208外",
                        .Reason = "JIS X 0208に含まれない文字です (プロファイル: " & ProfileInfo.DisplayName(profile) & ")",
                        .Suggestion = ""}
                End If
                If needsCp932 AndAlso Not CanEncode(Cp932Encoding, singleChar) Then
                    Return New Finding With {
                        .Text = singleChar, .CodePoint = FormatCodePoint(cp),
                        .Category = "CP932外",
                        .Reason = "CP932 (Shift_JIS) で表現できない文字です (プロファイル: " & ProfileInfo.DisplayName(profile) & ")",
                        .Suggestion = ""}
                End If

                Return Nothing
            Catch ex As Exception
                AppLog.Write("文字分類でエラー: " & ex.Message)
                Return Nothing
            End Try
        End Function

        Public Shared Function FormatCodePoint(cp As Integer) As String
            Return "U+" & cp.ToString("X4")
        End Function

        ' 文字列を走査して検出結果を返す。例外辞書に含まれる語の範囲は除外する。
        Public Function ScanText(text As String, fileName As String, location As String,
                                 profile As SubmissionProfile, exceptions As ExceptionDictionary) As List(Of Finding)
            Dim result As New List(Of Finding)()
            Try
                If String.IsNullOrEmpty(text) Then Return result
                Dim covered As Boolean() = If(exceptions Is Nothing, New Boolean() {}, exceptions.CoveredMask(text))
                Dim i As Integer = 0
                While i < text.Length
                    Dim cp As Integer
                    Dim chLen As Integer
                    Try
                        cp = Char.ConvertToUtf32(text, i)
                        chLen = If(cp > &HFFFF, 2, 1)
                    Catch ex As Exception
                        cp = AscW(text(i))
                        chLen = 1
                    End Try
                    Dim coveredHere As Boolean = (i < covered.Length AndAlso covered(i))
                    If Not coveredHere Then
                        Dim f As Finding = Classify(text.Substring(i, chLen), cp, profile)
                        If f IsNot Nothing Then
                            f.FileName = fileName
                            f.Location = location
                            f.Position = i
                            result.Add(f)
                        End If
                    End If
                    i += chLen
                End While
            Catch ex As Exception
                AppLog.Write("文字列の走査でエラー: " & ex.Message)
            End Try
            Return result
        End Function
    End Class
End Namespace
