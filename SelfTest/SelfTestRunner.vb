Option Strict On
Option Explicit On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.IO.Compression
Imports System.Linq
Imports System.Text
Imports KishuIzonMojiTenkenKoubou.Core

Namespace SelfTest
    Public Module SelfTestRunner
        Public Function Run(outputFolder As String) As Integer
            Dim lines As New List(Of String)()
            Dim failures As Integer = 0
            Dim check As Action(Of String, Boolean) = Sub(name, ok)
                                                           lines.Add(If(ok, "PASS: ", "FAIL: ") & name)
                                                           If Not ok Then failures += 1
                                                       End Sub
            Try
                Dim workDir As String = Path.Combine(outputFolder, "fixture")
                If Directory.Exists(workDir) Then Directory.Delete(workDir, True)
                Directory.CreateDirectory(workDir)

                Dim checker As New CharChecker()
                Dim noDict As ExceptionDictionary = ExceptionDictionary.FromLines(New String() {})

                ' --- 拡張漢字 ---
                Dim f1 = checker.ScanText("髙橋さん", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                check("拡張漢字: 髙橋さん で1件検出", f1.Count = 1)
                check("拡張漢字: カテゴリと候補 (高) と位置0",
                      f1.Count = 1 AndAlso f1(0).Category = "拡張漢字" AndAlso f1(0).Suggestion = "高" AndAlso
                      f1(0).Position = 0 AndAlso f1(0).CodePoint = "U+9AD9")

                ' --- 例外辞書 (語全体が一致すれば除外、部分一致では除外しない) ---
                Dim dictName As ExceptionDictionary = ExceptionDictionary.FromLines(New String() {"# 人名の例外", "髙橋", ""})
                check("例外辞書: コメントと空行を除いて1語", dictName.Count = 1)
                Dim f2 = checker.ScanText("髙橋さん", "test.txt", "1行目", SubmissionProfile.Cp932Strict, dictName)
                check("例外辞書: 髙橋 は検出から除外される", f2.Count = 0)
                Dim dictPartial As ExceptionDictionary = ExceptionDictionary.FromLines(New String() {"橋"})
                Dim f2b = checker.ScanText("髙橋さん", "test.txt", "1行目", SubmissionProfile.Cp932Strict, dictPartial)
                check("例外辞書: 橋だけでは 髙 は除外されない", f2b.Count = 1)

                ' --- Unicode専用文字 ---
                Dim f3 = checker.ScanText("㋿から勤務", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                check("Unicode専用文字: ㋿ を検出し候補は 令和",
                      f3.Count = 1 AndAlso f3(0).Category = "Unicode専用文字" AndAlso f3(0).Suggestion = "令和" AndAlso f3(0).CodePoint = "U+32FF")
                Dim f3b = checker.ScanText("順位は①です", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                check("Unicode専用文字: 丸数字 ① を検出",
                      f3b.Count = 1 AndAlso f3b(0).Category = "Unicode専用文字")

                ' --- IVS (サロゲートペアの異体字セレクタ + BMPのVS16) ---
                Dim ivsText As String = "葛" & Char.ConvertFromUtf32(&HE0100) & "飾区"
                Dim f4 = checker.ScanText(ivsText, "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                check("IVS: U+E0100 を検出",
                      f4.Count = 1 AndAlso f4(0).Category = "IVS(異体字セレクタ)" AndAlso f4(0).CodePoint = "U+E0100" AndAlso f4(0).Position = 1)
                Dim f4b = checker.ScanText("あ" & ChrW(&HFE0F), "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                check("IVS: U+FE0F (VS16) を検出",
                      f4b.Count = 1 AndAlso f4b(0).Category = "IVS(異体字セレクタ)")

                ' --- 不可視文字 ---
                Dim f5 = checker.ScanText("あ" & ChrW(&H200B) & "い", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                check("不可視文字: U+200B (ゼロ幅スペース) を検出",
                      f5.Count = 1 AndAlso f5(0).Category = "不可視文字" AndAlso f5(0).Position = 1)

                ' --- 半角カナ ---
                Dim f6 = checker.ScanText("ｱｲｳｴｵ", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                check("半角カナ: 5件検出し候補は全角",
                      f6.Count = 5 AndAlso f6(0).Category = "半角カナ" AndAlso f6(0).Suggestion = "ア" AndAlso f6(4).Suggestion = "オ")
                check("半角カナ変換: ｶｷｸ -> カキク", CharChecker.HalfwidthToFullwidth("ｶｷｸ") = "カキク")

                ' --- プロファイルで判定が変わること ---
                ' € (U+20AC) は CP932 でも JIS X 0208 でも表現できないが、理由 (カテゴリ) がプロファイルで変わる
                Dim eurCp = checker.ScanText("費用は€です", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                Dim eurJis = checker.ScanText("費用は€です", "test.txt", "1行目", SubmissionProfile.JisX0208Only, noDict)
                Dim eurEapp = checker.ScanText("費用は€です", "test.txt", "1行目", SubmissionProfile.EApplication, noDict)
                check("プロファイル: € は CP932厳密 では CP932外 になる",
                      eurCp.Count = 1 AndAlso eurCp(0).Category = "CP932外")
                check("プロファイル: € は JIS X 0208のみ では JIS X 0208外 になる",
                      eurJis.Count = 1 AndAlso eurJis(0).Category = "JIS X 0208外")
                check("プロファイル: € は 電子申請向け でも検出される", eurEapp.Count = 1)
                ' 〜 (U+301C 波ダッシュ) は JIS X 0208 の文字だが、.NET の厳密な CP932 では U+FF5E 側に寄せられ表現できない
                Dim waveCp = checker.ScanText("波〜ダッシュ", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                Dim waveJis = checker.ScanText("波〜ダッシュ", "test.txt", "1行目", SubmissionProfile.JisX0208Only, noDict)
                Dim waveEapp = checker.ScanText("波〜ダッシュ", "test.txt", "1行目", SubmissionProfile.EApplication, noDict)
                check("プロファイル: 〜 は CP932厳密 では CP932外 になる",
                      waveCp.Count = 1 AndAlso waveCp(0).Category = "CP932外" AndAlso waveCp(0).CodePoint = "U+301C")
                check("プロファイル: 〜 は JIS X 0208のみ では検出されない", waveJis.Count = 0)
                check("プロファイル: 〜 は 電子申請向け では CP932外 になる",
                      waveEapp.Count = 1 AndAlso waveEapp(0).Category = "CP932外")
                ' 外字 (私用領域 U+E000) は CP932 の外字領域では表現できるが JIS X 0208 にはない
                Dim gaijiText As String = "外字" & Char.ConvertFromUtf32(&HE000) & "です"
                Dim gaijiCp = checker.ScanText(gaijiText, "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                Dim gaijiJis = checker.ScanText(gaijiText, "test.txt", "1行目", SubmissionProfile.JisX0208Only, noDict)
                check("プロファイル: 外字 U+E000 は CP932厳密 では検出されない", gaijiCp.Count = 0)
                check("プロファイル: 外字 U+E000 は JIS X 0208のみ では JIS X 0208外 になる",
                      gaijiJis.Count = 1 AndAlso gaijiJis(0).Category = "JIS X 0208外")
                ' ヘブライ文字 א (U+05D0) は CP932 でも JIS X 0208 でも表現できない
                Dim hebCp = checker.ScanText("記号אです", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                check("プロファイル: U+05D0 は CP932厳密 で CP932外 になる",
                      hebCp.Count = 1 AndAlso hebCp(0).Category = "CP932外")
                ' 問題のない文は全プロファイルで0件
                Dim clean As String = "こんにちは、提出書類を確認しました。金額は1,234円です。"
                check("クリーンな文は全プロファイルで0件",
                      checker.ScanText(clean, "t", "1行目", SubmissionProfile.Cp932Strict, noDict).Count = 0 AndAlso
                      checker.ScanText(clean, "t", "1行目", SubmissionProfile.JisX0208Only, noDict).Count = 0 AndAlso
                      checker.ScanText(clean, "t", "1行目", SubmissionProfile.EApplication, noDict).Count = 0)

                ' --- ファイル名の走査 (内容はクリーンでもファイル名で検出) ---
                Dim namePath As String = Path.Combine(workDir, "髙橋メモ.txt")
                File.WriteAllText(namePath, "問題ありません", New UTF8Encoding(True))
                Dim f7 = FileScanner.ScanFile(namePath, SubmissionProfile.Cp932Strict, noDict, checker)
                check("ファイル名走査: 髙橋メモ.txt のファイル名で1件検出",
                      f7.Count = 1 AndAlso f7(0).Location = "ファイル名" AndAlso f7(0).Text = "髙")
                Dim f7b = FileScanner.ScanFile(namePath, SubmissionProfile.Cp932Strict, dictName, checker)
                check("ファイル名走査: 例外辞書 髙橋 でファイル名検出も除外される", f7b.Count = 0)

                ' --- テキストの行番号 ---
                Dim txtPath As String = Path.Combine(workDir, "plain.txt")
                File.WriteAllText(txtPath, "問題ありません" & Environment.NewLine & "半角ｱｲｳです", New UTF8Encoding(True))
                Dim f8 = FileScanner.ScanFile(txtPath, SubmissionProfile.Cp932Strict, noDict, checker)
                check("テキスト: 2行目の半角カナを行番号付きで検出",
                      f8.Count = 3 AndAlso f8(0).Location = "2行目")

                ' --- CSV の行・列 ---
                Dim csvPath As String = Path.Combine(workDir, "list.csv")
                File.WriteAllText(csvPath, "氏名,備考" & Environment.NewLine & "山田,㋿から勤務", New UTF8Encoding(True))
                Dim f9 = FileScanner.ScanFile(csvPath, SubmissionProfile.Cp932Strict, noDict, checker)
                check("CSV: 2行目 2列目 の ㋿ をセル位置付きで検出",
                      f9.Count = 1 AndAlso f9(0).Location = "2行目 2列目" AndAlso f9(0).Category = "Unicode専用文字")

                ' --- xlsx のセル位置 (その場で最小xlsxを組み立てて読む) ---
                Dim xlsxPath As String = Path.Combine(workDir, "book.xlsx")
                BuildMinimalXlsx(xlsxPath)
                Dim f10 = FileScanner.ScanFile(xlsxPath, SubmissionProfile.Cp932Strict, noDict, checker)
                check("xlsx: 﨑 をセル位置つきで検出",
                      f10.Count = 1 AndAlso f10(0).Category = "拡張漢字" AndAlso f10(0).Suggestion = "崎")
                check("xlsx: 場所がシート名とセル番地 (点検シート!B2)",
                      f10.Count = 1 AndAlso f10(0).Location = "点検シート!B2")
                lines.Add("INFO: xlsx findings=" & f10.Count.ToString() &
                          If(f10.Count > 0, " / " & f10(0).Location & " / " & f10(0).Text & " / " & f10(0).CodePoint, ""))

                ' --- CSV書き出し ---
                Dim csvOut As String = Path.Combine(outputFolder, "selftest-result.csv")
                Dim all As New List(Of Finding)()
                all.AddRange(f1) : all.AddRange(f9) : all.AddRange(f10)
                CsvExporter.Export(all, csvOut)
                Dim exported As String = File.ReadAllText(csvOut, Encoding.UTF8)
                check("CSV書き出し: ヘッダーと 髙・㋿・﨑 の行を含む",
                      exported.Contains("ファイル名,場所,位置") AndAlso exported.Contains("髙") AndAlso
                      exported.Contains("㋿") AndAlso exported.Contains("点検シート!B2"))

                ' --- 置換候補の提示データ (検出文字 -> 候補の対応) ---
                Dim candFindings As New List(Of Finding)()
                candFindings.AddRange(checker.ScanText("髙橋と㋿とｱ", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict))
                candFindings.AddRange(checker.ScanText("髙が重複", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict))
                Dim candidates As List(Of ReplacementCandidate) = ReplacementSaver.BuildCandidates(candFindings)
                Dim candMap As New Dictionary(Of String, ReplacementCandidate)()
                For Each c In candidates
                    candMap(c.SourceText) = c
                Next
                check("置換候補: 検出文字ごとに候補が対応する (髙->高, ㋿->令和, ｱ->ア)",
                      candMap.ContainsKey("髙") AndAlso candMap("髙").CandidateText = "高" AndAlso candMap("髙").CanApply AndAlso
                      candMap.ContainsKey("㋿") AndAlso candMap("㋿").CandidateText = "令和" AndAlso
                      candMap.ContainsKey("ｱ") AndAlso candMap("ｱ").CandidateText = "ア")
                check("置換候補: 同じ文字は1件にまとまり、既定は未承認",
                      candidates.Count = 3 AndAlso Not candidates.Exists(Function(c) c.Approved))

                ' --- 承認分だけの置換 (未承認・候補なしは置換しない) ---
                For Each c In candidates
                    If c.SourceText = "髙" Then c.Approved = True
                Next
                check("承認分だけ置換: 髙だけ承認すると ㋿ と ｱ はそのまま残る",
                      ReplacementSaver.ApplyApproved("髙橋と㋿とｱ", candidates) = "高橋と㋿とｱ")
                Dim noCand As List(Of ReplacementCandidate) =
                    ReplacementSaver.BuildCandidates(checker.ScanText("費用は€です", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict))
                If noCand.Count = 1 Then noCand(0).Approved = True
                check("承認分だけ置換: 候補のない検出 (€) は承認しても置換しない",
                      noCand.Count = 1 AndAlso Not noCand(0).CanApply AndAlso
                      ReplacementSaver.ApplyApproved("費用は€です", noCand) = "費用は€です")
                Dim invisCand As List(Of ReplacementCandidate) =
                    ReplacementSaver.BuildCandidates(checker.ScanText("あ" & ChrW(&H200B) & "い", "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict))
                If invisCand.Count = 1 Then invisCand(0).Approved = True
                check("承認分だけ置換: 不可視文字は承認で削除される",
                      invisCand.Count = 1 AndAlso invisCand(0).CanApply AndAlso invisCand(0).CandidateText = "" AndAlso
                      ReplacementSaver.ApplyApproved("あ" & ChrW(&H200B) & "い", invisCand) = "あい")

                ' --- 別ファイルへ保存 (元ファイルは変わらない / 元ファイルへの保存は拒否) ---
                Dim srcPath As String = Path.Combine(workDir, "replace-src.txt")
                Dim dstPath As String = Path.Combine(workDir, "replace-dst.txt")
                Dim srcText As String = "髙橋と㋿です"
                File.WriteAllText(srcPath, srcText, New UTF8Encoding(True))
                Dim appliedCount As Integer = ReplacementSaver.SaveReplacedCopy(srcPath, dstPath, candidates)
                check("別ファイル保存: 承認した 髙->高 だけが保存先に反映される",
                      appliedCount = 1 AndAlso File.ReadAllText(dstPath, Encoding.UTF8) = "高橋と㋿です")
                check("別ファイル保存: 元ファイルは変更されていない",
                      File.ReadAllText(srcPath, Encoding.UTF8) = srcText)
                Dim samePathRejected As Boolean = False
                Try
                    ReplacementSaver.SaveReplacedCopy(srcPath, srcPath, candidates)
                Catch ex As InvalidOperationException
                    samePathRejected = True
                End Try
                check("別ファイル保存: 保存先が元ファイルと同じ場合は拒否される", samePathRejected)

                ' --- hub 361: 行番号と前後文の保持、該当行への移動 ---
                Dim ctxSrc As String = "対象の髙橋さんです"
                Dim ctxFindings = checker.ScanText(ctxSrc, "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                If ctxFindings.Count = 1 Then FindingContext.FillContext(ctxFindings(0), ctxSrc)
                check("hub361: 前後文に対象文字と前後の文が含まれる",
                      ctxFindings.Count = 1 AndAlso ctxFindings(0).ContextText.Contains("対象の") AndAlso
                      ctxFindings(0).ContextText.Contains("【髙】") AndAlso ctxFindings(0).ContextText.Contains("橋さん"))
                check("hub361: 該当行の全文と列番号 (4列目) が保持される",
                      ctxFindings.Count = 1 AndAlso ctxFindings(0).LineText = ctxSrc AndAlso ctxFindings(0).ColumnNumber = 4)
                Dim multiSrc As String = "1行目です" & vbLf & "次の髙です"
                Dim multiFindings = checker.ScanText(multiSrc, "test.txt", "1行目", SubmissionProfile.Cp932Strict, noDict)
                If multiFindings.Count = 1 Then FindingContext.FillContext(multiFindings(0), multiSrc)
                check("hub361: 複数行テキストでは行番号が2になる",
                      multiFindings.Count = 1 AndAlso multiFindings(0).LineNumber = 2 AndAlso multiFindings(0).LineText = "次の髙です")
                Dim ctxPath As String = Path.Combine(workDir, "context.txt")
                File.WriteAllText(ctxPath, "問題ありません" & Environment.NewLine & "対象の髙橋さんです" & Environment.NewLine & "問題ありません", New UTF8Encoding(True))
                Dim f11 = FileScanner.ScanFile(ctxPath, SubmissionProfile.Cp932Strict, noDict, checker)
                check("hub361: ファイル走査で LineNumber=2 と前後文が付く",
                      f11.Count = 1 AndAlso f11(0).LineNumber = 2 AndAlso f11(0).ContextText.Contains("【髙】") AndAlso
                      f11(0).LineText = "対象の髙橋さんです")
                Dim navLines As New List(Of String) From {"あいう", "かきくけこ", "さしす"}
                check("hub361: 該当行の開始位置が計算できる (2行目は改行の次)",
                      FindingContext.LineStartCharIndex(navLines, 2) = 3 + Environment.NewLine.Length AndAlso
                      FindingContext.LineStartCharIndex(navLines, 9) = -1)
                check("hub361: CSV書き出しに行番号と前後文の列が含まれる",
                      exported.Contains("行番号,前後文"))

                ' --- hub 375: 文字コード判定の確信度とデコードプレビュー ---
                Encoding.RegisterProvider(CodePagesEncodingProvider.Instance)
                Dim bomBytes As Byte() = Encoding.UTF8.GetPreamble().Concat(New UTF8Encoding(False).GetBytes("提出書類です")).ToArray()
                Dim detBom = EncodingDetection.DetectFromBytes(bomBytes, 5)
                check("hub375: UTF-8 BOMは確信度100でプレビューが読める",
                      detBom.EncodingName.Contains("UTF-8") AndAlso detBom.Confidence = 100 AndAlso
                      detBom.PreviewLines.Count = 1 AndAlso detBom.PreviewLines(0) = "提出書類です")
                Dim cp932Enc As Encoding = Encoding.GetEncoding(932)
                Dim cp932Bytes As Byte() = cp932Enc.GetBytes("提出書類を確認しました")
                Dim detCp = EncodingDetection.DetectFromBytes(cp932Bytes, 5)
                check("hub375: CP932のバイト列はCP932と判定され確信度80以上",
                      detCp.EncodingName.Contains("CP932") AndAlso detCp.Confidence >= 80 AndAlso Not detCp.IsLowConfidence AndAlso
                      detCp.PreviewLines.Count = 1 AndAlso detCp.PreviewLines(0) = "提出書類を確認しました")
                Dim asciiBytes As Byte() = New ASCIIEncoding().GetBytes("hello")
                Dim detAscii = EncodingDetection.DetectFromBytes(asciiBytes, 5)
                check("hub375: ASCIIだけの内容は低確信度になる",
                      detAscii.Confidence < 80 AndAlso detAscii.IsLowConfidence)
                Dim manualPreview = EncodingDetection.PreviewLinesFromBytes(cp932Bytes, "Shift_JIS (CP932)", 5)
                check("hub375: 手動選択した文字コードでプレビューを読み直せる",
                      manualPreview.Count = 1 AndAlso manualPreview(0) = "提出書類を確認しました")
                Dim cp932Path As String = Path.Combine(workDir, "cp932.txt")
                File.WriteAllBytes(cp932Path, cp932Enc.GetBytes("提出書類です" & Environment.NewLine & "次の行です"))
                Dim detFile = FileScanner.DetectFileEncoding(cp932Path)
                Dim reread = FileScanner.ReadTextLines(cp932Path)
                check("hub375: ファイル判定がCP932で、従来どおり読み戻せる",
                      detFile.EncodingName.Contains("CP932") AndAlso reread.Count = 2 AndAlso reread(0) = "提出書類です")
                Dim manualLines = FileScanner.ReadTextLinesWithEncoding(cp932Path, "Shift_JIS (CP932)")
                check("hub375: 手動選択で読み直しても同じ行が得られる",
                      manualLines.Count = 2 AndAlso manualLines(1) = "次の行です")

                ' --- 例外辞書ファイルの読み込み ---
                Dim dictPath As String = Path.Combine(workDir, "exceptions.txt")
                File.WriteAllText(dictPath, "# 例外辞書" & Environment.NewLine & "髙橋" & Environment.NewLine & "渡邊", New UTF8Encoding(True))
                Dim loaded As ExceptionDictionary = ExceptionDictionary.Load(dictPath)
                check("例外辞書ファイル: 2語読み込める", loaded.Count = 2)
            Catch ex As Exception
                lines.Add("FAIL: exception " & ex.ToString())
                failures += 1
            End Try
            lines.Add(If(failures = 0, "RESULT: ALL PASS", "RESULT: FAILURES=" & failures.ToString()))
            Directory.CreateDirectory(outputFolder)
            File.WriteAllLines(Path.Combine(outputFolder, "selftest-report.txt"), lines, Encoding.UTF8)
            Console.WriteLine(String.Join(Environment.NewLine, lines))
            Return If(failures = 0, 0, 1)
        End Function

        ' 最小構成の xlsx を組み立てる: A1=通常の文, B2=﨑さん (sharedStrings経由)
        Private Sub BuildMinimalXlsx(path As String)
            Using fs As New FileStream(path, FileMode.Create, FileAccess.Write)
                Using zip As New ZipArchive(fs, ZipArchiveMode.Create)
                    WriteEntry(zip, "[Content_Types].xml",
                        "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" &
                        "<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">" &
                        "<Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>" &
                        "<Default Extension=""xml"" ContentType=""application/xml""/>" &
                        "<Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>" &
                        "<Override PartName=""/xl/worksheets/sheet1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>" &
                        "<Override PartName=""/xl/sharedStrings.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml""/>" &
                        "</Types>")
                    WriteEntry(zip, "_rels/.rels",
                        "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" &
                        "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" &
                        "<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""xl/workbook.xml""/>" &
                        "</Relationships>")
                    WriteEntry(zip, "xl/workbook.xml",
                        "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" &
                        "<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">" &
                        "<sheets><sheet name=""点検シート"" sheetId=""1"" r:id=""rId1""/></sheets></workbook>")
                    WriteEntry(zip, "xl/_rels/workbook.xml.rels",
                        "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" &
                        "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">" &
                        "<Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet1.xml""/>" &
                        "<Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"" Target=""sharedStrings.xml""/>" &
                        "</Relationships>")
                    WriteEntry(zip, "xl/sharedStrings.xml",
                        "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" &
                        "<sst xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"" count=""2"" uniqueCount=""2"">" &
                        "<si><t>通常の文</t></si><si><t>﨑さん</t></si></sst>")
                    WriteEntry(zip, "xl/worksheets/sheet1.xml",
                        "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>" &
                        "<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""><sheetData>" &
                        "<row r=""1""><c r=""A1"" t=""s""><v>0</v></c></row>" &
                        "<row r=""2""><c r=""B2"" t=""s""><v>1</v></c></row>" &
                        "</sheetData></worksheet>")
                End Using
            End Using
        End Sub

        Private Sub WriteEntry(zip As ZipArchive, name As String, content As String)
            Dim entry As ZipArchiveEntry = zip.CreateEntry(name)
            Using stream As Stream = entry.Open()
                Dim bytes As Byte() = New UTF8Encoding(False).GetBytes(content)
                stream.Write(bytes, 0, bytes.Length)
            End Using
        End Sub
    End Module
End Namespace
