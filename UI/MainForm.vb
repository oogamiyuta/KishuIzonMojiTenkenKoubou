Option Strict On
Option Explicit On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.Windows.Forms
Imports KishuIzonMojiTenkenKoubou.Core

Namespace UI
    Public Class MainForm
        Inherits Form

        Private ReadOnly txtFile As New TextBox()
        Private ReadOnly cmbProfile As New ComboBox()
        Private ReadOnly txtDict As New TextBox()
        Private ReadOnly grid As New DataGridView()
        Private ReadOnly lblStatus As New Label()
        Private findings As New List(Of Finding)()

        ' --- hub 375: 文字コード判定の確信度・プレビュー・手動選択 ---
        Private ReadOnly lblEncoding As New Label()
        Private ReadOnly cmbEncoding As New ComboBox()
        Private ReadOnly txtEncodingPreview As New TextBox()
        ' --- hub 361: 該当行への移動先 (本文表示) ---
        Private ReadOnly txtDocument As New TextBox()
        Private lastLines As New List(Of String)()
        Private lastScannedPath As String = ""

        Public Sub New()
            Text = "提出先別・機種依存文字点検工房 (無料版)"
            Width = 1180
            Height = 780
            StartPosition = FormStartPosition.CenterScreen

            Dim lbl1 As New Label() With {.Text = "点検するファイル:", .Left = 12, .Top = 15, .Width = 110}
            txtFile.Left = 125 : txtFile.Top = 12 : txtFile.Width = 800
            Dim btnBrowse As New Button() With {.Text = "参照...", .Left = 935, .Top = 10, .Width = 80}
            AddHandler btnBrowse.Click, AddressOf OnBrowseFile
            Dim btnScan As New Button() With {.Text = "点検する", .Left = 1025, .Top = 10, .Width = 130, .Height = 26}
            AddHandler btnScan.Click, AddressOf OnScan

            Dim lblProfile As New Label() With {.Text = "提出先プロファイル:", .Left = 12, .Top = 48, .Width = 110}
            cmbProfile.Left = 125 : cmbProfile.Top = 45 : cmbProfile.Width = 180 : cmbProfile.DropDownStyle = ComboBoxStyle.DropDownList
            cmbProfile.Items.AddRange(New Object() {"CP932厳密", "JIS X 0208のみ", "電子申請向け"})
            cmbProfile.SelectedIndex = 0
            Dim lblDict As New Label() With {.Text = "例外辞書 (任意):", .Left = 320, .Top = 48, .Width = 100}
            txtDict.Left = 423 : txtDict.Top = 45 : txtDict.Width = 380
            Dim btnDict As New Button() With {.Text = "辞書を選ぶ...", .Left = 813, .Top = 43, .Width = 100}
            AddHandler btnDict.Click, AddressOf OnBrowseDict
            Dim hint As New Label() With {.Text = "例外辞書は1行1語のテキストです。人名など、語ごと検出から外します。", .Left = 923, .Top = 48, .Width = 240}

            ' hub 375: 文字コード判定 (ファイルを選ぶと点検前に確信度とプレビューを表示する)
            Dim lblEncTitle As New Label() With {.Text = "文字コード判定:", .Left = 12, .Top = 81, .Width = 110}
            lblEncoding.Left = 125 : lblEncoding.Top = 81 : lblEncoding.Width = 640
            lblEncoding.Text = "ファイルを選ぶと、点検前に文字コード判定の確信度とプレビューを表示します。"
            Dim lblEncManual As New Label() With {.Text = "手動選択:", .Left = 775, .Top = 81, .Width = 60}
            cmbEncoding.Left = 838 : cmbEncoding.Top = 78 : cmbEncoding.Width = 180 : cmbEncoding.DropDownStyle = ComboBoxStyle.DropDownList
            cmbEncoding.Items.Add("自動判定")
            For Each choice As String In EncodingDetection.ManualChoices
                cmbEncoding.Items.Add(choice)
            Next
            cmbEncoding.SelectedIndex = 0
            AddHandler cmbEncoding.SelectedIndexChanged, AddressOf OnEncodingChoiceChanged
            txtEncodingPreview.Left = 12 : txtEncodingPreview.Top = 104 : txtEncodingPreview.Width = 1140 : txtEncodingPreview.Height = 52
            txtEncodingPreview.Multiline = True : txtEncodingPreview.ReadOnly = True
            txtEncodingPreview.ScrollBars = ScrollBars.Vertical
            txtEncodingPreview.Anchor = AnchorStyles.Top Or AnchorStyles.Left Or AnchorStyles.Right

            Dim btnExport As New Button() With {.Text = "結果をCSVで書き出す", .Left = 12, .Top = 164, .Width = 170, .Height = 30}
            AddHandler btnExport.Click, AddressOf OnExport
            Dim btnSaveReplaced As New Button() With {.Text = "承認分だけ置換して別ファイルへ保存", .Left = 190, .Top = 164, .Width = 240, .Height = 30}
            AddHandler btnSaveReplaced.Click, AddressOf OnSaveReplacedCopy
            lblStatus.Left = 440 : lblStatus.Top = 170 : lblStatus.Width = 720
            lblStatus.Text = "点検は読み取り専用です。置換は「承認」欄で承認した分だけを、別ファイルへの保存時に適用します (元ファイルは上書きしません)。ファイル名も点検します。"

            grid.Left = 12 : grid.Top = 204 : grid.Width = 1140 : grid.Height = 350
            grid.Anchor = AnchorStyles.Top Or AnchorStyles.Bottom Or AnchorStyles.Left Or AnchorStyles.Right
            grid.ReadOnly = False
            grid.AllowUserToAddRows = False
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            Dim colApprove As New DataGridViewCheckBoxColumn() With {.Name = "Approve", .HeaderText = "承認", .Width = 45, .ReadOnly = False}
            grid.Columns.Add(colApprove)
            grid.Columns.Add("FileName", "ファイル名")
            grid.Columns.Add("Location", "場所 (セル位置・行番号)")
            grid.Columns.Add("LineNumber", "行番号")
            grid.Columns.Add("Position", "位置")
            grid.Columns.Add("Context", "前後文")
            grid.Columns.Add("Text", "対象文字")
            grid.Columns.Add("CodePoint", "コード")
            grid.Columns.Add("Category", "カテゴリ")
            grid.Columns.Add("Reason", "理由")
            grid.Columns.Add("Suggestion", "置換候補")
            For Each col As DataGridViewColumn In grid.Columns
                If col.Name <> "Approve" Then col.ReadOnly = True
            Next
            AddHandler grid.SelectionChanged, AddressOf OnGridSelectionChanged

            ' hub 361: 本文表示 (結果一覧で行を選ぶと該当行へ移動し、行を選択状態にする)
            Dim lblDoc As New Label() With {.Text = "本文 (結果を選ぶと該当行へ移動します):", .Left = 12, .Top = 562, .Width = 300}
            lblDoc.Anchor = AnchorStyles.Bottom Or AnchorStyles.Left
            txtDocument.Left = 12 : txtDocument.Top = 584 : txtDocument.Width = 1140 : txtDocument.Height = 140
            txtDocument.Multiline = True : txtDocument.ReadOnly = True
            txtDocument.ScrollBars = ScrollBars.Both : txtDocument.WordWrap = False
            txtDocument.Anchor = AnchorStyles.Bottom Or AnchorStyles.Left Or AnchorStyles.Right

            Controls.AddRange(New Control() {lbl1, txtFile, btnBrowse, btnScan, lblProfile, cmbProfile,
                                             lblDict, txtDict, btnDict, hint, lblEncTitle, lblEncoding, lblEncManual, cmbEncoding,
                                             txtEncodingPreview, btnExport, btnSaveReplaced, lblStatus, grid, lblDoc, txtDocument})
        End Sub

        Private Function SelectedProfile() As SubmissionProfile
            Select Case cmbProfile.SelectedIndex
                Case 1
                    Return SubmissionProfile.JisX0208Only
                Case 2
                    Return SubmissionProfile.EApplication
                Case Else
                    Return SubmissionProfile.Cp932Strict
            End Select
        End Function

        ' hub 375: 手動選択された文字コード名 (自動判定の場合は空文字)
        Private Function SelectedEncodingName() As String
            If cmbEncoding.SelectedIndex <= 0 Then Return ""
            Return cmbEncoding.SelectedItem.ToString()
        End Function

        Private Sub OnBrowseFile(sender As Object, e As EventArgs)
            Try
                Using dlg As New OpenFileDialog()
                    dlg.Filter = "点検できるファイル (*.xlsx;*.csv;*.tsv;*.txt;*.md;*.log)|*.xlsx;*.csv;*.tsv;*.txt;*.md;*.log|すべてのファイル (*.*)|*.*"
                    If dlg.ShowDialog(Me) = DialogResult.OK Then
                        txtFile.Text = dlg.FileName
                        ShowEncodingPreview()
                    End If
                End Using
            Catch ex As Exception
                AppLog.Write("ファイル選択でエラー: " & ex.Message)
                MessageBox.Show("ファイル選択でエラーが発生しました。" & Environment.NewLine & ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub

        Private Sub OnBrowseDict(sender As Object, e As EventArgs)
            Try
                Using dlg As New OpenFileDialog()
                    dlg.Filter = "テキストファイル (*.txt)|*.txt|すべてのファイル (*.*)|*.*"
                    If dlg.ShowDialog(Me) = DialogResult.OK Then txtDict.Text = dlg.FileName
                End Using
            Catch ex As Exception
                AppLog.Write("辞書選択でエラー: " & ex.Message)
                MessageBox.Show("辞書選択でエラーが発生しました。" & Environment.NewLine & ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub

        ' hub 375: 点検前に文字コード判定の確信度とデコードプレビューを表示する。
        ' 手動選択がある場合は、その文字コードで読み直したプレビューを表示する。
        Private Sub ShowEncodingPreview()
            Try
                Dim path As String = txtFile.Text.Trim()
                If path = "" OrElse Not File.Exists(path) Then Return
                If System.IO.Path.GetExtension(path).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) Then
                    lblEncoding.Text = "xlsxは文字コード判定の対象外です (Excelファイルとして読み取ります)。"
                    txtEncodingPreview.Text = ""
                    Return
                End If
                Dim detected As EncodingDetectionResult = FileScanner.DetectFileEncoding(path)
                Dim manual As String = SelectedEncodingName()
                If manual = "" Then
                    lblEncoding.Text = "判定: " & detected.EncodingName & " / 確信度 " & detected.Confidence.ToString() & "%" &
                                       If(detected.IsLowConfidence, " (低確信度です。右の手動選択で選び直せます)", "") &
                                       " / 根拠: " & detected.Reason
                    txtEncodingPreview.Text = detected.PreviewText
                Else
                    lblEncoding.Text = "手動選択: " & manual & " (自動判定は " & detected.EncodingName & " / 確信度 " & detected.Confidence.ToString() & "%)"
                    txtEncodingPreview.Text = String.Join(Environment.NewLine, FileScanner.GetEncodingPreview(path, manual))
                End If
            Catch ex As Exception
                AppLog.Write("文字コード判定の表示でエラー: " & ex.Message)
            End Try
        End Sub

        Private Sub OnEncodingChoiceChanged(sender As Object, e As EventArgs)
            ShowEncodingPreview()
        End Sub

        Private Sub OnScan(sender As Object, e As EventArgs)
            Try
                Dim path As String = txtFile.Text.Trim()
                If path = "" OrElse Not File.Exists(path) Then
                    MessageBox.Show("点検するファイルを選んでください。", "確認", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Return
                End If
                ShowEncodingPreview()
                Dim dict As ExceptionDictionary = ExceptionDictionary.Load(txtDict.Text.Trim())
                Dim checker As New CharChecker()
                findings = FileScanner.ScanFile(path, SelectedProfile(), dict, checker)
                lastScannedPath = path
                ' hub 361: 該当行へ移動するための本文を用意する (テキスト系のみ。手動選択があればその文字コードで読み直す)
                lastLines = New List(Of String)()
                txtDocument.Text = ""
                Dim ext As String = System.IO.Path.GetExtension(path).ToLowerInvariant()
                If ext <> ".xlsx" Then
                    Try
                        lastLines = FileScanner.ReadTextLinesWithEncoding(path, SelectedEncodingName())
                        txtDocument.Text = String.Join(Environment.NewLine, lastLines)
                    Catch ex2 As Exception
                        AppLog.Write("本文の読み取りでエラー: " & ex2.Message)
                    End Try
                End If
                grid.Rows.Clear()
                For Each f In findings
                    grid.Rows.Add(False, f.FileName, f.Location, If(f.LineNumber > 0, f.LineNumber.ToString(), ""), (f.Position + 1).ToString(), f.ContextText, f.Text, f.CodePoint, f.Category, f.Reason, f.Suggestion)
                Next
                lblStatus.Text = "プロファイル: " & ProfileInfo.DisplayName(SelectedProfile()) &
                                 " / 例外辞書: " & dict.Count.ToString() & "語 / 検出 " & findings.Count.ToString() &
                                 "件。ファイルは変更していません。置換する分だけ「承認」欄にチェックを入れてください。結果を選ぶと下の本文で該当行へ移動します。"
            Catch ex As Exception
                AppLog.Write("点検でエラー: " & ex.Message)
                MessageBox.Show("点検中にエラーが発生しました。" & Environment.NewLine & ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub

        ' hub 361: 一覧で選んだ検出箇所へ、本文表示を移動させる。
        Private Sub OnGridSelectionChanged(sender As Object, e As EventArgs)
            Try
                If grid.CurrentRow Is Nothing Then Return
                Dim idx As Integer = grid.CurrentRow.Index
                If idx < 0 OrElse idx >= findings.Count Then Return
                JumpToFinding(findings(idx))
            Catch ex As Exception
                AppLog.Write("該当行への移動でエラー: " & ex.Message)
            End Try
        End Sub

        Private Sub JumpToFinding(f As Finding)
            If f Is Nothing Then Return
            If lastLines.Count > 0 AndAlso f.LineNumber >= 1 AndAlso f.LineNumber <= lastLines.Count Then
                Dim start As Integer = FindingContext.LineStartCharIndex(lastLines, f.LineNumber)
                If start >= 0 Then
                    txtDocument.Focus()
                    txtDocument.Select(start, lastLines(f.LineNumber - 1).Length)
                    txtDocument.ScrollToCaret()
                    Return
                End If
            End If
            ' 行単位の本文がない場合 (xlsxのセルなど) は、該当行 (セル) の全文を表示して対象文字を選ぶ
            If f.LineText <> "" Then
                txtDocument.Text = f.LineText
                Dim pos As Integer = Math.Max(0, f.ColumnNumber - 1)
                If pos > txtDocument.Text.Length Then pos = 0
                Dim len As Integer = Math.Max(1, f.Text.Length)
                If pos + len > txtDocument.Text.Length Then len = Math.Max(0, txtDocument.Text.Length - pos)
                txtDocument.Focus()
                txtDocument.Select(pos, len)
                txtDocument.ScrollToCaret()
            End If
        End Sub

        ' 「承認」欄にチェックが入った検出文字の候補だけを適用し、別ファイルへ保存する (元ファイルは上書きしない)。
        ' 対応はテキスト系ファイル (txt / csv / tsv / md / log など) のみ。xlsx は対象外。
        Private Sub OnSaveReplacedCopy(sender As Object, e As EventArgs)
            Try
                If findings.Count = 0 Then
                    MessageBox.Show("保存する結果がありません。先に点検してください。", "確認", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Return
                End If
                Dim sourcePath As String = txtFile.Text.Trim()
                If sourcePath = "" OrElse Not File.Exists(sourcePath) Then
                    MessageBox.Show("点検したファイルが見つかりません。", "確認", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Return
                End If
                If Path.GetExtension(sourcePath).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) Then
                    MessageBox.Show("xlsx は置換コピー保存の対象外です (テキスト系ファイルのみ対応)。", "確認", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Return
                End If
                grid.EndEdit()
                Dim candidates As List(Of ReplacementCandidate) = ReplacementSaver.BuildCandidates(findings)
                Dim approvedKeys As New HashSet(Of String)()
                For i As Integer = 0 To findings.Count - 1
                    Dim v As Object = grid.Rows(i).Cells("Approve").Value
                    If v IsNot Nothing AndAlso Convert.ToBoolean(v) Then
                        approvedKeys.Add(findings(i).Text & "|" & findings(i).CodePoint)
                    End If
                Next
                For Each c In candidates
                    c.Approved = approvedKeys.Contains(c.SourceText & "|" & c.CodePoint)
                Next
                If Not candidates.Exists(Function(c) c.Approved AndAlso c.CanApply) Then
                    MessageBox.Show("承認された置換候補がありません。「承認」欄にチェックを入れてください (候補のない検出は置換できません)。", "確認", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Return
                End If
                Using dlg As New SaveFileDialog()
                    dlg.Filter = "すべてのファイル (*.*)|*.*"
                    dlg.FileName = Path.GetFileNameWithoutExtension(sourcePath) & "_置換済み" & Path.GetExtension(sourcePath)
                    If dlg.ShowDialog(Me) = DialogResult.OK Then
                        If Path.GetFullPath(dlg.FileName).Equals(Path.GetFullPath(sourcePath), StringComparison.OrdinalIgnoreCase) Then
                            MessageBox.Show("元ファイルは上書きできません。別のファイル名で保存してください。", "確認", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                            Return
                        End If
                        Dim applied As Integer = ReplacementSaver.SaveReplacedCopy(sourcePath, dlg.FileName, candidates)
                        lblStatus.Text = "承認分だけ置換したコピーを保存しました (適用候補 " & applied.ToString() & "件): " & dlg.FileName & " (元ファイルは変更していません)"
                    End If
                End Using
            Catch ex As Exception
                AppLog.Write("置換コピー保存でエラー: " & ex.Message)
                MessageBox.Show("置換コピーの保存でエラーが発生しました。" & Environment.NewLine & ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub

        Private Sub OnExport(sender As Object, e As EventArgs)
            Try
                If findings.Count = 0 Then
                    MessageBox.Show("書き出す結果がありません。先に点検してください。", "確認", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Return
                End If
                Using dlg As New SaveFileDialog()
                    dlg.Filter = "CSVファイル (*.csv)|*.csv"
                    dlg.FileName = "点検結果.csv"
                    If dlg.ShowDialog(Me) = DialogResult.OK Then
                        CsvExporter.Export(findings, dlg.FileName)
                        lblStatus.Text = "CSVを書き出しました: " & dlg.FileName
                    End If
                End Using
            Catch ex As Exception
                AppLog.Write("CSV書き出しでエラー: " & ex.Message)
                MessageBox.Show("CSV書き出しでエラーが発生しました。" & Environment.NewLine & ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub
    End Class
End Namespace
