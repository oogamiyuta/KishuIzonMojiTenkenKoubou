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

        Public Sub New()
            Text = "提出先別・機種依存文字点検工房 (無料版)"
            Width = 1180
            Height = 680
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

            Dim btnExport As New Button() With {.Text = "結果をCSVで書き出す", .Left = 12, .Top = 78, .Width = 170, .Height = 30}
            AddHandler btnExport.Click, AddressOf OnExport
            lblStatus.Left = 195 : lblStatus.Top = 84 : lblStatus.Width = 960
            lblStatus.Text = "読み取り専用です。置換候補は提示のみで、ファイルは一切書き換えません。ファイル名も点検します。"

            grid.Left = 12 : grid.Top = 118 : grid.Width = 1140 : grid.Height = 510
            grid.Anchor = AnchorStyles.Top Or AnchorStyles.Bottom Or AnchorStyles.Left Or AnchorStyles.Right
            grid.ReadOnly = True
            grid.AllowUserToAddRows = False
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            grid.Columns.Add("FileName", "ファイル名")
            grid.Columns.Add("Location", "場所 (セル位置・行番号)")
            grid.Columns.Add("Position", "位置")
            grid.Columns.Add("Text", "対象文字")
            grid.Columns.Add("CodePoint", "コード")
            grid.Columns.Add("Category", "カテゴリ")
            grid.Columns.Add("Reason", "理由")
            grid.Columns.Add("Suggestion", "置換候補 (提示のみ)")

            Controls.AddRange(New Control() {lbl1, txtFile, btnBrowse, btnScan, lblProfile, cmbProfile,
                                             lblDict, txtDict, btnDict, hint, btnExport, lblStatus, grid})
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

        Private Sub OnBrowseFile(sender As Object, e As EventArgs)
            Try
                Using dlg As New OpenFileDialog()
                    dlg.Filter = "点検できるファイル (*.xlsx;*.csv;*.tsv;*.txt;*.md;*.log)|*.xlsx;*.csv;*.tsv;*.txt;*.md;*.log|すべてのファイル (*.*)|*.*"
                    If dlg.ShowDialog(Me) = DialogResult.OK Then txtFile.Text = dlg.FileName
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

        Private Sub OnScan(sender As Object, e As EventArgs)
            Try
                Dim path As String = txtFile.Text.Trim()
                If path = "" OrElse Not File.Exists(path) Then
                    MessageBox.Show("点検するファイルを選んでください。", "確認", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    Return
                End If
                Dim dict As ExceptionDictionary = ExceptionDictionary.Load(txtDict.Text.Trim())
                Dim checker As New CharChecker()
                findings = FileScanner.ScanFile(path, SelectedProfile(), dict, checker)
                grid.Rows.Clear()
                For Each f In findings
                    grid.Rows.Add(f.FileName, f.Location, (f.Position + 1).ToString(), f.Text, f.CodePoint, f.Category, f.Reason, f.Suggestion)
                Next
                lblStatus.Text = "プロファイル: " & ProfileInfo.DisplayName(SelectedProfile()) &
                                 " / 例外辞書: " & dict.Count.ToString() & "語 / 検出 " & findings.Count.ToString() &
                                 "件。ファイルは変更していません (読み取り専用)。"
            Catch ex As Exception
                AppLog.Write("点検でエラー: " & ex.Message)
                MessageBox.Show("点検中にエラーが発生しました。" & Environment.NewLine & ex.Message, "エラー", MessageBoxButtons.OK, MessageBoxIcon.Error)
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
