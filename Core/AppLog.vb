Option Strict On
Option Explicit On
Imports System
Imports System.IO
Imports System.Text

Namespace Core
    ' ログ出力 (失敗しても本処理は止めない)
    Public Module AppLog
        Public Sub Write(message As String)
            Try
                Dim logPath As String = System.IO.Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "KishuIzonMojiTenkenKoubou.log")
                File.AppendAllText(logPath, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") & " " & message & Environment.NewLine, Encoding.UTF8)
            Catch
                ' ログの失敗は無視する
            End Try
        End Sub
    End Module
End Namespace
