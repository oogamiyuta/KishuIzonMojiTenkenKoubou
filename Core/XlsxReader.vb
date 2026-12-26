Option Strict On
Option Explicit On
Imports System
Imports System.Collections.Generic
Imports System.IO
Imports System.IO.Compression
Imports System.Linq
Imports System.Xml.Linq

Namespace Core
    Public Class XlsxCell
        Public Property Sheet As String = ""
        Public Property Ref As String = ""
        Public Property Text As String = ""
    End Class

    ' xlsx の簡易読み取り (外部NuGetなし)。
    ' System.IO.Compression で ZIP を開き、sharedStrings.xml と各シートXMLを読む。
    ' セル位置は <c> 要素の r 属性から取る。読み取り専用 (書き戻しはしない)。
    Public Module XlsxReader
        Private ReadOnly Ns As XNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        Private ReadOnly RelNs As XNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        Private ReadOnly PkgRelNs As XNamespace = "http://schemas.openxmlformats.org/package/2006/relationships"

        Public Function ReadCells(path As String) As List(Of XlsxCell)
            Dim cells As New List(Of XlsxCell)()
            Try
                Using archive As ZipArchive = ZipFile.OpenRead(path)
                    Dim sharedStrings As List(Of String) = ReadSharedStrings(archive)
                    Dim sheets As List(Of KeyValuePair(Of String, String)) = ReadSheetMap(archive)
                    If sheets.Count = 0 Then
                        ' workbook.xml が読めない場合は worksheets フォルダの実物を使う
                        For Each entry In archive.Entries
                            If entry.FullName.StartsWith("xl/worksheets/", StringComparison.OrdinalIgnoreCase) AndAlso
                               entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) Then
                                sheets.Add(New KeyValuePair(Of String, String)(System.IO.Path.GetFileNameWithoutExtension(entry.FullName), entry.FullName))
                            End If
                        Next
                    End If
                    For Each sheet In sheets
                        ReadSheet(archive, sheet.Value, sheet.Key, sharedStrings, cells)
                    Next
                End Using
            Catch ex As Exception
                AppLog.Write("xlsx読み取りでエラー: " & path & " / " & ex.Message)
                Throw
            End Try
            Return cells
        End Function

        Private Function LoadXml(archive As ZipArchive, entryName As String) As XDocument
            Dim entry As ZipArchiveEntry = archive.GetEntry(entryName)
            If entry Is Nothing Then Return Nothing
            Using stream As Stream = entry.Open()
                Return XDocument.Load(stream)
            End Using
        End Function

        Private Function ReadSharedStrings(archive As ZipArchive) As List(Of String)
            Dim list As New List(Of String)()
            Try
                Dim doc As XDocument = LoadXml(archive, "xl/sharedStrings.xml")
                If doc Is Nothing OrElse doc.Root Is Nothing Then Return list
                For Each si In doc.Root.Elements(Ns + "si")
                    list.Add(String.Concat(si.Descendants(Ns + "t").Select(Function(e) e.Value)))
                Next
            Catch ex As Exception
                AppLog.Write("sharedStrings読み取りでエラー: " & ex.Message)
            End Try
            Return list
        End Function

        Private Function ReadSheetMap(archive As ZipArchive) As List(Of KeyValuePair(Of String, String))
            Dim map As New List(Of KeyValuePair(Of String, String))()
            Try
                Dim wb As XDocument = LoadXml(archive, "xl/workbook.xml")
                Dim rels As XDocument = LoadXml(archive, "xl/_rels/workbook.xml.rels")
                If wb Is Nothing OrElse wb.Root Is Nothing OrElse rels Is Nothing OrElse rels.Root Is Nothing Then Return map
                Dim relMap As New Dictionary(Of String, String)()
                For Each rel In rels.Root.Elements(PkgRelNs + "Relationship")
                    Dim idAttr As XAttribute = rel.Attribute("Id")
                    Dim targetAttr As XAttribute = rel.Attribute("Target")
                    If idAttr IsNot Nothing AndAlso targetAttr IsNot Nothing Then relMap(idAttr.Value) = targetAttr.Value
                Next
                Dim sheetsEl As XElement = wb.Root.Element(Ns + "sheets")
                If sheetsEl Is Nothing Then Return map
                For Each sheetEl In sheetsEl.Elements(Ns + "sheet")
                    Dim nameAttr As XAttribute = sheetEl.Attribute("name")
                    Dim idAttr As XAttribute = sheetEl.Attribute(RelNs + "id")
                    If nameAttr Is Nothing OrElse idAttr Is Nothing Then Continue For
                    If Not relMap.ContainsKey(idAttr.Value) Then Continue For
                    Dim target As String = relMap(idAttr.Value)
                    Dim entryName As String
                    If target.StartsWith("/", StringComparison.Ordinal) Then
                        entryName = target.TrimStart("/"c)
                    ElseIf target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase) Then
                        entryName = target
                    Else
                        entryName = "xl/" & target
                    End If
                    map.Add(New KeyValuePair(Of String, String)(nameAttr.Value, entryName))
                Next
            Catch ex As Exception
                AppLog.Write("workbook読み取りでエラー: " & ex.Message)
            End Try
            Return map
        End Function

        Private Sub ReadSheet(archive As ZipArchive, entryName As String, sheetName As String,
                              sharedStrings As List(Of String), cells As List(Of XlsxCell))
            Try
                Dim doc As XDocument = LoadXml(archive, entryName)
                If doc Is Nothing OrElse doc.Root Is Nothing Then Return
                For Each c In doc.Root.Descendants(Ns + "c")
                    Dim rAttr As XAttribute = c.Attribute("r")
                    Dim ref As String = If(rAttr Is Nothing, "", rAttr.Value)
                    Dim tAttr As XAttribute = c.Attribute("t")
                    Dim cellType As String = If(tAttr Is Nothing, "", tAttr.Value)
                    Dim text As String = ""
                    If cellType = "s" Then
                        Dim vEl As XElement = c.Element(Ns + "v")
                        Dim idx As Integer
                        If vEl IsNot Nothing AndAlso Integer.TryParse(vEl.Value, idx) AndAlso idx >= 0 AndAlso idx < sharedStrings.Count Then
                            text = sharedStrings(idx)
                        End If
                    ElseIf cellType = "inlineStr" Then
                        Dim isEl As XElement = c.Element(Ns + "is")
                        If isEl IsNot Nothing Then text = String.Concat(isEl.Descendants(Ns + "t").Select(Function(e) e.Value))
                    Else
                        Dim vEl As XElement = c.Element(Ns + "v")
                        If vEl IsNot Nothing Then text = vEl.Value
                    End If
                    If text <> "" Then
                        cells.Add(New XlsxCell With {.Sheet = sheetName, .Ref = ref, .Text = text})
                    End If
                Next
            Catch ex As Exception
                AppLog.Write("シート読み取りでエラー: " & entryName & " / " & ex.Message)
            End Try
        End Sub
    End Module
End Namespace
