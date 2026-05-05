Attribute VB_Name = "SaveDmarcAttachmentsFromSelection"
Option Explicit

Public Sub SaveDmarcAttachmentsFromSelection()
    Dim objMsg As Object
    Dim objAtt As Attachment
    Dim objSelection As Outlook.Selection
    Dim shellApp As Object
    Dim folder As Object
    Dim saveFolder As String
    Dim fileName As String
    Dim savePath As String
    Dim n As Long

    Set shellApp = CreateObject("Shell.Application")
    Set folder = shellApp.BrowseForFolder(0, "Select a folder for DMARC report attachments", 0)

    If folder Is Nothing Then Exit Sub

    saveFolder = folder.Self.Path & "\"
    Set objSelection = Application.ActiveExplorer.Selection

    For Each objMsg In objSelection
        If objMsg.Attachments.Count > 0 Then
            For Each objAtt In objMsg.Attachments
                fileName = objAtt.FileName

                If IsDmarcReportAttachment(fileName) Then
                    fileName = SafeFileName(fileName)
                    savePath = saveFolder & fileName
                    n = 1

                    Do While Len(Dir(savePath)) > 0
                        savePath = saveFolder & CStr(n) & "_" & fileName
                        n = n + 1
                    Loop

                    objAtt.SaveAsFile savePath
                End If
            Next objAtt
        End If
    Next

    MsgBox "DMARC attachments saved to " & saveFolder, vbInformation
End Sub

Private Function IsDmarcReportAttachment(ByVal fileName As String) As Boolean
    Dim lowerName As String
    lowerName = LCase$(fileName)

    IsDmarcReportAttachment = _
        Right$(lowerName, 4) = ".xml" Or _
        Right$(lowerName, 3) = ".gz" Or _
        Right$(lowerName, 7) = ".xml.gz" Or _
        Right$(lowerName, 4) = ".zip"
End Function

Private Function SafeFileName(ByVal fileName As String) As String
    Dim badChars As Variant
    Dim c As Variant

    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    SafeFileName = Trim$(fileName)

    For Each c In badChars
        SafeFileName = Replace(SafeFileName, CStr(c), "_")
    Next

    If Len(SafeFileName) = 0 Then
        SafeFileName = "attachment"
    End If
End Function
