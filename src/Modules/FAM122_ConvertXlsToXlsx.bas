Attribute VB_Name = "FAM122_ConvertXlsToXlsx"
'2026-04-08 23:33

Option Explicit

Public Sub ConvertXlsToXlsx()
    
    ' 禁用弹窗与警告
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    
    Dim fso As Object
    Dim downloadFolder As String
    Dim saveFolder As String
    Dim file As Object
    Dim wb As Workbook
    Dim fileName As String
    Dim newFileName As String
    
    ' 创建文件系统对象
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' ====================== 路径配置 ======================
    ' 下载文件夹（自动获取系统下载目录）
    downloadFolder = Environ("USERPROFILE") & "\Downloads\"
    
    ' 保存目录（你指定的路径）
    saveFolder = "E:\OneDrive - MyFedEx\桌面\SaveAsXlsx\"
    ' ======================================================
    
    ' 检查保存目录是否存在，不存在则创建
    If Not fso.FolderExists(saveFolder) Then
        fso.CreateFolder saveFolder
    End If
    
    ' 遍历所有 xls 文件（8位数字名称）
    For Each file In fso.GetFolder(downloadFolder).Files
        fileName = file.name
        
        ' 只处理：8位数字 + .xls 的文件（如 20260401.xls）
        If fileName Like "########.xls" Then
            On Error Resume Next
            
            ' 打开 xls 文件
            Set wb = Workbooks.Open(file.path)
            
            ' 新文件名：20260401.xlsx
            newFileName = saveFolder & Left(fileName, 8) & ".xlsx"
            
            ' 另存为真正的 xlsx（格式 51）
            wb.SaveAs fileName:=newFileName, FileFormat:=51
            wb.Close SaveChanges:=False
            
            ' 删除原 xls 文件
            fso.DeleteFile file.path
            
            On Error GoTo 0
        End If
    Next file
    
    ' 恢复设置
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    
    MsgBox "转换完成！" & vbCrLf & _
           "原文件：已删除" & vbCrLf & _
           "新文件：" & saveFolder, vbInformation, "ConvertXlsToXlsx 提示"
End Sub

