Attribute VB_Name = "FAM122_DownloadReportBatch"
'2026-04-08 23:33

Option Explicit

Private Sub Famis122DownloadReportBatch()
    Dim startDate As Date
    Dim endDate As Date
    Dim d As Date
    Dim savePath As String
    Dim fso As Object
    
    ' 创建文件管理对象
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' 保存路径
    savePath = "E:\OneDrive - MyFedEx\桌面\SaveAsXlsx\"
    If Not fso.FolderExists(savePath) Then fso.CreateFolder savePath
    
    ' 默认日期
    endDate = Date
    startDate = DateAdd("m", -1, endDate)
    startDate = DateAdd("d", 1, startDate)
    
    ' 日期选择
    startDate = Application.InputBox("请选择开始日期", "选择日期", Format(startDate, "yyyy-mm-dd"), Type:=2)
    If startDate = 0 Then Exit Sub
    
    endDate = Application.InputBox("请选择结束日期", "选择日期", Format(endDate, "yyyy-mm-dd"), Type:=2)
    If endDate = 0 Then Exit Sub

    If endDate < startDate Then
        MsgBox "结束日期不能早于开始日期！", vbExclamation, "Famis122DownloadReportBatch 提示"
        Exit Sub
    End If
    
    ' 批量下载
    Application.ScreenUpdating = False
    For d = CDate(startDate) To CDate(endDate)
        Call Famis122DownloadReportAsXLSX(Format(d, "mm/dd/yy"))
        Application.Wait Now + TimeSerial(0, 0, 1)
    Next
    Application.ScreenUpdating = True
    
    ' ==============================================
    ' 【优化】全部导出完成后，统一删除所有临时 .xls
    ' ==============================================
    Dim file As Object
    For Each file In fso.GetFolder(savePath).Files
        If LCase(file.name) Like "tmp_*.xls" Then
            fso.DeleteFile file.path
        End If
    Next
    
    MsgBox "全部导出完成！临时文件已清理" & vbCrLf & "路径：" & savePath, vbInformation, "Famis122DownloadReportBatch 提示"
    
    Set fso = Nothing
End Sub

Private Sub Famis122DownloadReportAsXLSX(DayDateBeg As String)
    Dim url As String
    Dim http As Object
    Dim arrBytes() As Byte
    Dim savePath As String
    Dim tmpXls As String
    Dim saveXlsx As String
    Dim fileNum As Integer
    Dim fileName As String
    Dim xlApp As Object, wb As Object
    Dim fso As Object
    Dim dt As Date
    Dim arr() As String
    
    ' 强制解析 mm/dd/yy → 正确日期
    arr = Split(DayDateBeg, "/")
    dt = DateSerial(2000 + CInt(arr(2)), CInt(arr(0)), CInt(arr(1)))
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    
    savePath = "E:\OneDrive - MyFedEx\桌面\SaveAsXlsx\"
    
    url = "https://fwr.gpe.fedex.com/fwr/reports/FamisFixed/DailyStaffRecap.cfm" & _
          "?FromMenu=1&FromMenuNbr=353&ManualLocation=&level=location&locnbr=3206000010400" & _
          "&MgrNbr=00&period=daily&DayDateBeg=" & Replace(DayDateBeg, "/", "%2F") & _
          "&parm_122=&RptContent=EXCEL"
    
    http.Open "GET", url, False
    http.setRequestHeader "User-Agent", "Mozilla/5.0"
    http.setRequestHeader "Cookie", "eShipmentGUI.locationCode=; fdx_cbid=202589252217752031100532617748271; CFID=3214591; CFTOKEN=61726647"
    http.send
    
    If http.Status <> 200 Then
        MsgBox DayDateBeg & " 下载失败：" & http.Status, vbCritical, "Famis122DownloadReportAsXLSX 提示"
        Exit Sub
    End If
    
    ' 正确文件名
    fileName = Format(dt, "yyyyMMdd")
    tmpXls = savePath & "tmp_" & fileName & ".xls"
    saveXlsx = savePath & fileName & ".xlsx"
    
    ' 下载临时 xls
    arrBytes = http.responseBody
    fileNum = FreeFile
    Open tmpXls For Binary As #fileNum
    Put #fileNum, , arrBytes
    Close #fileNum
    
    ' 转 xlsx
    Set xlApp = CreateObject("Excel.Application")
    xlApp.Visible = False
    xlApp.DisplayAlerts = False
    
    Set wb = xlApp.Workbooks.Open(tmpXls)
    wb.SaveAs fileName:=saveXlsx, FileFormat:=51
    wb.Close
    xlApp.Quit
    
    ' ========= 【注释掉】这里不再立即删除 =========
    ' If Dir(tmpXls) <> "" Then Kill tmpXls
    
    Set http = Nothing
    Set xlApp = Nothing
    Set wb = Nothing
    Set fso = Nothing
End Sub

