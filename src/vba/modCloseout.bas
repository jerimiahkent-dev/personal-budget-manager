Attribute VB_Name = "modCloseout"
Sub Closeout()
Attribute Closeout.VB_Description = "The close out process ensures no allocation balance is negative before sweeping excess General Spending funds to Emergency."
Attribute Closeout.VB_ProcData.VB_Invoke_Func = "C\n14"
'
' CloseOut Macro
' The close out process ensures no allocation balance is negative before sweeping excess General Spending funds to Emergency.
'
' Keyboard Shortcut: Ctrl+Shift+C
'

    Dim tbl_sumAlloc As ListObject
    Dim tbl_alloc As ListObject
    Dim colName As Long
    Dim colTAmt As Long
    Dim genspendAmt As Currency
    Dim err As Boolean
    Dim gsFound As Boolean
    Dim validDate As Boolean
    Dim newRow As ListRow
    Dim rw As ListRow
    Dim message As String
    
    Dim closeDate As Date
    Dim dateInput As String
    
    Set tbl_sumAlloc = Worksheets("Summary").ListObjects("SummaryAllocation")
    Set tbl_alloc = Worksheets("Allocating").ListObjects("Allocating")
    
    colName = tbl_sumAlloc.ListColumns("Allocation Name").Index
    colTAmt = tbl_sumAlloc.ListColumns("Current Balance").Index
    
    err = False
    gsFound = False
    
    Application.Calculate
    
    For Each rw In tbl_sumAlloc.ListRows
        If rw.Range.Cells(1, colName).Value = "General Spending" Then
            genspendAmt = rw.Range.Cells(1, colTAmt).Value
            gsFound = True
        End If
        If rw.Range.Cells(1, colTAmt).Value < 0 Then
            err = True
        End If
    Next rw
    
    If err Then
        If tbl_sumAlloc.AutoFilter.FilterMode Then
            tbl_sumAlloc.AutoFilter.ShowAllData
        End If
        
        tbl_sumAlloc.Range.AutoFilter _
            Field:=colTAmt, _
            Criteria1:="<0"

        Worksheets("Summary").Activate
        
        MsgBox "Review negative allocation balances in the filtered Summary table before period closing.", vbExclamation
        Exit Sub
    ElseIf Not gsFound Then
        MsgBox "A General Spending total summary allocation row was not found.", vbCritical
        Exit Sub
    Else
        ' Valid period close
        If tbl_sumAlloc.AutoFilter.FilterMode Then
            tbl_sumAlloc.AutoFilter.ShowAllData
        End If
        
        validDate = False
        
        While Not validDate
            dateInput = InputBox( _
                "Enter the closing date for this funding period:", _
                "Period Closeout", _
                Format(Date, "mm/dd/yyyy"))
            
            If dateInput = "" Then
                Exit Sub
            ElseIf Not IsDate(dateInput) Then
                MsgBox "Invalid closeout date.", vbExclamation
            Else
                closeDate = CDate(dateInput)
                If closeDate < Range("CurrentPeriodDate").Value Then
                    MsgBox "Close date cannot precede the current period start date.", vbCritical
                Else
                    validDate = True
                End If
            End If
        Wend
        
        
        If genspendAmt > 0 Then
            Set newRow = tbl_alloc.ListRows.Add
            
            With newRow.Range
                .Cells(1, tbl_alloc.ListColumns("Date").Index).Value = closeDate
                .Cells(1, tbl_alloc.ListColumns("Description").Index).Value = "Remaining General Spending funds"
                .Cells(1, tbl_alloc.ListColumns("Amount").Index).Value = genspendAmt
                .Cells(1, tbl_alloc.ListColumns("From Allocation").Index).Value = "General Spending"
                .Cells(1, tbl_alloc.ListColumns("To Allocation").Index).Value = "Emergency"
            End With
            
            message = "Closeout complete. " & Format(genspendAmt, "$#,##0.00") & " transferred to Emergency."
        ElseIf genspendAmt = 0 Then
            message = "General Spending sweep required for a $0 balance."
        End If
        
        'Update CurrentPeriodDate
        Range("CurrentPeriodDate").Value = closeDate + 1
        
        MsgBox message, vbInformation
    End If
End Sub
