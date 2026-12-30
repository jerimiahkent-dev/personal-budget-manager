Attribute VB_Name = "modAllocation"
Sub Allocate()
Attribute Allocate.VB_Description = "Allocate a new deposit according to entered details."
Attribute Allocate.VB_ProcData.VB_Invoke_Func = "A\n14"
'
' Allocate Macro
' Allocate a new deposit according to entered details.
'
' Keyboard Shortcut: Ctrl+Shift+A
'
    Dim depositUIDs As Variant
    Dim depositPIDs As Variant
    Dim prioritylist As Collection
    Dim curr_alloc As Object
    Dim dID As Variant
    Dim details As Variant
    Dim amount As Double
    Dim dtype As String
    Dim source As String
    Dim aname As String
    Dim ddate As Date
    Dim fdate As Date
    
    Dim allocName As Variant
    Dim entry As Variant
    Dim remaining As Double
    Dim fundAmount As Double

    Dim tbl_dep As ListObject
    Dim tbl_alloc As ListObject
    Dim newRow As ListRow
        
    Set tbl_dep = Worksheets("Deposits").ListObjects("Deposits")
    Set tbl_alloc = Worksheets("Allocating").ListObjects("Allocating")
    
    fdate = ThisWorkbook.Sheets("Configuration").Range("E2").Value

    depositUIDs = GetCurrentDepositIDs(tbl_dep, fdate, False)
    
    If IsEmpty(depositUIDs) Then
        MsgBox "There are no unprocessed deposits.", vbInformation
        Exit Sub
    End If
    
    depositPIDs = GetCurrentDepositIDs(tbl_dep, fdate, True)
    
    Set curr_alloc = GetRemainingAllocationAmounts(depositPIDs, prioritylist)
    
    For Each dID In depositUIDs
        details = GetDepositById(dID)
        amount = CDbl(details(0))
        dtype = CStr(details(1))
        source = CStr(details(2))
        aname = CStr(details(3))
        ddate = CDate(details(4))
        
        If dtype = "Paycheck" Then
            
            For Each allocName In prioritylist
                If amount <= 0 Then Exit For ' No funds to allocate
                
                entry = curr_alloc(allocName) ' (Funding, Name)
                
                ' Can this check fund this allocation
                If entry(0) = source Or entry(0) = "Both" Then
                    remaining = CDbl(entry(1))
                    
                    If remaining > 0 Then ' funds can be allocated
                        fundAmount = Application.WorksheetFunction.Min(amount, remaining)
                        
                        Set newRow = tbl_alloc.ListRows.Add
                        
                        With newRow.Range
                            .Cells(1, tbl_alloc.ListColumns("Date").Index).Value = ddate
                            .Cells(1, tbl_alloc.ListColumns("Deposit ID").Index).Value = dID
                            .Cells(1, tbl_alloc.ListColumns("Description").Index).Value = "Paycheck Allocation"
                            .Cells(1, tbl_alloc.ListColumns("Amount").Index).Value = fundAmount
                            .Cells(1, tbl_alloc.ListColumns("To Allocation").Index).Value = allocName
                        End With
                        
                        ' Update remaining amount
                        amount = amount - fundAmount
                        
                        ' Update allocation after funding
                        entry(1) = remaining - fundAmount
                        curr_alloc(allocName) = entry
                        
                    End If
                    
                End If
                
            Next allocName
            
            ' Sweep remaining amount into General Spending
            If amount > 0 Then
                Set newRow = tbl_alloc.ListRows.Add
                
                With newRow.Range
                    .Cells(1, tbl_alloc.ListColumns("Date").Index).Value = ddate
                    .Cells(1, tbl_alloc.ListColumns("Deposit ID").Index).Value = dID
                    .Cells(1, tbl_alloc.ListColumns("Description").Index).Value = "Paycheck Allocation"
                    .Cells(1, tbl_alloc.ListColumns("Amount").Index).Value = amount
                    .Cells(1, tbl_alloc.ListColumns("To Allocation").Index).Value = "General Spending"
                End With
            End If
        Else
            ' Add one row to allocating
            Set newRow = tbl_alloc.ListRows.Add
            
            With newRow.Range
                .Cells(1, tbl_alloc.ListColumns("Date").Index).Value = ddate
                .Cells(1, tbl_alloc.ListColumns("Deposit ID").Index).Value = dID
                .Cells(1, tbl_alloc.ListColumns("Description").Index).Value = dtype
                .Cells(1, tbl_alloc.ListColumns("Amount").Index).Value = amount
                .Cells(1, tbl_alloc.ListColumns("To Allocation").Index).Value = aname
            End With
        End If
        
        ' Mark the deposit processed
        SetDepositProcessed dID
    Next dID
    
End Sub

Public Function GetCurrentDepositIDs(tbl As ListObject, fundingDate As Date, processed As Boolean) As Variant
'
' Find the current set of applicable deposit IDs
    Dim arr_IDs() As String
    Dim idCount As Long
    Dim visibleRows As Range
    Dim area As Range
    Dim rw As Range
    
    Dim pCrit As String
    
    Dim colID As Long
    Dim colType As Long
    Dim colDate As Long
    Dim colProcessed As Long

    colID = tbl.ListColumns("Deposit ID").Index
    colType = tbl.ListColumns("Deposit Type").Index
    colDate = tbl.ListColumns("Date").Index
    colProcessed = tbl.ListColumns("Processed").Index
    
    If processed Then
        pCrit = "Yes"
    Else
        pCrit = "="
    End If

    ' Filter to only the records we care about
    With tbl.Range
        If processed Then
            .AutoFilter Field:=colType, Criteria1:="Paycheck"
        Else
            .AutoFilter Field:=colType
        End If
        .AutoFilter Field:=colDate, Criteria1:=">=" & CLng(fundingDate)
        .AutoFilter Field:=colProcessed, Criteria1:=pCrit
    End With

    ' Get only visible table-body rows
    On Error Resume Next
    Set visibleRows = tbl.DataBodyRange.SpecialCells(xlCellTypeVisible)
    On Error GoTo 0

    If Not visibleRows Is Nothing Then
        For Each area In visibleRows.Areas
            For Each rw In area.Rows
                idCount = idCount + 1
                ReDim Preserve arr_IDs(1 To idCount)
                arr_IDs(idCount) = rw.Cells(1, colID).Value
            Next rw
        Next area
    End If

    ' Restore table
    If tbl.AutoFilter.FilterMode Then
        tbl.AutoFilter.ShowAllData
    End If

    If idCount = 0 Then
        GetCurrentDepositIDs = Empty
    Else
        GetCurrentDepositIDs = arr_IDs
    End If
    
End Function
Public Function GetRemainingAllocationAmounts(depositIDs As Variant, ByRef prioritylist As Collection) As Object
'
' Get the remaining amount of allocation
    Dim arrIDs() As Variant
    Dim i As Long

    Dim tbl_aAmounts As ListObject
    Dim a_Name As Long
    Dim a_Amt As Long
    Dim a_Funding As Long
    Dim status As Long
    
    Dim tbl_alloc As ListObject
    Dim depID As Long
    Dim alloc_amt As Long
    Dim alloc_Name As Long
    
    Dim entry As Variant
    Dim key As String
    Dim visibleRows As Range
    Dim area As Range
    Dim rw As Range
    Dim alloc_Fund As Object
    
    Set prioritylist = New Collection
    
    ' Set the initial values in the alloc_Fund
    Set alloc_Fund = CreateObject("Scripting.Dictionary")
    
    Set tbl_aAmounts = Worksheets("Allocations").ListObjects("Allocations")
    
    status = tbl_aAmounts.ListColumns("Status").Index
    a_Name = tbl_aAmounts.ListColumns("Allocation Name").Index
    a_Amt = tbl_aAmounts.ListColumns("Allocation Amount").Index
    a_Funding = tbl_aAmounts.ListColumns("Funding Deposit").Index
    
    ' Filter to only the records we care about
    With tbl_aAmounts.Range
        .AutoFilter Field:=status, Criteria1:="Active", Operator:=xlFilterValues
        .AutoFilter Field:=a_Amt, Criteria1:="<>"
    End With
    
    ' Sort the records by priority
    With tbl_aAmounts.Sort
        .SortFields.Clear
        .SortFields.Add _
            key:=tbl_aAmounts.ListColumns("Priority").DataBodyRange, _
            SortOn:=xlSortOnValues, _
            Order:=xlAscending
        .Header = xlYes
        .Apply
    End With
    
    On Error Resume Next
    Set visibleRows = tbl_aAmounts.DataBodyRange.SpecialCells(xlCellTypeVisible)
    On Error GoTo 0
    
    If Not visibleRows Is Nothing Then
        For Each area In visibleRows.Areas
            For Each rw In area.Rows
                ' Add to priority
                prioritylist.Add rw.Cells(1, a_Name).Value
                ' Add funding amount
                alloc_Fund.Add rw.Cells(1, a_Name).Value, Array(rw.Cells(1, a_Funding).Value, rw.Cells(1, a_Amt).Value)
            Next rw
        Next area
    End If

    ' Restore table
    If tbl_aAmounts.AutoFilter.FilterMode Then
        tbl_aAmounts.AutoFilter.ShowAllData
    End If
    
    Set visibleRows = Nothing
        
    ' Update using currently funded allocating
    If Not IsEmpty(depositIDs) Then
        Set tbl_alloc = Worksheets("Allocating").ListObjects("Allocating")
        
        depID = tbl_alloc.ListColumns("Deposit ID").Index
        alloc_amt = tbl_alloc.ListColumns("Amount").Index
        alloc_Name = tbl_alloc.ListColumns("To Allocation").Index
        
        ' Filter to only the records we care about
        With tbl_alloc.Range
            If UBound(depositIDs) = LBound(depositIDs) Then
                .AutoFilter Field:=depID, Criteria1:=depositIDs(LBound(depositIDs))
            Else
                ReDim arrIDs(0 To UBound(depositIDs) - LBound(depositIDs))
    
                For i = LBound(depositIDs) To UBound(depositIDs)
                    arrIDs(i - LBound(depositIDs)) = depositIDs(i)
                Next i
    
                .AutoFilter Field:=depID, Criteria1:=arrIDs, Operator:=xlFilterValues
            End If
        End With
        
        ' Get only visible table-body rows
        On Error Resume Next
        Set visibleRows = tbl_alloc.DataBodyRange.SpecialCells(xlCellTypeVisible)
        On Error GoTo 0
        
        If Not visibleRows Is Nothing Then
            For Each area In visibleRows.Areas
                For Each rw In area.Rows
                    key = CStr(rw.Cells(1, alloc_Name).Value)
                    If alloc_Fund.Exists(key) Then
                        entry = alloc_Fund(key)
                        entry(1) = CDbl(entry(1)) - CDbl(rw.Cells(1, alloc_amt).Value)
                        alloc_Fund(key) = entry
                    End If
                Next rw
            Next area
        End If
        
        ' Restore table
        If tbl_alloc.AutoFilter.FilterMode Then
            tbl_alloc.AutoFilter.ShowAllData
        End If
    End If
    
    Set GetRemainingAllocationAmounts = alloc_Fund
    
End Function
Function GetDepositById(ByVal depID As String) As Variant
    Dim tbl_dep As ListObject
    Dim dep_ID As Long
    Dim dep_Date As Long
    Dim dep_Type As Long
    Dim dep_Source As Long
    Dim dep_Amt As Long
    Dim alloc_Name As Long
    Dim visibleRows As Range
    Dim rw As Range
    Dim amount As Double
        
    Set tbl_dep = Worksheets("Deposits").ListObjects("Deposits")
    
    dep_ID = tbl_dep.ListColumns("Deposit ID").Index
    dep_Date = tbl_dep.ListColumns("Date").Index
    dep_Type = tbl_dep.ListColumns("Deposit Type").Index
    dep_Source = tbl_dep.ListColumns("Source").Index
    dep_Amt = tbl_dep.ListColumns("Amount").Index
    alloc_Name = tbl_dep.ListColumns("Allocation").Index
    
    ' Filter to only the records we care about
    With tbl_dep.Range
        .AutoFilter Field:=dep_ID, Criteria1:=depID, Operator:=xlFilterValues
    End With
    
    ' Get only visible table-body rows
    On Error Resume Next
    Set visibleRows = tbl_dep.DataBodyRange.SpecialCells(xlCellTypeVisible)
    On Error GoTo 0
    
    If Not visibleRows Is Nothing Then
        Set rw = visibleRows.Areas(1).Rows(1)

        GetDepositById = Array( _
            rw.Cells(1, dep_Amt).Value, _
            rw.Cells(1, dep_Type).Value, _
            rw.Cells(1, dep_Source).Value, _
            rw.Cells(1, alloc_Name).Value, _
            rw.Cells(1, dep_Date).Value _
        )
    Else
        GetDepositById = Empty
    End If
    
    ' Restore table
    If tbl_dep.AutoFilter.FilterMode Then
        tbl_dep.AutoFilter.ShowAllData
    End If
End Function
Sub SetDepositProcessed(ByVal depID As String)
    Dim tbl_dep As ListObject
    Dim dep_ID As Long
    Dim processed As Long
    Dim visibleRows As Range
    Dim rw As Range
    
    Set tbl_dep = Worksheets("Deposits").ListObjects("Deposits")
    
    dep_ID = tbl_dep.ListColumns("Deposit ID").Index
    processed = tbl_dep.ListColumns("Processed").Index
    
    With tbl_dep.Range
        .AutoFilter Field:=dep_ID, Criteria1:=depID
    End With
        
    ' Get only visible table-body rows - depID is unique, 1 row
    On Error Resume Next
    Set visibleRows = tbl_dep.DataBodyRange.SpecialCells(xlCellTypeVisible)
    On Error GoTo 0
    
    If Not visibleRows Is Nothing Then
        Set rw = visibleRows.Areas(1).Rows(1)
        
        rw.Cells(1, processed).Value = "Yes"
    End If
    
    If tbl_dep.AutoFilter.FilterMode Then
        tbl_dep.AutoFilter.ShowAllData
    End If
End Sub
