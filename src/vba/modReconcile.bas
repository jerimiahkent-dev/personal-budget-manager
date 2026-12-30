Attribute VB_Name = "modReconcile"
Sub Reconcile()
Attribute Reconcile.VB_ProcData.VB_Invoke_Func = "R\n14"
'
' recon Macro
'
' Keyboard Shortcut: Ctrl+Shift+R
'
    Dim tblRecon As ListObject
    Dim acct As Long
    Dim recon As Long
    Dim rData As Variant
    Dim tblTran As ListObject
    Dim rTotal As Currency
    Dim accounts As Object
    Dim account As Variant
    
    Dim i As Integer
    Dim fAmt As Currency
    Dim fAcct As Variant
    Dim tAmt As Currency
    Dim tAcct As Variant
    Dim TranAmt As Currency
    
    Dim tCnt As Integer
    
    Dim newRow As ListRow
    
        
    Set tblRecon = Worksheets("Summary").ListObjects("Reconcile")
    Set tblTran = Worksheets("Transfers").ListObjects("Transfers")
    
    ' Check for incomplete transfers
    If Not tblTran.DataBodyRange Is Nothing Then
        If Application.WorksheetFunction.CountIfs( _
            tblTran.ListColumns("Description").DataBodyRange, "Reconcile Transfer", _
            tblTran.ListColumns("Completed").DataBodyRange, "No") > 0 Then
    
            MsgBox "There are incomplete transfers. Please review outstanding transfers.", vbExclamation
            Exit Sub
    
        End If
    End If
    
    Set accounts = CreateObject("Scripting.dictionary")
    
    Application.Calculate
    
    rTotal = tblRecon.TotalsRowRange.Cells(1, tblRecon.ListColumns("Reconcile").Index).Value
    acct = tblRecon.ListColumns("Account").Index
    recon = tblRecon.ListColumns("Reconcile").Index
        
    rData = tblRecon.DataBodyRange.Value
        
    If rTotal = 0 Then
        ' Load the dictionary
        For i = 1 To UBound(rData, 1)
            accounts(Trim(CStr(rData(i, acct)))) = CCur(rData(i, recon))
        Next i
        
        tCnt = 0
        
        Do
            fAmt = 0
            tAmt = 0
            
            For Each account In accounts.Keys
                If accounts(account) > 0 And accounts(account) > fAmt Then
                    fAcct = account
                    fAmt = accounts(account)
                ElseIf accounts(account) < 0 And accounts(account) < tAmt Then
                    tAcct = account
                    tAmt = accounts(account)
                End If
            Next
            
            If fAmt = tAmt And fAmt = 0 Then Exit Do
            
            ' Create the transfer row
            TranAmt = Application.Min(fAmt, Abs(tAmt))
            Set newRow = tblTran.ListRows.Add
            
            tCnt = tCnt + 1
            
            With newRow.Range
                .Cells(1, tblTran.ListColumns("Date").Index).Value = Date
                .Cells(1, tblTran.ListColumns("Description").Index).Value = "Reconcile Transfer"
                .Cells(1, tblTran.ListColumns("Amount").Index).Value = TranAmt
                .Cells(1, tblTran.ListColumns("From Account").Index).Value = fAcct
                .Cells(1, tblTran.ListColumns("To Account").Index).Value = tAcct
                .Cells(1, tblTran.ListColumns("Completed").Index).Value = "No"
            End With
                
            ' Update the balances
            
            accounts(fAcct) = accounts(fAcct) - TranAmt
            accounts(tAcct) = accounts(tAcct) + TranAmt
        Loop
        
        MsgBox tCnt & " reconciliation transfers have been created.", vbInformation
    ElseIf rTotal > 0 Then
        MsgBox "There are unallocated funds in the budget.", vbCritical
    Else
        MsgBox "External transfer funds required to reconcile the budget.", vbCritical
    End If
End Sub
