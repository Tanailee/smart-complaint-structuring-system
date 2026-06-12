from __future__ import annotations

import ast
from pathlib import Path

import win32com.client as win32


PROJECT_DIR = Path(__file__).resolve().parents[1]
APP_PATH = PROJECT_DIR / "app.py"
OUTPUT_PATH = PROJECT_DIR / "dist" / "Smart_Complaint_Structuring_System_VBA.xlsm"

OUTPUT_COLUMNS = [
    "Gender", "Category", "Sub Category", "Sender Bank", "Receiver Bank",
    "Transaction Amount", "Currency", "Trxn Ref", "Hash Ref", "Remark",
    "Biller Name", "Card Issue Type", "Location", "Complaint Level",
    "MB version", "Phone OS", "Phone Model", "MB App version",
    "Account number", "Trxn Date", "Phone Number", "Card Type",
    "ATM location", "Root cause", "Month",
]

SERIALIZED_FIELDS = [
    "Gender", "Category", "Sub Category", "Sender Bank", "Receiver Bank",
    "Transaction Amount", "Currency", "Trxn Ref", "Hash Ref", "Remark",
    "Biller Name", "Card Issue Type", "Location", "Complaint Level",
    "MB version", "Phone OS", "Phone Model", "MB App version",
    "Account number", "Trxn Date", "Phone Number", "Card Type",
    "ATM location", "Root cause",
]

TEMPLATE_COLUMNS = ["Complaint Description"] + OUTPUT_COLUMNS


def eval_app_constants() -> dict:
    tree = ast.parse(APP_PATH.read_text(encoding="utf-8"))
    env: dict[str, object] = {}

    def ev(node):
        if isinstance(node, ast.Constant):
            return node.value
        if isinstance(node, ast.List):
            return [ev(item) for item in node.elts]
        if isinstance(node, ast.Tuple):
            return tuple(ev(item) for item in node.elts)
        if isinstance(node, ast.Dict):
            return {ev(k): ev(v) for k, v in zip(node.keys, node.values)}
        if isinstance(node, ast.Name):
            return env[node.id]
        if isinstance(node, ast.Subscript):
            return ev(node.value)[ev(node.slice)]
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "sorted":
            return sorted(ev(node.args[0]), key=str.lower)
        raise ValueError(ast.dump(node))

    wanted = {
        "MAIN_ISSUE_OPTIONS", "BANK_OPTIONS", "MB_VERSION_OPTIONS",
        "RECEIVING_CHANNEL_OPTIONS", "REMITTANCE_CHANNEL_OPTIONS",
        "COMPLAINT_LEVEL_OPTIONS", "CURRENCY_OPTIONS", "MOBILE_OPERATOR_OPTIONS",
        "BILLER_NAME_OPTIONS", "BAKONG_TYPE_OPTIONS", "BAKONG_ISSUE_TYPE_OPTIONS",
        "REMITTANCE_TYPE_OPTIONS", "MOBILE_APP_ISSUE_OPTIONS", "PHONE_OS_OPTIONS",
        "CARD_DEVICE_OPTIONS", "CARD_TYPE_OPTIONS", "CARD_ISSUE_TYPE_OPTIONS",
        "IB_CIB_ISSUE_OPTIONS", "CUSTOMER_SERVICE_ISSUE_OPTIONS",
        "CUSTOMER_SERVICE_BRANCH_OPTIONS", "MARKETING_ISSUE_OPTIONS",
        "OTHER_ISSUE_OPTIONS", "ISSUE_FORM_CONFIGS", "STRUCTURED_DROPDOWN_OPTIONS",
    }
    for stmt in tree.body:
        if isinstance(stmt, ast.Assign):
            for target in stmt.targets:
                if isinstance(target, ast.Name):
                    try:
                        env[target.id] = ev(stmt.value)
                    except Exception:
                        pass
    return {key: env[key] for key in wanted if key in env}


VBA_CODE = r'''
Option Explicit

Public Const NOT_PROVIDED As String = "Not Provided"
Public Const UNKNOWN_VALUE As String = "Unknown"

Public Function CleanText(ByVal v As Variant) As String
    CleanText = Trim(WorksheetFunction.Trim(CStr(v)))
End Function

Public Function HasValue(ByVal v As Variant) As Boolean
    Dim s As String
    s = LCase$(CleanText(v))
    HasValue = Len(s) > 0 And s <> "not provided" And s <> "unknown" And s <> "nan" And s <> "none" And s <> "null"
End Function

Public Function NormalizeAmount(ByVal v As Variant) As String
    Dim re As Object, m As Object, s As String
    s = Replace(CleanText(v), ",", "")
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "([0-9]+(?:\.[0-9]+)?)"
    If re.Test(s) Then
        Set m = re.Execute(s)(0)
        NormalizeAmount = CStr(Val(m.SubMatches(0)))
    End If
End Function

Public Function NormalizeCurrency(ByVal v As Variant) As String
    Dim s As String
    s = UCase$(CleanText(v))
    If InStr(s, "$") > 0 Or InStr(s, "DOLLAR") > 0 Or InStr(s, "USD") > 0 Then NormalizeCurrency = "USD": Exit Function
    If InStr(s, "RIEL") > 0 Or InStr(s, "KHR") > 0 Then NormalizeCurrency = "KHR": Exit Function
    If InStr(s, "BAHT") > 0 Or InStr(s, "THB") > 0 Then NormalizeCurrency = "THB": Exit Function
    If s Like "[A-Z][A-Z][A-Z]" Then NormalizeCurrency = s
End Function

Public Function NormalizeDateText(ByVal v As Variant) As String
    On Error Resume Next
    If IsDate(v) Then NormalizeDateText = Format$(CDate(v), "yyyy-mm-dd"): Exit Function
    Dim s As String: s = CleanText(v)
    If IsDate(s) Then NormalizeDateText = Format$(CDate(s), "yyyy-mm-dd")
End Function

Public Function FormatComplaintDate(ByVal v As Variant) As String
    Dim s As String: s = CleanText(v)
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Pattern = "^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$"
    If re.Test(s) Then
        Set m = re.Execute(s)(0)
        Dim y As Long: y = CLng(m.SubMatches(2))
        If y < 100 Then y = 2000 + y
        FormatComplaintDate = Format$(DateSerial(y, CLng(m.SubMatches(1)), CLng(m.SubMatches(0))), "dd-mmm-yy")
        Exit Function
    End If
    If IsDate(s) Then FormatComplaintDate = Format$(CDate(s), "dd-mmm-yy") Else FormatComplaintDate = s
End Function

Public Function DeriveMonth(ByVal v As Variant) As String
    Dim d As String: d = NormalizeDateText(v)
    If Len(d) >= 7 Then DeriveMonth = Left$(d, 7)
End Function

Public Function NormalizeField(ByVal fieldName As String, ByVal v As Variant) As String
    Dim s As String, lowered As String
    s = CleanText(v)
    If Not HasValue(s) Then Exit Function
    lowered = LCase$(s)
    Select Case fieldName
        Case "Gender"
            If lowered = "m" Or lowered = "male" Or lowered = "mr" Then NormalizeField = "Male": Exit Function
            If lowered = "f" Or lowered = "female" Or lowered = "mrs" Or lowered = "ms" Or lowered = "miss" Then NormalizeField = "Female": Exit Function
        Case "Complaint Level"
            If lowered = "critical" Or lowered = "high" Or lowered = "medium" Or lowered = "low" Then NormalizeField = UCase$(Left$(lowered, 1)) & Mid$(lowered, 2): Exit Function
        Case "Currency"
            NormalizeField = NormalizeCurrency(s): If Len(NormalizeField) > 0 Then Exit Function
        Case "Transaction Amount"
            NormalizeField = NormalizeAmount(s): If Len(NormalizeField) > 0 Then Exit Function
        Case "Trxn Date"
            NormalizeField = NormalizeDateText(s): If Len(NormalizeField) > 0 Then Exit Function
        Case "Month"
            NormalizeField = DeriveMonth(s): If Len(NormalizeField) > 0 Then Exit Function
        Case "Phone Number", "Account number"
            NormalizeField = DigitsOnly(s): Exit Function
    End Select
    NormalizeField = s
End Function

Public Function DigitsOnly(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then DigitsOnly = DigitsOnly & ch
    Next i
End Function

Public Function ContainsAny(ByVal text As String, ParamArray words()) As Boolean
    Dim item As Variant
    text = LCase$(text)
    For Each item In words
        If InStr(text, LCase$(CStr(item))) > 0 Then ContainsAny = True: Exit Function
    Next item
End Function

Public Function MatchBank(ByVal text As String) As String
    Dim s As String: s = LCase$(text)
    If ContainsAny(s, "canadia", "cnb") Then MatchBank = "Canadia Bank": Exit Function
    If ContainsAny(s, "aba") Then MatchBank = "ABA Bank": Exit Function
    If ContainsAny(s, "acleda") Then MatchBank = "ACLEDA Bank": Exit Function
    If ContainsAny(s, "wing") Then MatchBank = "Wing Bank": Exit Function
    If ContainsAny(s, "sathapana") Then MatchBank = "Sathapana Bank": Exit Function
    If ContainsAny(s, "prince") Then MatchBank = "Prince Bank": Exit Function
    If ContainsAny(s, "prasac") Then MatchBank = "KB Prasac Bank": Exit Function
    If ContainsAny(s, "chip mong") Then MatchBank = "Chip Mong Bank": Exit Function
    If ContainsAny(s, "maybank") Then MatchBank = "Maybank": Exit Function
    If ContainsAny(s, "phillip") Then MatchBank = "Phillip Bank": Exit Function
    If ContainsAny(s, "ucb", "union commercial") Then MatchBank = "UCB Bank": Exit Function
    If ContainsAny(s, "truemoney", "true money") Then MatchBank = "TrueMoney": Exit Function
End Function

Public Function InferCategory(ByVal text As String, ByVal cardType As String, ByVal biller As String, ByVal atmLoc As String) As String
    If ContainsAny(text, "bakong", "khqr", "qr", "merchant not credited", "scan") Then InferCategory = "QR / Merchant Payment": Exit Function
    If ContainsAny(text, "transfer", "send money", "not received", "not credited", "duplicate debit") Then InferCategory = "Fund Transfer": Exit Function
    If ContainsAny(text, "mobile banking", "login", "otp", "app", "crash") Then InferCategory = "Mobile Banking": Exit Function
    If Len(cardType) > 0 Or ContainsAny(text, "card", "visa", "mastercard", "declined", "blocked") Then InferCategory = "Card Services": Exit Function
    If Len(atmLoc) > 0 Or ContainsAny(text, "atm", "cash not dispensed", "cash retract") Then InferCategory = "ATM": Exit Function
    If Len(biller) > 0 Or ContainsAny(text, "bill", "biller", "utility", "electricity", "water") Then InferCategory = "Bill Payment": Exit Function
    If ContainsAny(text, "unauthorized", "fraud", "phishing", "scam") Then InferCategory = "Fraud / Security": Exit Function
    If ContainsAny(text, "staff", "service", "call center", "branch service") Then InferCategory = "Service Quality"
End Function

Public Function InferSubCategory(ByVal text As String, ByVal category As String) As String
    If ContainsAny(text, "not received", "not credited", "transfer failed") Then InferSubCategory = "Transfer Failure": Exit Function
    If ContainsAny(text, "delay", "pending transfer") Then InferSubCategory = "Transfer Delay": Exit Function
    If ContainsAny(text, "duplicate debit", "deducted twice") Then InferSubCategory = "Duplicate Debit": Exit Function
    If ContainsAny(text, "cannot login", "login failed") Then InferSubCategory = "Login Issue": Exit Function
    If ContainsAny(text, "otp", "code not received") Then InferSubCategory = "OTP Issue": Exit Function
    If ContainsAny(text, "cash not dispensed", "no cash") Then InferSubCategory = "Cash Not Dispensed": Exit Function
    If ContainsAny(text, "card retained", "card captured") Then InferSubCategory = "Card Retained": Exit Function
    If ContainsAny(text, "khqr") Then InferSubCategory = "KHQR": Exit Function
    If ContainsAny(text, "atm") Then InferSubCategory = "ATM"
End Function

Public Function InferRootCause(ByVal text As String, ByVal category As String, ByVal subCategory As String) As String
    If ContainsAny(text, "fraud", "unauthorized", "phishing", "scam") Or category = "Fraud / Security" Then InferRootCause = "Fraud / Security": Exit Function
    If ContainsAny(text, "network", "timeout", "internet", "connection") Then InferRootCause = "Connectivity / Network": Exit Function
    If ContainsAny(text, "atm", "cash not dispensed", "card retained") Or subCategory = "ATM" Then InferRootCause = "ATM Device / Cash Handling": Exit Function
    If ContainsAny(text, "card", "blocked", "expired", "declined") Then InferRootCause = "Card Lifecycle / Card Status": Exit Function
    If ContainsAny(text, "biller", "merchant", "utility") Then InferRootCause = "Merchant / Biller Integration": Exit Function
    If ContainsAny(text, "bug", "error", "freeze", "crash") Then InferRootCause = "App Stability / Bug"
End Function

Public Function InferLevel(ByVal text As String, ByVal category As String, ByVal subCategory As String, ByVal amountText As String) As String
    If ContainsAny(text, "fraud", "unauthorized", "security", "urgent") Or category = "Fraud / Security" Then InferLevel = "Critical": Exit Function
    If ContainsAny(text, "cash not dispensed", "duplicate debit", "card retained", "transfer failed", "system down") Then InferLevel = "High": Exit Function
    If Val(amountText) >= 5000 Then InferLevel = "High": Exit Function
    If ContainsAny(text, "delay", "cannot login", "bill payment failed", "merchant not credited") Then InferLevel = "Medium": Exit Function
    If ContainsAny(text, "information", "question", "clarification", "feedback", "slow") Then InferLevel = "Low"
End Function

Public Function ExtractValue(ByVal text As String, ByVal pattern As String) As String
    Dim re As Object, m As Object
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Global = False
    re.Pattern = pattern
    If re.Test(text) Then
        Set m = re.Execute(text)(0)
        ExtractValue = CleanText(m.SubMatches(0))
    End If
End Function

Public Function ExtractRecord(ByVal complaintText As String, Optional ByVal structured As Object = Nothing) As Object
    Dim rec As Object: Set rec = CreateObject("Scripting.Dictionary")
    Dim fields As Variant: fields = Split(GetOutputColumns(), "|")
    Dim f As Variant
    For Each f In fields: rec(f) = NOT_PROVIDED: Next f
    If structured Is Nothing Then Set structured = CreateObject("Scripting.Dictionary")
    For Each f In structured.Keys
        If rec.Exists(f) And HasValue(structured(f)) Then rec(f) = NormalizeField(CStr(f), structured(f))
    Next f

    Dim text As String: text = CleanText(complaintText)
    Dim parts As Variant, i As Long, serialized As Variant
    serialized = Split(GetSerializedFields(), "|")
    If InStr(text, "|") > 0 Then
        parts = Split(text, "|")
        If UBound(parts) >= 20 Then
            For i = 0 To WorksheetFunction.Min(UBound(serialized), UBound(parts))
                If HasValue(parts(i)) Then rec(serialized(i)) = NormalizeField(serialized(i), parts(i))
            Next i
        End If
    End If

    If rec("Trxn Ref") = NOT_PROVIDED Then rec("Trxn Ref") = ExtractValue(text, "(?:trxn|txn|transaction)\s*(?:ref|id|no\.?)\s*[:#-]?\s*([A-Z0-9-]{5,})")
    If rec("Hash Ref") = NOT_PROVIDED Then rec("Hash Ref") = ExtractValue(text, "hash(?:\s*ref)?\s*[:#-]?\s*([A-Z0-9-]{6,64})")
    If rec("Transaction Amount") = NOT_PROVIDED Then rec("Transaction Amount") = NormalizeAmount(ExtractValue(text, "(?:amount|amt)\s*[:#-]?\s*(?:USD|KHR|THB|\$)?\s*([0-9][0-9,]*(?:\.[0-9]+)?)"))
    If rec("Currency") = NOT_PROVIDED Then rec("Currency") = NormalizeCurrency(text)
    If rec("Trxn Date") = NOT_PROVIDED Then rec("Trxn Date") = NormalizeDateText(ExtractValue(text, "(?:transaction|trxn|txn|date)\s*[:#-]?\s*([A-Za-z0-9, /-]{6,30})"))
    If rec("Account number") = NOT_PROVIDED Then rec("Account number") = DigitsOnly(ExtractValue(text, "(?:account|acc(?:ount)?)(?:\s*(?:number|no\.?))?\s*[:#-]?\s*([0-9Xx* -]{6,24})"))
    If rec("Phone Number") = NOT_PROVIDED Then rec("Phone Number") = DigitsOnly(ExtractValue(text, "(?:phone|mobile|contact)(?:\s*number)?\s*[:#-]?\s*(\+?\d[\d\s-]{7,16})"))
    If rec("Sender Bank") = NOT_PROVIDED And InStr(LCase$(text), "from") > 0 Then rec("Sender Bank") = MatchBank(text)
    If rec("Receiver Bank") = NOT_PROVIDED Then rec("Receiver Bank") = MatchBank(text)
    If rec("Remark") = NOT_PROVIDED And Len(text) > 0 Then rec("Remark") = Left$(text, 400)
    If rec("Category") = NOT_PROVIDED Or rec("Category") = UNKNOWN_VALUE Then rec("Category") = InferCategory(text, rec("Card Type"), rec("Biller Name"), rec("ATM location"))
    If rec("Sub Category") = NOT_PROVIDED Or rec("Sub Category") = UNKNOWN_VALUE Then rec("Sub Category") = InferSubCategory(text, rec("Category"))
    If rec("Root cause") = NOT_PROVIDED Or rec("Root cause") = UNKNOWN_VALUE Then rec("Root cause") = InferRootCause(text, rec("Category"), rec("Sub Category"))
    If rec("Complaint Level") = NOT_PROVIDED Or rec("Complaint Level") = UNKNOWN_VALUE Then rec("Complaint Level") = InferLevel(text, rec("Category"), rec("Sub Category"), rec("Transaction Amount"))
    If rec("Month") = NOT_PROVIDED Or rec("Month") = UNKNOWN_VALUE Then rec("Month") = DeriveMonth(rec("Trxn Date"))

    Dim placeholder As String: placeholder = IIf(HasValue(text), UNKNOWN_VALUE, NOT_PROVIDED)
    For Each f In fields
        rec(f) = NormalizeField(CStr(f), rec(f))
        If Not HasValue(rec(f)) Then rec(f) = placeholder
    Next f
    Set ExtractRecord = rec
End Function

Public Function GetOutputColumns() As String
    GetOutputColumns = "Gender|Category|Sub Category|Sender Bank|Receiver Bank|Transaction Amount|Currency|Trxn Ref|Hash Ref|Remark|Biller Name|Card Issue Type|Location|Complaint Level|MB version|Phone OS|Phone Model|MB App version|Account number|Trxn Date|Phone Number|Card Type|ATM location|Root cause|Month"
End Function

Public Function GetSerializedFields() As String
    GetSerializedFields = "Gender|Category|Sub Category|Sender Bank|Receiver Bank|Transaction Amount|Currency|Trxn Ref|Hash Ref|Remark|Biller Name|Card Issue Type|Location|Complaint Level|MB version|Phone OS|Phone Model|MB App version|Account number|Trxn Date|Phone Number|Card Type|ATM location|Root cause"
End Function

Public Sub OpenComplaintTool()
    Dim nm As Variant
    For Each nm In Array("Complaint Form", "Batch Input", "Structured Output", "Quality Report")
        Worksheets(CStr(nm)).Visible = xlSheetVisible
    Next nm
    Worksheets("Complaint Form").Activate
End Sub

Public Sub HideAppSheets()
    Dim nm As Variant
    For Each nm In Array("Complaint Form", "Batch Input", "Structured Output", "Quality Report")
        Worksheets(CStr(nm)).Visible = xlSheetHidden
    Next nm
End Sub

Public Sub LoadIssueFields()
    Dim form As Worksheet: Set form = Worksheets("Complaint Form")
    Dim lookup As Worksheet: Set lookup = Worksheets("Lookups")
    Dim issue As String: issue = CleanText(form.Range("B6").Value)
    form.Range("A10:E31").ClearContents
    form.Range("C10:C31").Validation.Delete
    If Len(issue) = 0 Then Exit Sub
    Dim r As Long, outRow As Long: outRow = 10
    For r = 2 To lookup.Cells(lookup.Rows.Count, 30).End(xlUp).Row
        If lookup.Cells(r, 30).Value = issue Then
            form.Cells(outRow, 1).Value = lookup.Cells(r, 31).Value
            form.Cells(outRow, 2).Value = lookup.Cells(r, 32).Value
            form.Cells(outRow, 4).Value = lookup.Cells(r, 33).Value
            form.Cells(outRow, 5).Value = lookup.Cells(r, 34).Value
            form.Cells(outRow, 3).NumberFormat = "@"
            ApplyLookupValidation form.Cells(outRow, 3), CStr(lookup.Cells(r, 35).Value)
            outRow = outRow + 1
        End If
    Next r
End Sub

Public Sub ApplyLookupValidation(ByVal target As Range, ByVal optionName As String)
    If Len(optionName) = 0 Then Exit Sub
    On Error Resume Next
    target.Validation.Delete
    target.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=" & optionName
End Sub

Public Sub GenerateDescription()
    Dim form As Worksheet: Set form = Worksheets("Complaint Form")
    Dim issue As String: issue = CleanText(form.Range("B6").Value)
    If Len(issue) = 0 Then MsgBox "Choose a main issue first.", vbExclamation: Exit Sub
    Dim rec As Object: Set rec = CreateObject("Scripting.Dictionary")
    Dim fields As Variant: fields = Split(GetSerializedFields(), "|")
    Dim f As Variant
    For Each f In fields: rec(f) = "": Next f
    rec("Category") = IssueCategory(issue)
    Dim r As Long, serialField As String, val As String
    For r = 10 To 31
        serialField = CleanText(form.Cells(r, 5).Value)
        If Len(serialField) > 0 Then
            val = CleanText(form.Cells(r, 3).Value)
            If serialField = "Trxn Date" Then val = FormatComplaintDate(val)
            rec(serialField) = val
        End If
    Next r
    If issue = "Bakong" And Len(rec("Hash Ref")) = 0 Then rec("Hash Ref") = "N/A"
    Dim out As String: out = ""
    For Each f In fields
        If Len(out) > 0 Then out = out & "|"
        out = out & rec(f)
    Next f
    form.Range("B34").Value = out
End Sub

Public Function IssueCategory(ByVal issue As String) As String
    Dim lookup As Worksheet: Set lookup = Worksheets("Lookups")
    Dim r As Long
    For r = 2 To lookup.Cells(lookup.Rows.Count, 40).End(xlUp).Row
        If lookup.Cells(r, 40).Value = issue Then IssueCategory = lookup.Cells(r, 41).Value: Exit Function
    Next r
    IssueCategory = issue
End Function

Public Sub CopyDescription()
    Dim txt As String: txt = CStr(Worksheets("Complaint Form").Range("B34").Value)
    If Len(txt) = 0 Then MsgBox "No complaint description to copy yet.", vbExclamation: Exit Sub
    CreateObject("htmlfile").ParentWindow.ClipboardData.SetData "text", txt
End Sub

Public Sub ResetForm()
    Worksheets("Complaint Form").Range("B6,B34,C10:C31").ClearContents
End Sub

Public Sub ProcessSingle()
    GenerateDescription
    Dim rec As Object: Set rec = ExtractRecord(Worksheets("Complaint Form").Range("B34").Value)
    WriteRecord rec, 2
    WriteQuality rec, 2
    Worksheets("Structured Output").Activate
End Sub

Public Sub ProcessBatch()
    Dim inp As Worksheet: Set inp = Worksheets("Batch Input")
    Dim out As Worksheet: Set out = Worksheets("Structured Output")
    Dim q As Worksheet: Set q = Worksheets("Quality Report")
    out.Rows("2:" & out.Rows.Count).ClearContents
    q.Rows("2:" & q.Rows.Count).ClearContents
    Dim lastRow As Long: lastRow = inp.Cells(inp.Rows.Count, 1).End(xlUp).Row
    Dim r As Long, outRow As Long: outRow = 2
    For r = 2 To lastRow
        If Application.CountA(inp.Rows(r)) > 0 Then
            Dim structured As Object: Set structured = CreateObject("Scripting.Dictionary")
            Dim c As Long, header As String
            For c = 2 To 26
                header = CStr(inp.Cells(1, c).Value)
                If Len(header) > 0 And HasValue(inp.Cells(r, c).Value) Then structured(header) = inp.Cells(r, c).Value
            Next c
            Dim rec As Object: Set rec = ExtractRecord(CStr(inp.Cells(r, 1).Value), structured)
            WriteRecord rec, outRow
            WriteQuality rec, outRow
            outRow = outRow + 1
        End If
    Next r
    Worksheets("Structured Output").Activate
End Sub

Public Sub WriteRecord(ByVal rec As Object, ByVal rowNum As Long)
    Dim out As Worksheet: Set out = Worksheets("Structured Output")
    Dim fields As Variant: fields = Split(GetOutputColumns(), "|")
    Dim i As Long
    For i = 0 To UBound(fields)
        out.Cells(rowNum, i + 1).Value = rec(fields(i))
    Next i
End Sub

Public Sub WriteQuality(ByVal rec As Object, ByVal rowNum As Long)
    Dim q As Worksheet: Set q = Worksheets("Quality Report")
    Dim fields As Variant: fields = Split(GetOutputColumns(), "|")
    Dim missing As String, unknowns As String, populated As Long, i As Long, value As String
    For i = 0 To UBound(fields)
        value = CStr(rec(fields(i)))
        If value = NOT_PROVIDED Then missing = missing & IIf(Len(missing) > 0, ", ", "") & fields(i)
        If value = UNKNOWN_VALUE Then unknowns = unknowns & IIf(Len(unknowns) > 0, ", ", "") & fields(i)
        If value <> NOT_PROVIDED And value <> UNKNOWN_VALUE Then populated = populated + 1
    Next i
    q.Cells(rowNum, 1).Value = rowNum - 1
    q.Cells(rowNum, 2).Value = populated
    q.Cells(rowNum, 3).Value = Round(populated / (UBound(fields) + 1) * 100, 2)
    q.Cells(rowNum, 4).Value = IIf(Len(missing) = 0, "None", missing)
    q.Cells(rowNum, 5).Value = IIf(Len(unknowns) = 0, "None", unknowns)
End Sub

Private Sub Workbook_Open()
    OpenComplaintTool
End Sub
'''


def add_button(ws, text, macro, left, top, width=120, height=28):
    btn = ws.Buttons().Add(left, top, width, height)
    btn.Text = text
    btn.OnAction = macro
    return btn


def set_headers(ws, headers, row=1):
    for idx, value in enumerate(headers, 1):
        ws.Cells(row, idx).Value = value
        ws.Cells(row, idx).Font.Bold = True
        ws.Cells(row, idx).Interior.Color = 0xD9EAF7


def build():
    constants = eval_app_constants()
    app = win32.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    wb = app.Workbooks.Add()
    while wb.Worksheets.Count < 6:
        wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    names = ["Complaint Form", "Batch Input", "Structured Output", "Quality Report", "Lookups", "About"]
    for i, name in enumerate(names, 1):
        wb.Worksheets(i).Name = name

    form = wb.Worksheets("Complaint Form")
    form.Range("A1").Value = "Smart Complaint Structuring System"
    form.Range("A1").Font.Size = 18
    form.Range("A1").Font.Bold = True
    form.Range("A6").Value = "Main Issue"
    form.Range("A9:E9").Value = [["Field", "Label", "Value", "Stored Field", "Serialized Field"]]
    form.Range("A33").Value = "Complaint Description"
    form.Range("B34:E38").Merge()
    form.Range("B34").WrapText = True
    add_button(form, "Load Issue", "LoadIssueFields", 300, 96)
    add_button(form, "Generate", "GenerateDescription", 430, 96)
    add_button(form, "Copy", "CopyDescription", 560, 96)
    add_button(form, "Process Single", "ProcessSingle", 690, 96)
    add_button(form, "Reset", "ResetForm", 820, 96)

    batch = wb.Worksheets("Batch Input")
    set_headers(batch, TEMPLATE_COLUMNS)
    add_button(batch, "Process Batch", "ProcessBatch", 20, 35)

    set_headers(wb.Worksheets("Structured Output"), OUTPUT_COLUMNS)
    set_headers(wb.Worksheets("Quality Report"), ["Record #", "Populated Fields", "Completion %", "Missing Fields", "Unknown Fields"])

    about = wb.Worksheets("About")
    about.Range("A1").Value = "Smart Complaint Structuring System - Excel VBA"
    about.Range("A1").Font.Size = 16
    about.Range("A1").Font.Bold = True
    about.Range("A3").Value = "This workbook mirrors the complaint generation, batch structuring, and structured output behavior from the source project. Login, request access, and admin management are intentionally omitted."

    lookups = wb.Worksheets("Lookups")
    option_sets = {
        "MAIN_ISSUES": constants["MAIN_ISSUE_OPTIONS"],
        "GenderOptions": ["M", "F"],
        "BankOptions": constants["BANK_OPTIONS"],
        "MBVersionOptions": constants["MB_VERSION_OPTIONS"],
        "ReceivingChannelOptions": constants["RECEIVING_CHANNEL_OPTIONS"],
        "RemittanceChannelOptions": constants["REMITTANCE_CHANNEL_OPTIONS"],
        "ComplaintLevelOptions": constants["COMPLAINT_LEVEL_OPTIONS"],
        "CurrencyOptions": constants["CURRENCY_OPTIONS"],
        "MobileOperatorOptions": constants["MOBILE_OPERATOR_OPTIONS"],
        "BillerNameOptions": constants["BILLER_NAME_OPTIONS"],
        "BakongTypeOptions": constants["BAKONG_TYPE_OPTIONS"],
        "BakongIssueTypeOptions": constants["BAKONG_ISSUE_TYPE_OPTIONS"],
        "RemittanceTypeOptions": constants["REMITTANCE_TYPE_OPTIONS"],
        "MobileAppIssueOptions": constants["MOBILE_APP_ISSUE_OPTIONS"],
        "PhoneOSOptions": constants["PHONE_OS_OPTIONS"],
        "CardDeviceOptions": constants["CARD_DEVICE_OPTIONS"],
        "CardTypeOptions": constants["CARD_TYPE_OPTIONS"],
        "CardIssueTypeOptions": constants["CARD_ISSUE_TYPE_OPTIONS"],
        "IBCIBIssueOptions": constants["IB_CIB_ISSUE_OPTIONS"],
        "CustomerServiceIssueOptions": constants["CUSTOMER_SERVICE_ISSUE_OPTIONS"],
        "CustomerServiceBranchOptions": constants["CUSTOMER_SERVICE_BRANCH_OPTIONS"],
        "MarketingIssueOptions": constants["MARKETING_ISSUE_OPTIONS"],
        "OtherIssueOptions": constants["OTHER_ISSUE_OPTIONS"],
    }
    col = 1
    for nm, values in option_sets.items():
        lookups.Cells(1, col).Value = nm
        for row, value in enumerate(values, 2):
            lookups.Cells(row, col).Value = value
        wb.Names.Add(nm, f"=Lookups!${chr(64+col)}$2:${chr(64+col)}${len(values)+1}")
        col += 1

    cfg_col = 30
    for offset, value in enumerate(["Issue", "Field", "Label", "Stored Field", "Serialized Field", "Option Range"]):
        lookups.Cells(1, cfg_col + offset).Value = value
    option_by_label = {
        "Gender": "GenderOptions", "Receiving Channel": "ReceivingChannelOptions", "Sender Bank": "BankOptions",
        "Receiver Bank": "BankOptions", "Currency": "CurrencyOptions", "Complaint Level": "ComplaintLevelOptions",
        "MB Version": "MBVersionOptions", "Mobile Operator": "MobileOperatorOptions", "Biller Name": "BillerNameOptions",
        "Bakong Type": "BakongTypeOptions", "Issue Type": "", "Remittance Type": "RemittanceTypeOptions",
        "Phone OS": "PhoneOSOptions", "Device": "CardDeviceOptions", "Card Type": "CardTypeOptions",
        "Branch": "CustomerServiceBranchOptions",
    }
    issue_option_overrides = {
        ("Bakong", "Issue Type"): "BakongIssueTypeOptions",
        ("Mobile App", "Issue Type"): "MobileAppIssueOptions",
        ("IB/CIB", "Issue Type"): "IBCIBIssueOptions",
        ("Customer Service", "Issue Type"): "CustomerServiceIssueOptions",
        ("Marketing", "Issue Type"): "MarketingIssueOptions",
        ("Other", "Issue Type"): "OtherIssueOptions",
        ("Card", "Issue Type"): "CardIssueTypeOptions",
    }
    row = 2
    for issue, config in constants["ISSUE_FORM_CONFIGS"].items():
        for field in config["fields"]:
            if field["field"] == "_Receiving Channel":
                continue
            option_name = issue_option_overrides.get((issue, field["label"]), option_by_label.get(field["label"], ""))
            values = [
                issue, field["field"], field["label"], field.get("store_as", field["field"]),
                field.get("serialized_as", field.get("store_as", field["field"])), option_name,
            ]
            for offset, value in enumerate(values):
                lookups.Cells(row, cfg_col + offset).Value = value
            row += 1
    cat_col = 40
    lookups.Cells(1, cat_col).Value = "Issue"
    lookups.Cells(1, cat_col + 1).Value = "Category"
    row = 2
    for issue, config in constants["ISSUE_FORM_CONFIGS"].items():
        lookups.Cells(row, cat_col).Value = issue
        lookups.Cells(row, cat_col + 1).Value = config["category"]
        row += 1

    form.Range("B6").Validation.Delete()
    form.Range("B6").Validation.Add(3, 1, 1, "=MAIN_ISSUES")
    for ws in wb.Worksheets:
        ws.Columns.AutoFit()
    wb.Worksheets("Lookups").Visible = 2

    module = wb.VBProject.VBComponents.Add(1)
    module.Name = "ComplaintSystem"
    module.CodeModule.AddFromString(VBA_CODE)

    thiswb = wb.VBProject.VBComponents("ThisWorkbook").CodeModule
    thiswb.AddFromString("Private Sub Workbook_Open()\n    ComplaintSystem.OpenComplaintTool\nEnd Sub\n")

    OUTPUT_PATH.parent.mkdir(exist_ok=True)
    if OUTPUT_PATH.exists():
        OUTPUT_PATH.unlink()
    wb.SaveAs(str(OUTPUT_PATH), FileFormat=52)
    wb.Close(SaveChanges=True)
    app.Quit()
    print(OUTPUT_PATH)


if __name__ == "__main__":
    build()
