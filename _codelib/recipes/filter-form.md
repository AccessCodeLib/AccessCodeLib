# Build a dynamic filter string from form controls

Keywords: filter controls, filter fields, filter bar, dynamic filter, filter criteria, WHERE clause from form fields,
apply filter, reset filter, auto filter, several lists, subforms, record source, list box, like with wildcards,
filter string builder, search form, filter form, unbound filter controls, form header filter, continuous form,
subform filter, trigger only control, refilter without condition, reference date, base condition, criteria request,
condition from form code, special case criteria, combo box list item or typed text, additional filter string,
cancel filter, Filterfelder, Filterleiste, dynamischer Filter, Filter aus Steuerelementen,
Filterkriterien aus Formularfeldern, Suchformular, Filterformular, ungebundene Steuerelemente, Formularkopf,
Endlosformular, Unterformular filtern, Stichtag, Grundbedingung, neu filtern ohne Filterbedingung,
Bedingung aus Formularcode, Sonderfall-Bedingung, Kombifeld Listeneintrag oder Freitext, zusätzlicher Filterstring,
Filtern abbrechen

The filter controls of a form produce one filter string; what happens with it is decided by the form. Use the finished
string as often as needed: form or subform filter, several lists each with its own base condition, `RecordSource`,
`RowSource`, `WhereCondition` of a report. No own class is needed to hold the filter values: the controls hold them.

## Import

- `form/filter/FilterControlManager.cls` - variant A: register the controls; auto filter, apply, reset and change
  events are built in. The normal case for a filter bar with auto filter, apply and reset buttons. Single special
  cases that one field, operator and value cannot express are supplied by the form with `.AddCriteriaRequest`
  (see j). Dependencies are added by the import (FilterControlCollection, FilterControl, FilterControlEventBridge,
  FilterStringBuilder, SqlTools, StringCollection).
- `data/FilterStringBuilder.cls` - variant B: a function of the form module reads `Me.<control>` and returns
  `.ToString`; the form calls it itself (button, AfterUpdate, code). E.g. when most criteria are computed at runtime
  (`Select Case`, `If`, conditions that depend on each other): one readable function instead of many criteria
  requests.

The ACLib FilterFormWizard add-in generates the code of both variants for a form; the code below follows its
structure.

Design: the filter logic stays in the form and is still testable. A test opens the form hidden with
`DoCmd.OpenForm`, sets the controls and reads the filter string (see h); the members it needs are `Friend`.
No own class for the filter values is needed for that.

## Usage

The examples deliberately contain no error handling, so that the relevant code stays readable; add the error
handling of your project (e.g. in the event procedures).

### a. Basic pattern

Variant A - the form reacts to the events of the manager instead of reading the controls or adding own AfterUpdate code:

```vba
Private WithEvents m_FilterControlManager As FilterControlManager

Private Sub Form_Load()
   InitFilterControlManager
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set m_FilterControlManager = Nothing
End Sub

Private Sub InitFilterControlManager()
   Set m_FilterControlManager = New FilterControlManager
   m_FilterControlManager.ConfigSqlFormat "\#yyyy-mm-dd hh:nn:ss\#", "True", "*"   ' Access filter syntax (Jet/ACE)
   InitFilterControls
   m_FilterControlManager.AutoFilterOn = Nz(Me.chkAutoFilter.Value, False)   ' True: apply after every change
End Sub

' Friend: readable from tests
Friend Property Get FilterControlManager() As FilterControlManager
   If m_FilterControlManager Is Nothing Then InitFilterControlManager
   Set FilterControlManager = m_FilterControlManager
End Property

Private Sub InitFilterControls()
   With FilterControlManager.FilterControls
      .Add "LastName", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix, Me.txtLastName
      .Add "MembershipTypeID", SQL_Numeric, SQL_Equal, Me.cboMembershipType
      .Add "MemberSince", SQL_Date, SQL_Between + SQL_Add_WildCardSuffix, Me.txtMemberSinceFrom, Me.txtMemberSinceTo
   End With
End Sub

' The filter has changed: apply it here and only here (AutoFilterOn: after every change, otherwise after ApplyFilter)
Private Sub m_FilterControlManager_FilterStringChanged(ByVal NewFilterString As String)
   ApplyFilter NewFilterString
End Sub

' A filter value has changed, the filter is not applied yet (with AutoFilterOn it follows right after this event)
Private Sub m_FilterControlManager_FilterValuesChanged()
   SetApplyFilterSignal
End Sub

Private Sub SetApplyFilterSignal()
   If Me.chkAutoFilter.Value = False Then
      Me.cmdApplyFilter.FontBold = True
   End If
End Sub

Private Sub ApplyFilter(ByVal NewFilterString As String)
   With Me                      ' or Me.sfrMembers.Form; several lists: see b
      .Filter = NewFilterString
      .FilterOn = (Len(.Filter) > 0)
   End With
   Me.cmdApplyFilter.FontBold = False
End Sub

Private Sub RemoveFilter()
'  FilterControlManager.RemoveFilter "1=0"  ' 1=0: show no records
   FilterControlManager.RemoveFilter        ' clears the filter controls, shows all records
End Sub

Private Sub cmdApplyFilter_Click()
   FilterControlManager.ApplyFilter
End Sub

Private Sub cmdRemoveFilter_Click()
   RemoveFilter
End Sub

Private Sub chkAutoFilter_Click()
   m_FilterControlManager.AutoFilterOn = Me.chkAutoFilter.Value   ' True applies the filter at once
End Sub
```

Variant B - the form builds the string itself when it needs it:

```vba
Private Sub RefreshFilter()
   ApplyFilter GetFilterString()
End Sub

Private Sub ApplyFilter(ByVal NewFilterString As String)   ' as in variant A
   With Me
      .Filter = NewFilterString
      .FilterOn = (Len(.Filter) > 0)
   End With
   Me.cmdApplyFilter.FontBold = False
End Sub

' Friend: readable from tests
Friend Function GetFilterString() As String
   With New FilterStringBuilder
      .ConfigSqlFormat "\#yyyy-mm-dd hh:nn:ss\#", "True", "*"   ' Access filter syntax (Jet/ACE)
      .Add "LastName", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix, Me.txtLastName.Value
      .Add "MembershipTypeID", SQL_Numeric, SQL_Equal, Me.cboMembershipType.Value
      .Add "MemberSince", SQL_Date, SQL_Between + SQL_Add_WildCardSuffix, Me.txtMemberSinceFrom.Value, Me.txtMemberSinceTo.Value
      GetFilterString = .ToString()                   ' "" if all controls are empty
   End With
End Function

Private Sub RemoveFilter()
   RemoveFilterValues
'  ApplyFilter "1=0"        ' show no records
   ApplyFilter vbNullString ' show all records
End Sub

Private Sub RemoveFilterValues()
   Dim fctl As Control
   For Each fctl In GetFilterControls()
      fctl.Value = Null
   Next
End Sub

Private Function GetFilterControls() As Collection
   Dim fctlCol As Collection
   Set fctlCol = New Collection
   fctlCol.Add Me.txtLastName
   fctlCol.Add Me.cboMembershipType
   fctlCol.Add Me.txtMemberSinceFrom
   fctlCol.Add Me.txtMemberSinceTo
   Set GetFilterControls = fctlCol
End Function

' AfterUpdate of every filter control: =FilterControlValueChanged()
Private Function FilterControlValueChanged()
   If Me.chkAutoFilter.Value = True Then
      RefreshFilter
   Else
      Me.cmdApplyFilter.FontBold = True
   End If
End Function

Private Sub cmdApplyFilter_Click()
   RefreshFilter
End Sub

Private Sub cmdRemoveFilter_Click()
   RemoveFilter
End Sub
```

### b. One filter string for several lists

`ApplyFilter` from a passes the string on; each list keeps its own base condition, and the same string also fits a
`RecordSource` or a report:

```vba
Private m_ReportFilter As String

Private Sub ApplyFilter(ByVal NewFilterString As String)
   ApplyListFilter Me.sfrActiveMembers.Form, "ExitDate Is Null", NewFilterString
   ApplyListFilter Me.sfrFormerMembers.Form, "ExitDate Is Not Null", NewFilterString
   m_ReportFilter = NewFilterString   ' later: DoCmd.OpenReport "rMemberList", acViewPreview, , m_ReportFilter
   Me.cmdApplyFilter.FontBold = False
End Sub

Private Sub ApplyListFilter(ByVal ListForm As Form, ByVal BaseCriteria As String, ByVal FilterString As String)
   If Len(FilterString) > 0 Then
      ListForm.Filter = "(" & BaseCriteria & ") And (" & FilterString & ")"
   Else
      ListForm.Filter = BaseCriteria
   End If
   ListForm.FilterOn = True
End Sub
```

### c. Range from/to with two controls

From **or** to may be empty:

```vba
.Add "MemberSince", SQL_Date, SQL_Between + SQL_Add_WildCardSuffix, Me.txtMemberSinceFrom, Me.txtMemberSinceTo
.Add "MemberNo", SQL_Numeric, SQL_Between, Me.txtMemberNoFrom, Me.txtMemberNoTo
' variant B: the same with .Value of both controls
```

| from | to | MemberSince (with `SQL_Add_WildCardSuffix`: whole end day) | MemberNo |
|---|---|---|---|
| 01.01.2020 | 31.12.2023 | `MemberSince >= #2020-01-01 00:00:00# And MemberSince < #2024-01-01 00:00:00#` | `MemberNo Between 100 And 199` |
| 01.01.2020 | (empty) | `MemberSince >= #2020-01-01 00:00:00#` | `MemberNo >= 100` |
| (empty) | 31.12.2023 | `MemberSince < #2024-01-01 00:00:00#` | `MemberNo <= 199` |

With `SQL_Add_WildCardSuffix` a number includes following digits: a fee up to `20` gives `MembershipFee < 21`.

### d. Several values in one control

`SQL_SplitValueToArray` splits the input: `a;b` = Or; spaces around the parts of a split value do not
matter. A value without separator is used as entered (spaces included), as without `SQL_SplitValueToArray`.
Text has no And separator by default (a `+` is often part of a text, e.g. "C++"): set the separators that suit
the users on the SqlTools instance, e.g. `.TextSplitAndSeparators = " + "`; `.TextSplitOrSeparators` changes the
Or separators (string or array). Numbers and dates split at `;`/`or` (Or) and `+`/`and` (And); with `,` as text
Or separator also at `,` (decimal point then `.`).

```vba
.Add "LastName", SQL_Text, SQL_Like + SQL_SplitValueToArray, Me.txtLastName
'   Mül* ; Mc*       => (LastName Like 'Mül*' Or LastName Like 'Mc*')
.Add "LastName", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix + SQL_SplitValueToArray, Me.txtLastName
'   Mül ; Mc         => (LastName Like 'Mül*' Or LastName Like 'Mc*')
.Add "Notes", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix + SQL_Add_WildCardPrefix + SQL_SplitValueToArray, Me.txtNotes
'   coach + youth    => (Notes Like '*coach*' And Notes Like '*youth*'), with .TextSplitAndSeparators = " + "
.Add "CountryCode", SQL_Text, SQL_In + SQL_SplitValueToArray, Me.txtCountries
'   AT; DE; CH       => (CountryCode In ('AT','DE','CH'))
```

Both variants put each condition in parentheses and combine them with `And`; the tables in c and e show the
conditions without them.

Like patterns use the Windows/DAO wildcards (`*`, `?`, `#`, `[...]`); for T-SQL they are converted
(see [sql-criteria.md](sql-criteria.md)).

### e. Input syntax in one control

Number and date controls with `SQL_Equal` accept an operator or a range in the value:

| control | input | criteria |
|---|---|---|
| number (`MemberNo`) | `100-199` or `100..199` | `MemberNo Between 100 And 199` |
| number (`MemberNo`) | `>500`, `<=500` | `MemberNo > 500`, `MemberNo <= 500` |
| number (`MembershipFee`) | `10-20*` | `MembershipFee >= 10 And MembershipFee < 21` |
| number (`MembershipFee`) | `12,5*` (decimal separator of the regional settings) | `MembershipFee >= 12.5 And MembershipFee < 12.6` |
| number (`MembershipFee`) | `*` | `MembershipFee Is Not Null` |
| date (`BirthDate`) | `01.12.2000-05.12.2000` | `BirthDate Between #2000-12-01 00:00:00# And #2000-12-05 00:00:00#` |
| date (`BirthDate`) | `<=2000-12-10` | `BirthDate <= #2000-12-10 00:00:00#` |

### f. Conditions on a detail table

A sub-select avoids duplicate rows of a JOIN; `True` = no condition while the inner controls are empty:

```vba
With FilterControlManager.FilterControls          ' in InitFilterControls; variant B: the same methods of FilterStringBuilder with values
   With .AddSubSelectCriteria("idMember", SQL_In, "Select fiMember From tMemberDepartment", True)
      .Add "fiDepartment", SQL_Numeric, SQL_Equal, Me.cboDepartment
   End With
   ' idMember In (Select fiMember From tMemberDepartment Where (fiDepartment = 7))

   With .AddExistsCriteria("Select 1 From tFeePayment AS P [WhereStatement] And P.fiMember = tMember.idMember", _
                           True, SQL_And, False, True)
      .Add "P.PaymentYear", SQL_Numeric, SQL_Equal, Me.txtPaymentYear
   End With
   ' Exists (Select 1 From tFeePayment AS P Where ((P.PaymentYear = 2024)) And P.fiMember = tMember.idMember)
End With
```

### g. Set values by code, reset

Setting a control value by code raises no AfterUpdate, so the manager does not notice it: apply the filter explicitly.
The condition can still use an index: the function is on the value side, not on the field.

```vba
' e.g. button "members for more than 5 years", or from another form:
' DoCmd.OpenForm "fFilterFormPattern": Forms("fFilterFormPattern").ShowLongTermMembers 5
Public Sub ShowLongTermMembers(ByVal MinYears As Long)
   Me.txtMemberSinceFrom.Value = Null
   Me.txtMemberSinceTo.Value = DateAdd("yyyy", -MinYears, Date)
   FilterControlManager.ApplyFilter              ' variant B: RefreshFilter
End Sub
' => (MemberSince < #<5 years ago + 1 day> 00:00:00#): the whole to day included (SQL_Add_WildCardSuffix)

Private Sub ShowNoRecordsUntilFiltered()
   FilterControlManager.RemoveFilter "1=0"       ' clears the controls, empty list (e.g. large tables at start)
End Sub                                          ' variant B: RemoveFilterValues, then ApplyFilter "1=0"
```

### h. Test the form

An AccUnit test class opens the form hidden, sets the controls and reads the filter string directly: variant A via
the `Friend` property `FilterControlManager` (`CreateFilterString`), variant B via the `Friend` function
`GetFilterString`. Messages (e.g. an error of the data layer) are shown only by the event handlers such as
`cmdApplyFilter_Click`, not by the code that builds or applies the filter string, so the tests run without dialogs.

Open and close the form through Access: `DoCmd.Close` unloads it as in use (`Form_Unload` releases the manager),
`acHidden` avoids flicker. A form opened with `New Form_<Name>` and only set to `Nothing` can stay loaded; with
subforms their recordsets stay open, and after some tests the run stops with error 3048 "Cannot open any more
databases". If a test needs `New Form_<Name>`, give the form a `Friend Sub Dispose()` that also clears the
`SourceObject` of its subforms, and call it in `Teardown`.

```vba
Private Const TestFormName As String = "fFilterFormPattern"

Private m_Form As Form_fFilterFormPattern

Public Sub Setup()
   DoCmd.OpenForm TestFormName, acNormal, , , , acHidden   ' Form_Load runs
   Set m_Form = Forms(TestFormName)
End Sub

Public Sub Teardown()
   Set m_Form = Nothing
   DoCmd.Close acForm, TestFormName                         ' unloads as in use: Form_Unload runs
End Sub

Public Sub FilterString_LastNameAndMembershipType_ReturnsCriteria()
   m_Form.txtLastName.Value = "Mül"
   m_Form.cboMembershipType.Value = 2

   Assert.That m_Form.FilterControlManager.CreateFilterString, _
               Iz.EqualTo("(LastName Like 'Mül*') And (MembershipTypeID = 2)")      ' variant A
   ' variant B: Assert.That m_Form.GetFilterString, Iz.EqualTo(...)
End Sub

Public Sub ShowLongTermMembers_5Years_SetsFormFilter()
   Dim Expected As String
   Expected = "(MemberSince < " & Format$(DateAdd("yyyy", -5, Date) + 1, "\#yyyy-mm-dd hh:nn:ss\#") & ")"

   m_Form.ShowLongTermMembers 5

   Assert.That m_Form.Filter, Iz.EqualTo(Expected)
End Sub

Public Sub FilterString_EmptyControls_ReturnsEmptyString()
   ' Iz.EqualTo distinguishes vbNullString and "": compare both as equal
   Assert.That m_Form.FilterControlManager.CreateFilterString, _
               Iz.StringCompare(StringCompareMode_vbNullStringEqualEmptyString).EqualTo(vbNullString)
End Sub
```

Tested patterns: `_test/form/filter/FilterFormPatternTests.cls` with `_test/form/filter/FilterFormPatternTestForm.frm`
(variant A), `_test/form/filter/FilterFormPatternBTests.cls` with `_test/form/filter/FilterFormPatternBTestForm.frm`
(variant B), `_test/form/filter/FilterControlManagerTests.cls` and
`_test/form/filter/FilterControlCollectionTests.cls` with `_test/form/filter/FilterControlTestForm.frm`.

### i. Control that only triggers refiltering

A control that adds no condition itself but changes the result, e.g. a reference date or a base condition that the
form puts into its own criteria: register it with `.AddTriggerOnly`. A change raises the same events as a filter
control (`FilterValuesChanged`, with `AutoFilterOn` also `FilterStringChanged`), so it needs no own AfterUpdate code.
`RemoveFilter` keeps its value; pass `RemoveValueOnRemoveFilter:=True` to clear it like a filter control.

```vba
Private Sub InitFilterControls()
   With FilterControlManager.FilterControls
      .Add "LastName", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix, Me.txtLastName
      .AddTriggerOnly Me.txtReferenceDate             ' no condition, only triggers refiltering
   End With
End Sub

Private Sub ApplyFilter(ByVal NewFilterString As String)
   ApplyListFilter Me.sfrMembers.Form, GetReferenceDateCriteria(), NewFilterString   ' ApplyListFilter: see b
   Me.cmdApplyFilter.FontBold = False
End Sub

Private Function GetReferenceDateCriteria() As String
   GetReferenceDateCriteria = "MemberSince <= " & _
         SqlTools.DateToSqlText(Nz(Me.txtReferenceDate.Value, Date), "\#yyyy-mm-dd\#")
End Function
```

### j. Condition supplied by the form

A special case that one data field, operator and value cannot express, e.g. a customer combo box: a list entry
filters by `CustomerID`, typed text by a `CustomerName` pattern. Register it with `.AddCriteriaRequest` and return
the condition in the event `FilterCriteriaRequest` of the manager. The condition keeps its place in the collection
(also inside `.AddGroup` or `.AddSubSelectCriteria`), so `FilterStringChanged` delivers the complete filter.
The controls passed to `.AddCriteriaRequest` trigger refiltering like filter controls and are cleared by
`RemoveFilter`; without controls the condition is only requested when the filter string is built.

Build the condition with `FilterControlManager.SqlTool` (the configured instance of the manager), so the form needs
no SQL format of its own; do not change the settings of this instance. An empty string adds no condition.
`Cancel = True` stops filtering: `ApplyFilter` and the auto filter mode end without `FilterStringChanged` (the lists
stay unchanged), `CreateFilterString` raises `FilterControlError_CriteriaRequestCanceled`, `TryCreateFilterString`
returns `False`. The manager shows no message; the event handler shows one if needed.

```vba
Private Const CustomerCriteriaCode As String = "Customer"

Private Sub InitFilterControls()
   With FilterControlManager.FilterControls
      .Add "LastName", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix, Me.txtLastName
      .AddCriteriaRequest CustomerCriteriaCode, Me.cboCustomer
   End With
End Sub

Private Sub m_FilterControlManager_FilterCriteriaRequest(ByVal Code As String, _
                                                        ByRef Criteria As String, ByRef Cancel As Boolean)
On Error GoTo HandleErr

   If Code = CustomerCriteriaCode Then
      Criteria = GetCustomerCriteria(FilterControlManager.SqlTool)
   End If

ExitHere:
   Exit Sub

HandleErr:
   Cancel = True                                             ' do not filter with an incomplete condition
   Select Case HandleError(Err.Number, "m_FilterControlManager_FilterCriteriaRequest", Err.Description, aclibErrMsgBox)
   Case ACLibErrorResumeMode.aclibErrResume
      Resume
   Case ACLibErrorResumeMode.aclibErrResumeNext
      Resume Next
   Case Else
      Resume ExitHere
   End Select
End Sub

Private Function GetCustomerCriteria(ByVal SqlTool As SqlTools) As String
   With Me.cboCustomer
      If IsNull(.Value) Then Exit Function                   ' no condition
      If .ListIndex >= 0 Then                                ' list entry: column 0 = CustomerID
         GetCustomerCriteria = SqlTool.BuildCriteria("CustomerID", SQL_Numeric, SQL_Equal, .Column(0))
      Else                                                   ' typed text, e.g. "Mül*; Mc*"
         GetCustomerCriteria = SqlTool.BuildCriteria("CustomerName", SQL_Text, _
                                                     SQL_Like + SQL_SplitValueToArray, .Value)
      End If
   End With
End Function
```

With several handlers of the event (e.g. a list subform that listens to the manager itself) each one sees the
values set before: set `Criteria` only if it is still empty and do not reset `Cancel`.

The event handler is the top level for its errors: an error in it does not reach the caller of `ApplyFilter` or
`CreateFilterString` (VBA does not pass it back through `RaiseEvent`). Handle and show it in the handler and set
`Cancel = True`, as in the example above.

## Notes

- Empty filter controls create no condition; with all controls empty the filter string is `""`.
- Form filters (`Me.Filter`, `WhereCondition`) use Access syntax also for linked SQL Server tables (Access translates
  them). Configure T-SQL (`SqlTools.TSql`) only when the string goes to a pass-through query or ADO.
- Invalid input (e.g. an unclosed `[` in a Like pattern) is reported by the data layer when the filter is applied:
  handle the error where the form applies the filter and show it; SqlTools does not check patterns beforehand.
- `.Add` has an optional `IgnoreValue` (e.g. `0` for an "all" entry of a combo box). `.AddGroup(SQL_Or)` returns a
  nested collection for Or groups; `.AddMultiControlCriteria` combines several check boxes (value in `Tag`);
  `.AddTriggerOnly` registers a control that only triggers refiltering (see i); `.AddCriteriaRequest` takes a
  condition from the form (see j).
- Field names and the SQL text of sub-selects are inserted as they are: never build them from user input.

## See also

- [filter-string.md](filter-string.md) - filter without form controls
- [sql-criteria.md](sql-criteria.md) - relational operators, data types, wildcards
