# Build a dynamic filter string from form controls

Keywords: filter controls, filter fields, filter bar, dynamic filter, filter criteria, WHERE clause from form fields,
apply filter, reset filter, auto filter, several lists, subforms, record source, list box, like with wildcards,
filter string builder, search form, filter form, unbound filter controls, form header filter, continuous form,
subform filter, Filterfelder, Filterleiste, dynamischer Filter, Filter aus Steuerelementen,
Filterkriterien aus Formularfeldern, Suchformular, Filterformular, ungebundene Steuerelemente, Formularkopf,
Endlosformular, Unterformular filtern

The filter controls of a form produce one filter string; what happens with it is decided by the form. Use the finished
string as often as needed: form or subform filter, several lists each with its own base condition, `RecordSource`,
`RowSource`, `WhereCondition` of a report. No own class is needed to hold the filter values: the controls hold them.

## Import

- `form/filter/FilterControlManager.cls` - variant A: register the controls; auto filter, apply, reset and change
  events are built in. Shortest way when the values come from controls. Dependencies are added by the import
  (FilterControlCollection, FilterControl, FilterControlEventBridge, FilterStringBuilder, SqlTools, StringCollection).
- `data/FilterStringBuilder.cls` - variant B: a private function of the form module reads `Me.<control>` and returns
  `.ToString`; the form calls it itself (button, AfterUpdate, code). For forms that control the flow themselves.

The ACLib FilterFormWizard add-in generates the code of variant A for a form.

## Usage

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

   With m_FilterControlManager.FilterControls
      .Add "CustomerName", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix, Me.txtCustomerName
      .Add "StatusID", SQL_Numeric, SQL_Equal, Me.cboStatus
      .Add "OrderDate", SQL_Date, SQL_Between + SQL_Add_WildCardSuffix, Me.txtOrderDateFrom, Me.txtOrderDateTo
   End With

   m_FilterControlManager.AutoFilterOn = False   ' True: apply after every change of a filter control
End Sub

' The filter has changed: apply it here and only here (AutoFilterOn: after every change, otherwise after ApplyFilter)
Private Sub m_FilterControlManager_FilterStringChanged(ByVal NewFilterString As String)
   ApplyFilterString NewFilterString
End Sub

' A filter value has changed, the filter is not applied yet (with AutoFilterOn it follows right after this event)
Private Sub m_FilterControlManager_FilterValuesChanged()
   Me.cmdApplyFilter.FontBold = True
End Sub

Private Sub ApplyFilterString(ByVal FilterString As String)
   Me.Filter = FilterString
   Me.FilterOn = (Len(FilterString) > 0)
   Me.cmdApplyFilter.FontBold = False
End Sub

Private Sub cmdApplyFilter_Click()
   m_FilterControlManager.ApplyFilter
End Sub

Private Sub cmdRemoveFilter_Click()
   m_FilterControlManager.RemoveFilter        ' clears the filter controls, raises FilterStringChanged("")
End Sub

Private Sub chkAutoFilter_AfterUpdate()
   m_FilterControlManager.AutoFilterOn = Me.chkAutoFilter.Value   ' True applies the filter at once
End Sub
```

Variant B - the form builds the string itself when it needs it:

```vba
Private Sub cmdApplyFilter_Click()
   ApplyFilterString BuildFilterString
End Sub

Private Sub cmdRemoveFilter_Click()
   ClearFilterControls
   ApplyFilterString vbNullString
End Sub

Friend Function BuildFilterString() As String        ' Friend: can be called from a test
   With New FilterStringBuilder
      Set .SqlTool = SqlTools.DAO                     ' Access filter syntax (Jet/ACE)
      .Add "CustomerName", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix, Me.txtCustomerName.Value
      .Add "StatusID", SQL_Numeric, SQL_Equal, Me.cboStatus.Value
      .Add "OrderDate", SQL_Date, SQL_Between + SQL_Add_WildCardSuffix, Me.txtOrderDateFrom.Value, Me.txtOrderDateTo.Value
      BuildFilterString = .ToString                   ' "" if all controls are empty
   End With
End Function

Private Sub ClearFilterControls()
   Me.txtCustomerName.Value = Null
   Me.cboStatus.Value = Null
   Me.txtOrderDateFrom.Value = Null
   Me.txtOrderDateTo.Value = Null
End Sub

Private Sub ApplyFilterString(ByVal FilterString As String)
   Me.Filter = FilterString
   Me.FilterOn = (Len(FilterString) > 0)
End Sub
```

### b. One filter string for several lists

Each list keeps its own base condition; the same string also fits a `RecordSource` or a report:

```vba
Private m_ReportFilter As String

Private Sub m_FilterControlManager_FilterStringChanged(ByVal NewFilterString As String)
   ApplyListFilter Me.sfrOpenOrders.Form, "StatusID = 1", NewFilterString
   ApplyListFilter Me.sfrClosedOrders.Form, "StatusID = 9", NewFilterString
   m_ReportFilter = NewFilterString   ' later: DoCmd.OpenReport "rptOrders", acViewPreview, , m_ReportFilter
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
.Add "OrderDate", SQL_Date, SQL_Between + SQL_Add_WildCardSuffix, Me.txtOrderDateFrom, Me.txtOrderDateTo
.Add "Amount", SQL_Numeric, SQL_Between, Me.txtAmountFrom, Me.txtAmountTo
' variant B: the same with .Value of both controls
```

| from | to | OrderDate (with `SQL_Add_WildCardSuffix`: whole end day) | Amount |
|---|---|---|---|
| 01.05.2024 | 31.05.2024 | `OrderDate >= #2024-05-01 00:00:00# And OrderDate < #2024-06-01 00:00:00#` | `Amount Between 10 And 20` |
| 01.05.2024 | (empty) | `OrderDate >= #2024-05-01 00:00:00#` | `Amount >= 10` |
| (empty) | 31.05.2024 | `OrderDate < #2024-06-01 00:00:00#` | `Amount <= 20` |

With `SQL_Add_WildCardSuffix` a number includes following digits: to `20` gives `Amount < 21`.

### d. Several values in one control

`SQL_SplitValueToArray` splits the input: `a;b` = Or, `a+b` = And (also the words `or`/`and`); spaces around the
separators do not matter.

```vba
.Add "CustomerName", SQL_Text, SQL_Like + SQL_SplitValueToArray, Me.txtCustomerName
'   Mül* ; Mc*       => (CustomerName Like 'Mül*' Or CustomerName Like 'Mc*')
.Add "CustomerName", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix + SQL_SplitValueToArray, Me.txtCustomerName
'   Mül ; Mc         => (CustomerName Like 'Mül*' Or CustomerName Like 'Mc*')
.Add "Notes", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix + SQL_Add_WildCardPrefix + SQL_SplitValueToArray, Me.txtNotes
'   urgent + phone   => (Notes Like '*urgent*' And Notes Like '*phone*')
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
| number | `10-20` or `10..20` | `Amount Between 10 And 20` |
| number | `10-20*` | `Amount >= 10 And Amount < 21` |
| number | `>100`, `<=100` | `Amount > 100`, `Amount <= 100` |
| number | `1,5*` (decimal separator of the regional settings) | `Amount >= 1.5 And Amount < 1.6` |
| number | `*` | `Amount Is Not Null` |
| date | `01.12.2023-05.12.2023` | `OrderDate Between #2023-12-01 00:00:00# And #2023-12-05 00:00:00#` |
| date | `<=2023-12-10` | `OrderDate <= #2023-12-10 00:00:00#` |

### f. Conditions on a detail table

A sub-select avoids duplicate rows of a JOIN; `True` = no condition while the inner controls are empty:

```vba
With m_FilterControlManager.FilterControls        ' variant B: the same methods of FilterStringBuilder with values
   With .AddSubSelectCriteria("OrderID", SQL_In, "Select OrderID From tblOrderItem", True)
      .Add "ProductID", SQL_Numeric, SQL_Equal, Me.cboProduct
   End With
   ' OrderID In (Select OrderID From tblOrderItem Where (ProductID = 7))

   With .AddExistsCriteria("Select 1 From tblOrderItem AS I [WhereStatement] And I.OrderID = tblOrder.OrderID", _
                           True, SQL_And, False, True)
      .Add "I.Quantity", SQL_Numeric, SQL_GreaterThan + SQL_Equal, Me.txtMinQuantity
   End With
   ' Exists (Select 1 From tblOrderItem AS I Where ((I.Quantity >= 10)) And I.OrderID = tblOrder.OrderID)
End With
```

### g. Set values by code, reset

Setting a control value by code raises no AfterUpdate, so the manager does not notice it: apply the filter explicitly.

```vba
' e.g. after DoCmd.OpenForm "frmOrders": Forms("frmOrders").ShowCustomerOrders "Müller"
Public Sub ShowCustomerOrders(ByVal CustomerName As String)
   Me.txtCustomerName.Value = CustomerName
   m_FilterControlManager.ApplyFilter              ' variant B: ApplyFilterString BuildFilterString
End Sub

Private Sub ShowNoRecordsUntilFiltered()
   m_FilterControlManager.RemoveFilter "1=0"       ' clears the controls, empty list (e.g. large tables at start)
End Sub
```

### h. Test the form

Open the form in an AccUnit test, set the controls and check the filter string. Pattern for the classes themselves:
`_test/form/filter/FilterControlManagerTests.cls` and `_test/form/filter/FilterControlCollectionTests.cls` with
`_test/form/filter/FilterControlTestForm.frm`.

```vba
Public Sub ShowCustomerOrders_CustomerName_SetsFormFilter()
   Dim OrdersForm As Form_frmOrders
   Set OrdersForm = New Form_frmOrders             ' opens hidden, Form_Load runs

   OrdersForm.ShowCustomerOrders "Mül"

   Assert.That OrdersForm.Filter, Iz.EqualTo("(CustomerName Like 'Mül*')")
End Sub

Public Sub BuildFilterString_DateTo_IncludesWholeDay()   ' variant B: call the Friend function
   Dim OrdersForm As Form_frmOrders
   Set OrdersForm = New Form_frmOrders
   OrdersForm.txtOrderDateTo.Value = #5/31/2024#

   Assert.That OrdersForm.BuildFilterString, Iz.EqualTo("(OrderDate < #2024-06-01 00:00:00#)")
End Sub
```

## Notes

- Empty filter controls create no condition; with all controls empty the filter string is `""`.
- Form filters (`Me.Filter`, `WhereCondition`) use Access syntax also for linked SQL Server tables (Access translates
  them). Configure T-SQL (`SqlTools.TSql`) only when the string goes to a pass-through query or ADO.
- Invalid input (e.g. an unclosed `[` in a Like pattern) is reported by the data layer when the filter is applied:
  handle the error where the form applies the filter and show it; SqlTools does not check patterns beforehand.
- `.Add` has an optional `IgnoreValue` (e.g. `0` for an "all" entry of a combo box). `.AddGroup(SQL_Or)` returns a
  nested collection for Or groups; `.AddMultiControlCriteria` combines several check boxes (value in `Tag`).
- Field names and the SQL text of sub-selects are inserted as they are: never build them from user input.
- Variants with the same object names exist for the ACLib DotNetLib (`*_DotNetLib.cls`); import only one variant.

## See also

- [filter-string.md](filter-string.md) - filter without form controls
- [sql-criteria.md](sql-criteria.md) - relational operators, data types, wildcards
