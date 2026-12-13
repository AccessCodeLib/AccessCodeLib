VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FilterControlManagerTests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Class: _test.form.filter.FilterControlManagerTests
' AccUnit:TestClass
'---------------------------------------------------------------------------------------
'
' AccUnit test class for FilterControlManager: events, apply and remove filter, criteria requests
'
'---------------------------------------------------------------------------------------

'---------------------------------------------------------------------------------------
'<codelib>
'  <file>_test/form/filter/FilterControlManagerTests.cls</file>
'  <license>_codelib/license.bas</license>
'  <use>form/filter/FilterControlManager.cls</use>
'  <use>_test/form/filter/FilterControlTestForm.frm</use>
'</codelib>
'---------------------------------------------------------------------------------------
'
Option Compare Text
Option Explicit

Private Const TestFormName As String = "FilterControlTestForm"

Private TestForm As Form_FilterControlTestForm
Private WithEvents m_FilterControlManager As FilterControlManager
Attribute m_FilterControlManager.VB_VarHelpID = -1

Private m_FilterStringChangedCount As Long
Private m_LastFilterString As String
Private m_FilterValuesChangedCount As Long

' Codes answered by the FilterCriteriaRequest handler
Private Const FixedCriteriaCode As String = "X"          ' Criteria = "X = 1"
Private Const EmptyCriteriaCode As String = "Empty"      ' no condition
Private Const CancelCriteriaCode As String = "Cancel"    ' Cancel = True
Private Const CustomerCriteriaCode As String = "Customer"

Private m_CriteriaRequestCount As Long
Private m_LastCriteriaRequestCode As String
Private m_LastCriteriaRequestSqlTool As SqlTools

'--------------------------------------------------------------------
' Test Preparation / Cleanup
'--------------------------------------------------------------------
Public Sub Setup()
   DoCmd.OpenForm TestFormName
   Set TestForm = Forms(TestFormName)

   Set m_FilterControlManager = New FilterControlManager
   m_FilterControlManager.ConfigSqlFormat "\#yyyy-mm-dd\#", "True", "*"
   m_FilterControlManager.FilterControls.Add "T", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix, TestForm.fctlTextFld

   m_FilterStringChangedCount = 0
   m_LastFilterString = vbNullString
   m_FilterValuesChangedCount = 0

   m_CriteriaRequestCount = 0
   m_LastCriteriaRequestCode = vbNullString
   Set m_LastCriteriaRequestSqlTool = Nothing
End Sub

Public Sub Teardown()
   Set m_LastCriteriaRequestSqlTool = Nothing
   Set m_FilterControlManager = Nothing
   Set TestForm = Nothing
   DoCmd.Close acForm, TestFormName
End Sub

'--------------------------------------------------------------------
' Events
'--------------------------------------------------------------------
Private Sub m_FilterControlManager_FilterStringChanged(ByVal NewFilterString As String)
   m_FilterStringChangedCount = m_FilterStringChangedCount + 1
   m_LastFilterString = NewFilterString
End Sub

Private Sub m_FilterControlManager_FilterValuesChanged()
   m_FilterValuesChangedCount = m_FilterValuesChangedCount + 1
End Sub

Private Sub m_FilterControlManager_FilterCriteriaRequest(ByVal Code As String, ByVal SqlTool As SqlTools, _
                                                         ByRef Criteria As String, ByRef Cancel As Boolean)
   m_CriteriaRequestCount = m_CriteriaRequestCount + 1
   m_LastCriteriaRequestCode = Code
   Set m_LastCriteriaRequestSqlTool = SqlTool

   Select Case Code
      Case FixedCriteriaCode
         Criteria = "X = 1"
      Case CancelCriteriaCode
         Cancel = True
      Case CustomerCriteriaCode
         Criteria = CreateCustomerCriteria(SqlTool)
   End Select
End Sub

' Recipe example: list item -> ID, typed text -> name pattern
Private Function CreateCustomerCriteria(ByVal SqlTool As SqlTools) As String

   With TestForm.fctlBooleanFld
      If IsNull(.Value) Then
         Exit Function
      End If
      If .ListIndex >= 0 Then
         CreateCustomerCriteria = SqlTool.BuildCriteria("CustomerID", SQL_Numeric, SQL_Equal, .Column(0))
      Else
         CreateCustomerCriteria = SqlTool.BuildCriteria("CustomerName", SQL_Text, SQL_Like + SQL_SplitValueToArray, .Value)
      End If
   End With

End Function

'--------------------------------------------------------------------
' Tests
'--------------------------------------------------------------------

Public Sub ApplyFilter_ValueSetByCode_RaisesFilterStringChanged()

   TestForm.fctlTextFld.Value = "abc"

   m_FilterControlManager.ApplyFilter

   Assert.That m_FilterStringChangedCount, Iz.EqualTo(1)
   Assert.That m_LastFilterString, Iz.EqualTo("(T Like 'abc*')")

End Sub

Public Sub AutoFilterOn_SetTrue_AppliesFilterAtOnce()

   TestForm.fctlTextFld.Value = "abc"

   m_FilterControlManager.AutoFilterOn = True

   Assert.That m_FilterStringChangedCount, Iz.EqualTo(1)
   Assert.That m_LastFilterString, Iz.EqualTo("(T Like 'abc*')")

End Sub

Public Sub SetValueByCode_AutoFilterOn_RaisesNoEvent()

   m_FilterControlManager.AutoFilterOn = True

   TestForm.fctlTextFld.Value = "abc"

   Assert.That m_FilterValuesChangedCount, Iz.EqualTo(0)
   Assert.That m_FilterStringChangedCount, Iz.EqualTo(1)   ' only from AutoFilterOn = True
   Assert.That m_LastFilterString, Iz.StringCompare(StringCompareMode_vbNullStringEqualEmptyString).EqualTo(vbNullString)

End Sub

Public Sub RemoveFilter_WithFilterString_ClearsControlsAndPassesFilterString()

   TestForm.fctlTextFld.Value = "abc"

   m_FilterControlManager.RemoveFilter "1=0"

   Assert.That m_LastFilterString, Iz.EqualTo("1=0")
   Assert.That IsNull(TestForm.fctlTextFld.Value), Iz.EqualTo(True)
   Assert.That m_FilterValuesChangedCount, Iz.EqualTo(0)

End Sub

Public Sub RemoveFilter_WithoutFilterString_PassesEmptyFilterString()

   TestForm.fctlTextFld.Value = "abc"
   m_FilterControlManager.ApplyFilter

   m_FilterControlManager.RemoveFilter

   Assert.That m_FilterStringChangedCount, Iz.EqualTo(2)
   Assert.That m_LastFilterString, Iz.EqualTo(vbNullString)

End Sub

'--------------------------------------------------------------------
' Tests: FilterCriteriaRequest
'--------------------------------------------------------------------

Public Sub CreateFilterString_CriteriaRequest_InsertsCriteria()

   TestForm.fctlTextFld.Value = "abc"
   m_FilterControlManager.FilterControls.AddCriteriaRequest FixedCriteriaCode

   Assert.That m_FilterControlManager.CreateFilterString, Iz.EqualTo("(T Like 'abc*') And (X = 1)")

End Sub

Public Sub CreateFilterString_CriteriaRequestEmpty_AddsNoCondition()

   TestForm.fctlTextFld.Value = "abc"
   m_FilterControlManager.FilterControls.AddCriteriaRequest EmptyCriteriaCode

   Assert.That m_FilterControlManager.CreateFilterString, Iz.EqualTo("(T Like 'abc*')")
   Assert.That m_CriteriaRequestCount, Iz.EqualTo(1)

End Sub

Public Sub CreateFilterString_CriteriaRequest_EventGetsCodeAndSqlToolOfManager()

   m_FilterControlManager.FilterControls.AddCriteriaRequest FixedCriteriaCode

   m_FilterControlManager.CreateFilterString

   Assert.That m_LastCriteriaRequestCode, Iz.EqualTo(FixedCriteriaCode)
   Assert.IsTrue m_LastCriteriaRequestSqlTool Is m_FilterControlManager.SqlTool

End Sub

Public Sub CreateFilterString_CriteriaRequestWithTwoControls_RequestsOnce()

   m_FilterControlManager.FilterControls.AddCriteriaRequest FixedCriteriaCode, TestForm.fctlNumIntFld, TestForm.fctlNumDecFld

   Assert.That m_FilterControlManager.CreateFilterString, Iz.EqualTo("(X = 1)")
   Assert.That m_CriteriaRequestCount, Iz.EqualTo(1)

End Sub

Public Sub CreateFilterString_CriteriaRequestInOrGroup_KeepsPlaceInGroup()

   TestForm.fctlTextFld.Value = "abc"
   TestForm.fctlNumIntFld.Value = 123

   With m_FilterControlManager.FilterControls.AddGroup(SQL_Or)
      .Add "N", SQL_Numeric, SQL_Equal, TestForm.fctlNumIntFld
      .AddCriteriaRequest FixedCriteriaCode
   End With

   Assert.That m_FilterControlManager.CreateFilterString, Iz.EqualTo("(T Like 'abc*') And ((N = 123) Or (X = 1))")

End Sub

Public Sub CreateFilterString_CriteriaRequestInSubSelect_KeepsPlaceInSubSelect()

   With m_FilterControlManager.FilterControls.AddSubSelectCriteria("ID", SQL_In, "Select ID From Tab123", True)
      .AddCriteriaRequest FixedCriteriaCode
   End With

   Assert.That m_FilterControlManager.CreateFilterString, Iz.EqualTo("(ID In (Select ID From Tab123 Where (X = 1)))")

End Sub

Public Sub CreateFilterString_CriteriaRequestCanceled_RaisesCanceledError()

   m_FilterControlManager.FilterControls.AddCriteriaRequest CancelCriteriaCode

   Assert.Throws FilterControlError.FilterControlError_CriteriaRequestCanceled
   m_FilterControlManager.CreateFilterString

End Sub

Public Sub TryCreateFilterString_CriteriaRequestCanceled_ReturnsFalseAndEmptyString()

   Dim FilterString As String

   TestForm.fctlTextFld.Value = "abc"
   m_FilterControlManager.FilterControls.AddCriteriaRequest CancelCriteriaCode

   Assert.IsFalse m_FilterControlManager.TryCreateFilterString(FilterString)
   Assert.That FilterString, Iz.StringCompare(StringCompareMode_vbNullStringEqualEmptyString).EqualTo(vbNullString)

End Sub

Public Sub TryCreateFilterString_CriteriaRequest_ReturnsTrueAndFilterString()

   Dim FilterString As String

   m_FilterControlManager.FilterControls.AddCriteriaRequest FixedCriteriaCode

   Assert.IsTrue m_FilterControlManager.TryCreateFilterString(FilterString)
   Assert.That FilterString, Iz.EqualTo("(X = 1)")

End Sub

Public Sub ApplyFilter_CriteriaRequestCanceled_RaisesNoFilterStringChanged()

   m_FilterControlManager.FilterControls.AddCriteriaRequest CancelCriteriaCode

   m_FilterControlManager.ApplyFilter

   Assert.That m_CriteriaRequestCount, Iz.EqualTo(1)
   Assert.That m_FilterStringChangedCount, Iz.EqualTo(0)

End Sub

Public Sub AutoFilterOn_CriteriaRequestCanceled_RaisesNoFilterStringChanged()

   m_FilterControlManager.FilterControls.AddCriteriaRequest CancelCriteriaCode

   m_FilterControlManager.AutoFilterOn = True

   Assert.That m_CriteriaRequestCount, Iz.EqualTo(1)
   Assert.That m_FilterStringChangedCount, Iz.EqualTo(0)

End Sub

Public Sub RemoveFilter_CriteriaRequestWithControl_ClearsControl()

   TestForm.fctlNumIntFld.Value = 123
   m_FilterControlManager.FilterControls.AddCriteriaRequest FixedCriteriaCode, TestForm.fctlNumIntFld

   m_FilterControlManager.RemoveFilter

   Assert.IsTrue IsNull(TestForm.fctlNumIntFld.Value)

End Sub

Public Sub CreateFilterString_CustomerListItem_FiltersById()

   TestForm.fctlBooleanFld.Value = -1
   m_FilterControlManager.FilterControls.AddCriteriaRequest CustomerCriteriaCode, TestForm.fctlBooleanFld

   Assert.That m_FilterControlManager.CreateFilterString, Iz.EqualTo("(CustomerID = -1)")

End Sub

Public Sub CreateFilterString_CustomerTypedText_FiltersByNamePattern()

   TestForm.fctlBooleanFld.Value = "Mue*"
   m_FilterControlManager.FilterControls.AddCriteriaRequest CustomerCriteriaCode, TestForm.fctlBooleanFld

   Assert.That m_FilterControlManager.CreateFilterString, Iz.EqualTo("(CustomerName Like 'Mue*')")

End Sub
