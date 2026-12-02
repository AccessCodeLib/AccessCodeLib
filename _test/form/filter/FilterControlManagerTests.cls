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
' AccUnit test class for FilterControlManager: events, apply and remove filter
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
End Sub

Public Sub Teardown()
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
