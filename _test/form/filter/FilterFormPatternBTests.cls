VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FilterFormPatternBTests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Class: _test.form.filter.FilterFormPatternBTests
' AccUnit:TestClass
'---------------------------------------------------------------------------------------
'
' AccUnit tests for the form code of the recipe _codelib/recipes/filter-form.md, variant B (FilterStringBuilder):
' open the form hidden, set the filter controls, read the filter string directly. Variant A: FilterFormPatternTests
'
'---------------------------------------------------------------------------------------

'---------------------------------------------------------------------------------------
'<codelib>
'  <file>_test/form/filter/FilterFormPatternBTests.cls</file>
'  <license>_codelib/license.bas</license>
'  <use>_test/form/filter/FilterFormPatternBTestForm.frm</use>
'</codelib>
'---------------------------------------------------------------------------------------
'
Option Compare Text
Option Explicit

Private Const TestFormName As String = "FilterFormPatternBTestForm"

Private m_Form As Form_FilterFormPatternBTestForm

'--------------------------------------------------------------------
' Test Preparation / Cleanup
'--------------------------------------------------------------------
Public Sub Setup()
   DoCmd.OpenForm TestFormName, acNormal, , , , acHidden
   Set m_Form = Forms(TestFormName)
End Sub

Public Sub Teardown()
   Set m_Form = Nothing
   DoCmd.Close acForm, TestFormName                         ' unloads as in use
End Sub

'--------------------------------------------------------------------
' Tests
'--------------------------------------------------------------------

Public Sub GetFilterString_TextAndNumber_ReturnsFilterString()

   m_Form.fctlTextFld.Value = "abc"
   m_Form.fctlNumIntFld.Value = 5

   Assert.That m_Form.GetFilterString, Iz.EqualTo("(T Like 'abc*') And (N = 5)")

End Sub

Public Sub GetFilterString_DateToOnly_IncludesWholeDay()

   m_Form.fctlDateFldMax.Value = #3/12/2003#

   Assert.That m_Form.GetFilterString, Iz.EqualTo("(D < #2003-03-13#)")

End Sub

Public Sub GetFilterString_EmptyControls_ReturnsEmptyString()

   Assert.That m_Form.GetFilterString, Iz.StringCompare(StringCompareMode_vbNullStringEqualEmptyString).EqualTo(vbNullString)

End Sub

Public Sub RefreshFilter_ValueSetByCode_SetsFormFilter()

   m_Form.fctlTextFld.Value = "abc"

   m_Form.RefreshFilter

   Assert.That m_Form.Filter, Iz.EqualTo("(T Like 'abc*')")

End Sub

Public Sub RemoveFilter_AfterRefreshFilter_ClearsFilterAndControls()

   m_Form.fctlTextFld.Value = "abc"
   m_Form.RefreshFilter

   m_Form.RemoveFilter

   Assert.That m_Form.Filter, Iz.StringCompare(StringCompareMode_vbNullStringEqualEmptyString).EqualTo(vbNullString)
   Assert.That IsNull(m_Form.fctlTextFld.Value), Iz.EqualTo(True)

End Sub

Public Sub CheckDateRange_FromAfterTo_ReturnsFalseWithMessage()

   Dim CheckMessage As String
   m_Form.fctlDateFldMin.Value = #12/31/2023#
   m_Form.fctlDateFldMax.Value = #1/1/2020#

   Assert.That m_Form.CheckDateRange(CheckMessage), Iz.EqualTo(False)
   Assert.That Len(CheckMessage) > 0, Iz.EqualTo(True)

End Sub
