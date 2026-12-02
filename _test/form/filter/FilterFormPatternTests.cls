VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FilterFormPatternTests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Class: _test.form.filter.FilterFormPatternTests
' AccUnit:TestClass
'---------------------------------------------------------------------------------------
'
' AccUnit tests for the form code of the recipe _codelib/recipes/filter-form.md:
' open the form hidden, set the filter controls, read the filter string directly
'
'---------------------------------------------------------------------------------------

'---------------------------------------------------------------------------------------
'<codelib>
'  <file>_test/form/filter/FilterFormPatternTests.cls</file>
'  <license>_codelib/license.bas</license>
'  <use>_test/form/filter/FilterFormPatternTestForm.frm</use>
'</codelib>
'---------------------------------------------------------------------------------------
'
Option Compare Text
Option Explicit

Private m_Form As Form_FilterFormPatternTestForm

'--------------------------------------------------------------------
' Test Preparation / Cleanup
'--------------------------------------------------------------------
Public Sub Setup()
   Set m_Form = New Form_FilterFormPatternTestForm   ' opens hidden, Form_Load runs
End Sub

Public Sub Teardown()
   Set m_Form = Nothing                               ' closes this form instance
End Sub

'--------------------------------------------------------------------
' Tests
'--------------------------------------------------------------------

Public Sub FilterControlManager_TextAndNumber_CreateFilterString()

   m_Form.fctlTextFld.Value = "abc"
   m_Form.fctlNumIntFld.Value = 5

   Assert.That m_Form.FilterControlManager.CreateFilterString, Iz.EqualTo("(T Like 'abc*') And (N = 5)")

End Sub

Public Sub GetFilterString_TextAndNumber_ReturnsFilterString()

   m_Form.fctlTextFld.Value = "abc"
   m_Form.fctlNumIntFld.Value = 5

   Assert.That m_Form.GetFilterString, Iz.EqualTo("(T Like 'abc*') And (N = 5)")

End Sub

Public Sub GetFilterString_DateToOnly_IncludesWholeDay()

   m_Form.fctlDateFldMax.Value = #3/12/2003#

   Assert.That m_Form.GetFilterString, Iz.EqualTo("(D < #2003-03-13#)")

End Sub

Public Sub FilterString_EmptyControls_ReturnsEmptyString()

   Assert.That m_Form.FilterControlManager.CreateFilterString, Iz.StringCompare(StringCompareMode_vbNullStringEqualEmptyString).EqualTo(vbNullString)
   Assert.That m_Form.GetFilterString, Iz.StringCompare(StringCompareMode_vbNullStringEqualEmptyString).EqualTo(vbNullString)

End Sub

Public Sub CheckDateRange_FromAfterTo_ReturnsFalseWithMessage()

   Dim CheckMessage As String
   m_Form.fctlDateFldMin.Value = #12/31/2023#
   m_Form.fctlDateFldMax.Value = #1/1/2020#

   Assert.That m_Form.CheckDateRange(CheckMessage), Iz.EqualTo(False)
   Assert.That Len(CheckMessage) > 0, Iz.EqualTo(True)

End Sub

Public Sub CheckDateRange_ValidRange_ReturnsTrue()

   Dim CheckMessage As String
   m_Form.fctlDateFldMin.Value = #1/1/2020#
   m_Form.fctlDateFldMax.Value = #12/31/2023#

   Assert.That m_Form.CheckDateRange(CheckMessage), Iz.EqualTo(True)

End Sub

Public Sub ApplyFilter_ValueSetByCode_SetsFormFilter()

   m_Form.fctlTextFld.Value = "abc"

   m_Form.FilterControlManager.ApplyFilter

   Assert.That m_Form.Filter, Iz.EqualTo("(T Like 'abc*')")

End Sub

Public Sub RemoveFilter_AfterApplyFilter_ClearsFilterAndControls()

   m_Form.fctlTextFld.Value = "abc"
   m_Form.FilterControlManager.ApplyFilter

   m_Form.FilterControlManager.RemoveFilter

   Assert.That m_Form.Filter, Iz.StringCompare(StringCompareMode_vbNullStringEqualEmptyString).EqualTo(vbNullString)
   Assert.That IsNull(m_Form.fctlTextFld.Value), Iz.EqualTo(True)

End Sub
