VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FilterControlManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Class: form.filter.FilterControlManager
'---------------------------------------------------------------------------------------
'
' Build filter string with form controls
'
' Author:
'     Josef Poetzl
'
'---------------------------------------------------------------------------------------

'---------------------------------------------------------------------------------------
'<codelib>
'  <file>form/filter/FilterControlManager.cls</file>
'  <license>_codelib/license.bas</license>
'  <use>form/filter/FilterControlCollection.cls</use>
'  <use>data/FilterStringBuilder.cls</use>
'  <test>_test/form/filter/FilterControlManagerTests.cls</test>
'  <test>_test/form/filter/FilterFormPatternTests.cls</test>
'  <description>Builds a form filter from filter controls (e.g. in the form header) and applies or removes it, optionally on every change</description>
'</codelib>
'---------------------------------------------------------------------------------------
'
Option Compare Database
Option Explicit

Private m_SqlTool As SqlTools
Private WithEvents m_FilterControls As FilterControlCollection
Attribute m_FilterControls.VB_VarHelpID = -1
Private m_AutoFilterModeOn As Boolean

Public Event FilterStringChanged(ByVal NewFilterString As String)
Public Event FilterValuesChanged()
Public Event FilterValueRequest(ByVal FilterValueCode As String, ByRef FilterValue As String)

'---------------------------------------------------------------------------------------
' Event: FilterCriteriaRequest
'---------------------------------------------------------------------------------------
'
' Let the form supply a condition added with FilterControlCollection.AddCriteriaRequest
'
' Parameters:
'     Code     - Code of the requested condition
'     Criteria - (ByRef) condition; empty string: no condition
'     Cancel   - (ByRef) True: do not filter
'
' Remarks:
'     Build the condition with SqlTool of the manager (e.g. SqlTool.BuildCriteria), so it uses
'     the configured SQL format. Do not change the settings of this instance.
'     Cancel = True: ApplyFilter (and the auto filter mode) ends without raising FilterStringChanged,
'     CreateFilterString raises FilterControlError_CriteriaRequestCanceled,
'     TryCreateFilterString returns False. The manager shows no message.
'     With several event handlers each one sees the values set before:
'     set Criteria only if it is still empty and do not reset Cancel.
'     The event handler handles its own errors: an error in it does not reach the caller of
'     ApplyFilter or CreateFilterString. On an error show the message and set Cancel = True.
'
'---------------------------------------------------------------------------------------
Public Event FilterCriteriaRequest(ByVal Code As String, _
                                   ByRef Criteria As String, ByRef Cancel As Boolean)

Private Sub Class_Initialize()
   Set m_FilterControls = New FilterControlCollection
End Sub

Private Sub Class_Terminate()
   Set m_FilterControls = Nothing
End Sub

Friend Property Get SqlTool() As SqlTools
   If m_SqlTool Is Nothing Then
      Set m_SqlTool = SqlTools.Clone
   End If
   Set SqlTool = m_SqlTool
End Property

Friend Property Set SqlTool(ByVal NewRef As SqlTools)
   Set m_SqlTool = NewRef
End Property

Friend Sub ConfigSqlFormat(ByVal SqlDateFormat As String, _
                           ByVal SqlBooleanTrueString As String, _
                           ByVal SqlWildCardString As String)
   
   If m_SqlTool Is Nothing Then
      Set m_SqlTool = SqlTools.NewInstance(SqlDateFormat, SqlBooleanTrueString, SqlWildCardString)
      Exit Sub
   End If

   With SqlTool
      .SqlDateFormat = SqlDateFormat
      .SqlBooleanTrueString = SqlBooleanTrueString
      .SqlWildCardString = SqlWildCardString
   End With

End Sub

Public Property Get FilterControls() As FilterControlCollection
   Set FilterControls = m_FilterControls
End Property

'---------------------------------------------------------------------------------------
' Function: CreateFilterString
'---------------------------------------------------------------------------------------
'
' Build the filter string from the filter controls
'
' Returns:
'     String
'
' Remarks:
'     Raises FilterControlError_CriteriaRequestCanceled if a FilterCriteriaRequest handler
'     sets Cancel = True. Use TryCreateFilterString to detect this without an error.
'
'---------------------------------------------------------------------------------------
Public Function CreateFilterString() As String

   CreateFilterString = FilterControls.CriteriaString(SqlTool)

End Function

'---------------------------------------------------------------------------------------
' Function: TryCreateFilterString
'---------------------------------------------------------------------------------------
'
' Build the filter string from the filter controls without raising an error on Cancel
'
' Parameters:
'     FilterString - (ByRef) filter string; empty string if canceled
'
' Returns:
'     Boolean - False if a FilterCriteriaRequest handler set Cancel = True
'
' Remarks:
'     All other errors are passed on to the caller.
'
'---------------------------------------------------------------------------------------
Public Function TryCreateFilterString(ByRef FilterString As String) As Boolean

On Error GoTo HandleErr

   FilterString = CreateFilterString
   TryCreateFilterString = True

ExitHere:
   Exit Function

HandleErr:
   If Err.Number = FilterControlError.FilterControlError_CriteriaRequestCanceled Then
      FilterString = vbNullString
      Resume ExitHere
   End If
   Err.Raise Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext

End Function

Private Sub m_FilterControls_FilterValueRequest(ByVal FilterValueCode As String, ByRef FilterValue As String)
   RaiseEvent FilterValueRequest(FilterValueCode, FilterValue)
End Sub

Private Sub m_FilterControls_FilterCriteriaRequest(ByVal Code As String, _
                                                  ByRef Criteria As String, ByRef Cancel As Boolean)
   RaiseEvent FilterCriteriaRequest(Code, Criteria, Cancel)
End Sub

Private Sub m_FilterControls_FilterValuesChanged()
   RaiseEvent FilterValuesChanged
   UseAutoFilterMode
End Sub

Public Property Get AutoFilterOn() As Boolean
   AutoFilterOn = m_AutoFilterModeOn
End Property

Public Property Let AutoFilterOn(ByVal NewValue As Boolean)
   SetAutoFilterModeOn NewValue, True
End Property

'---------------------------------------------------------------------------------------
' Sub: SetAutoFilterModeOn
'---------------------------------------------------------------------------------------
'
' Switch the auto filter mode on or off
'
' Parameters:
'     NewValue                - True: apply the filter on every change of the filter values
'     CallUseAutoFilterMode   - True (default): apply the filter at once if the mode is on;
'                               False: only set the mode, e.g. while the form is being initialised
'
' Remarks:
'     AutoFilterOn = NewValue is the same as SetAutoFilterModeOn NewValue, True
'
'---------------------------------------------------------------------------------------
Public Sub SetAutoFilterModeOn(ByVal NewValue As Boolean, Optional ByVal CallUseAutoFilterMode As Boolean = True)
   m_AutoFilterModeOn = NewValue
   If CallUseAutoFilterMode Then UseAutoFilterMode
End Sub

Public Sub UseAutoFilterMode()
   If m_AutoFilterModeOn Then
      ApplyFilter
   End If
End Sub

Public Sub UseFilter()
' DEPRECATED --> New: ApplyFilter
   Stop
   ApplyFilter
End Sub

Public Sub ApplyFilter()

   Dim NewFilterString As String
   If Not TryCreateFilterString(NewFilterString) Then
      Exit Sub
   End If

   RaiseEvent FilterStringChanged(NewFilterString)
   
End Sub

Public Sub RemoveFilter(Optional ByVal NewFilterString As String = vbNullString)
   
   FilterControls.RemoveFilterValues False
   RaiseEvent FilterStringChanged(NewFilterString)
   
End Sub
