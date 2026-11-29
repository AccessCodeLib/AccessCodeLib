VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "NetComDomainTests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Compare Text
Option Explicit

'---------------------------------------------------------------------------------------
' Class: _test.com.NetComDomainTests
' AccUnit:TestClass
'---------------------------------------------------------------------------------------
'
' Test class for NetComDomain
'
' Uses System.Collections.ArrayList from mscorlib of the .NET Framework 4
' (COM visible, available on every Windows with .NET Framework 4).
'
'---------------------------------------------------------------------------------------

'---------------------------------------------------------------------------------------
'<codelib>
'  <file>_test/com/NetComDomainTests.cls</file>
'  <license>_codelib/license.bas</license>
'  <use>com/NetComDomain.cls</use>
'</codelib>
'---------------------------------------------------------------------------------------

Private Const TestNameSpace As String = "System.Collections"
Private Const TestClassName As String = "ArrayList"

Private m_NetComDomain As NetComDomain

'--------------------------------------------------------------------
' Test Preparation / Cleanup
'--------------------------------------------------------------------
Public Sub Setup()
   Set m_NetComDomain = New NetComDomain
End Sub

Public Sub TearDown()
   Set m_NetComDomain = Nothing
End Sub

'--------------------------------------------------------------------
' Tests
'--------------------------------------------------------------------

Public Sub CreateObject_ArrayListFromMscorlib_ReturnsUsableObject()

   Dim List As Object

   Set List = m_NetComDomain.CreateObject(TestClassName, TestNameSpace, MscorlibFile)
   List.Add "a"
   List.Add "b"

   Assert.That List.Count, Iz.EqualTo(2)

End Sub

' assumption: a class name including its namespace works without DefaultNameSpace
Public Sub CreateObject_FullClassNameWithoutNameSpace_ReturnsUsableObject()

   Dim List As Object

   Set List = m_NetComDomain.CreateObject(TestNameSpace & "." & TestClassName, , MscorlibFile)
   List.Add "a"

   Assert.That List.Count, Iz.EqualTo(1)

End Sub

' assumption: the parameters DefaultNameSpace and LibraryFile are kept for later calls
Public Sub CreateObject_ParametersPassed_StoredInProperties()

   m_NetComDomain.CreateObject TestClassName, TestNameSpace, MscorlibFile

   Assert.That m_NetComDomain.DefaultNameSpace, Iz.EqualTo(TestNameSpace)
   Assert.That m_NetComDomain.LibraryFile, Iz.EqualTo(MscorlibFile)

End Sub

' assumption: the parameters DefaultNameSpace and LibraryFile are kept for later calls
Public Sub CreateObject_SecondCallWithoutParameters_UsesStoredValues()

   Dim List As Object

   m_NetComDomain.CreateObject TestClassName, TestNameSpace, MscorlibFile
   Set List = m_NetComDomain.CreateObject(TestClassName)
   List.Add "a"

   Assert.That List.Count, Iz.EqualTo(1)

End Sub

Public Sub CreateObject_PropertiesSetBefore_ReturnsUsableObject()

   Dim List As Object

   m_NetComDomain.DefaultNameSpace = TestNameSpace
   m_NetComDomain.LibraryFile = MscorlibFile
   Set List = m_NetComDomain.CreateObject(TestClassName)
   List.Add "a"

   Assert.That List.Count, Iz.EqualTo(1)

End Sub

Public Sub CreateObject_TwoCalls_ReturnsIndependentObjects()

   Dim List1 As Object
   Dim List2 As Object

   Set List1 = m_NetComDomain.CreateObject(TestClassName, TestNameSpace, MscorlibFile)
   Set List2 = m_NetComDomain.CreateObject(TestClassName)
   List1.Add "a"

   Assert.That List2.Count, Iz.EqualTo(0)

End Sub

' assumption: an error is raised (error number not specified)
Public Sub CreateObject_ClassNameWithoutAnyNameSpace_RaisesError()

   m_NetComDomain.LibraryFile = MscorlibFile

   Assert.That CreateObjectRaisesError(TestClassName), Iz.EqualTo(True)

End Sub

' assumption: an error is raised (error number not specified)
Public Sub CreateObject_LibraryFileNotFound_RaisesError()

   m_NetComDomain.DefaultNameSpace = TestNameSpace
   m_NetComDomain.LibraryFile = Environ$("TEMP") & "\NetComDomainTests_NotExisting.dll"

   Assert.That CreateObjectRaisesError(TestClassName), Iz.EqualTo(True)

End Sub

' assumption: an error is raised (error number not specified)
Public Sub CreateObject_UnknownClass_RaisesError()

   m_NetComDomain.DefaultNameSpace = TestNameSpace
   m_NetComDomain.LibraryFile = MscorlibFile

   Assert.That CreateObjectRaisesError("NotExistingClass"), Iz.EqualTo(True)

End Sub

'AccUnit:Row("C:\Lib\Test.dll").Name("Path")
'AccUnit:Row("").Name("Empty")
Public Sub LibraryFile_Let_GetReturnsValue(ByVal FilePath As String)

   m_NetComDomain.LibraryFile = FilePath

   Assert.That m_NetComDomain.LibraryFile, Iz.EqualTo(FilePath)

End Sub

Public Sub LibraryFile_Get_NewInstance_ReturnsEmptyString()
   Assert.That m_NetComDomain.LibraryFile & "", Iz.EqualTo("")
End Sub

'AccUnit:Row("System.Collections").Name("Namespace")
'AccUnit:Row("").Name("Empty")
Public Sub DefaultNameSpace_Let_GetReturnsValue(ByVal NameSpace As String)

   m_NetComDomain.DefaultNameSpace = NameSpace

   Assert.That m_NetComDomain.DefaultNameSpace, Iz.EqualTo(NameSpace)

End Sub

Public Sub DefaultNameSpace_Get_NewInstance_ReturnsEmptyString()
   Assert.That m_NetComDomain.DefaultNameSpace & "", Iz.EqualTo("")
End Sub

'--------------------------------------------------------------------
' Helpers
'--------------------------------------------------------------------

Private Function MscorlibFile() As String
#If Win64 Then
   MscorlibFile = Environ$("windir") & "\Microsoft.NET\Framework64\v4.0.30319\mscorlib.dll"
#Else
   MscorlibFile = Environ$("windir") & "\Microsoft.NET\Framework\v4.0.30319\mscorlib.dll"
#End If
End Function

Private Function CreateObjectRaisesError(ByVal ClassIdentifier As String) As Boolean

   Dim CreatedObject As Object

On Error Resume Next
   Set CreatedObject = m_NetComDomain.CreateObject(ClassIdentifier)
   CreateObjectRaisesError = (Err.Number <> 0)
   Err.Clear

End Function
