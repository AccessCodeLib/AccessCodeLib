VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SqlToolsBuildCriteriaTests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Class: _test.data.SqlToolsBuildCriteriaTests
' AccUnit:TestClass
'---------------------------------------------------------------------------------------
'
' AccUnit test class for SqlTools.BuildCriteria
'
'---------------------------------------------------------------------------------------

'---------------------------------------------------------------------------------------
'<codelib>
'  <file>_test/data/SqlToolsBuildCriteriaTests.cls</file>
'  <license>_codelib/license.bas</license>
'  <use>data/SqlTools.cls</use>
'</codelib>
'---------------------------------------------------------------------------------------
'
Option Compare Text
Option Explicit

Private m_SqlTools As SqlTools

Public Sub Setup()
   Set m_SqlTools = New SqlTools
End Sub

Public Sub Teardown()
   Set m_SqlTools = Nothing
End Sub

Private Property Get DaoTools() As SqlTools
   Set DaoTools = m_SqlTools.Clone("\#yyyy-mm-dd\#", "True", "*")
End Property

Private Property Get TSqlTools() As SqlTools
   Set TSqlTools = m_SqlTools.Clone("'yyyymmdd'", "1", "%")
End Property

'--------------------------------------------------------------------
' Tests
'--------------------------------------------------------------------


Public Sub BuildCriteria_IgnoreAll_ReturnEmptyString()

   Dim Actual As String

   Actual = SqlTools.BuildCriteria("F", SQL_Text, [_IgnoreAll], 1, 2)
   Assert.That "" & Actual, Iz.Empty

End Sub

'AccUnit:Row(2, Null, Null, Null, "", "").Name("Empty")
'AccUnit:Row(2, "a", Null, Null, "F = 'a'", "F = 'a'").Name("Equal")
'AccUnit:Row(2+8, "a", Null, Null, "F >= 'a'", "F >= 'a'").Name("Equal+GreaterThan")
'AccUnit:Row(2+4, "a", Null, Null, "F <= 'a'", "F <= 'a'").Name("Equal+LessThan")
'AccUnit:Row(256, "a", Null, Null, "F = 'a'", "F Like 'a'").Name("Like without *")
'AccUnit:Row(256, "a*", Null, Null, "F Like 'a*'", "F Like 'a%'").Name("Like+*")
'AccUnit:Row(256, "a[*]", Null, Null, "F = 'a*'", "F Like 'a[*]'").Name("Like+[*]")
'AccUnit:Row(256, "a?", Null, Null, "F Like 'a?'", "F Like 'a_'").Name("Like+?")
'AccUnit:Row(256, "a#", Null, Null, "F Like 'a#'", "F Like 'a[0-9]'").Name("Like+#")
'AccUnit:Row(256, "a[bc]", Null, Null, "F Like 'a[bc]'", "F Like 'a[bc]'").Name("Like+[charlist]")
'AccUnit:Row(256, "a[!b]", Null, Null, "F Like 'a[!b]'", "F Like 'a[^b]'").Name("Like+[!charlist]")
'AccUnit:Row(256, "a[^b]", Null, Null, "F Like 'a[^b]'", "F Like 'a[b^]'").Name("Like+[^charlist]")
'AccUnit:Row(256, "a[^]", Null, Null, "F Like 'a[^]'", "F Like 'a^'").Name("Like+[^]")
'AccUnit:Row(256, "a[a-c]", Null, Null, "F Like 'a[a-c]'", "F Like 'a[a-c]'").Name("Like+[range]")
'AccUnit:Row(256, "a[?]", Null, Null, "F = 'a?'", "F Like 'a[?]'").Name("Like+[?]")
'AccUnit:Row(256, "a[#]", Null, Null, "F = 'a#'", "F Like 'a[#]'").Name("Like+[#]")
'AccUnit:Row(256, "a[[]", Null, Null, "F = 'a['", "F Like 'a[[]'").Name("Like+[[]")
'AccUnit:Row(256, "a[?]*", Null, Null, "F Like 'a[?]*'", "F Like 'a[?]%'").Name("Like+[?]+*")
'AccUnit:Row(256, "a_b*", Null, Null, "F Like 'a_b*'", "F Like 'a_b%'").Name("Like+_")
'AccUnit:Row(256, "5%*", Null, Null, "F Like '5%*'", "F Like '5%%'").Name("Like+%")
'AccUnit:Row(256, "a_", Null, Null, "F = 'a_'", "F Like 'a_'").Name("Like+_ without *")
'AccUnit:Row(256, "a[_]", Null, Null, "F Like 'a[_]'", "F Like 'a[_]'").Name("Like+[_]")
'AccUnit:Row(256, "5[%]", Null, Null, "F Like '5[%]'", "F Like '5[%]'").Name("Like+[%]")
'AccUnit:Row(256, "a[b", Null, Null, "F Like 'a[b'", "F Like 'a[[]b'").Name("Like+unclosed [")
'AccUnit:Row(256+2048, "a?", Null, Null, "F Like 'a?*'", "F Like 'a_%'").Name("Like+?+WildCardSuffix")
'AccUnit:Row(256+2048, "a", Null, Null, "F Like 'a*'", "F Like 'a%'").Name("Like+WildCardSuffix")
'AccUnit:Row(256+4096, "a", Null, Null, "F Like '*a'", "F Like '%a'").Name("Like+WildCardPrefix")
'AccUnit:Row(256+2048+4096, "a", Null, Null, "F Like '*a*'", "F Like '%a%'").Name("Like+WildCardSuffix+Prefix")
'AccUnit:Row(512, "a", "d", Null, "F Between 'a' And 'd'", "F Between 'a' And 'd'").Name("Between")
'AccUnit:Row(512, "a", Null, Null, "F >= 'a'", "F >= 'a'").Name("Between+V2=Null")
'AccUnit:Row(512, Null, "d", Null, "F <= 'd'", "F <= 'd'").Name("Between+V1=Null")
'AccUnit:Row(1 + 256, "d", Null, Null, "F <> 'd'", "F Not Like 'd'").Name("not like")
'AccUnit:Row(1 + 256, "d?", Null, Null, "F Not Like 'd?'", "F Not Like 'd_'").Name("not like+?")
'AccUnit:Row(1 + 512, "a", "d", Null, "F < 'a' And F > 'd'", "F < 'a' And F > 'd'").Name("Not Between")
'AccUnit:Row(1+2, "a", Null, Null, "F <> 'a'", "F <> 'a'").Name("Not Equal")
'AccUnit:Row(1+2+4, "a", Null, Null, "F > 'a'", "F > 'a'").Name("Not <=")
'AccUnit:Row(1+4, "a", Null, Null, "F >= 'a'", "F >= 'a'").Name("Not <")
'AccUnit:Row(1+2+8, "a", Null, Null, "F < 'a'", "F < 'a'").Name("Not >=")
'AccUnit:Row(67586, "a", Null, Null, "F = 'a*'", "F = 'a%'").Name("Equal + SQL_Add_WildCardSuffix + SQL_UseLikeBehavior")
'AccUnit:Row(65538, "a?", Null, Null, "F = 'a?'", "F = 'a_'").Name("Equal + SQL_UseLikeBehavior + ?")
'AccUnit:Row(256+8192, "Mue* ; Mc*", Null, Null, "F Like 'Mue*' Or F Like 'Mc*'", "F Like 'Mue%' Or F Like 'Mc%'").Name("Like+SplitValueToArray")
'AccUnit:Row(256+2048+4096+8192, "urgent + phone", Null, Null, "F Like '*urgent + phone*'", "F Like '%urgent + phone%'").Name("Like+WildCardSuffix+Prefix+SplitValueToArray, + does not split text by default")
Public Sub BuildCriteria_TextFilter( _
                           ByVal RelationalOperator As SqlRelationalOperators, _
                           ByVal FilterValue As Variant, ByVal FilterValue2 As Variant, ByVal IgnoreValue As Variant, _
                           ByVal ExpectedDao As String, ByVal ExpectedTSql As String)

   Dim Actual As String

   Actual = DaoTools.BuildCriteria("F", SQL_Text, RelationalOperator, FilterValue, FilterValue2, IgnoreValue)
   Assert.That "" & Actual, Iz.EqualTo(ExpectedDao)

   Actual = TSqlTools.BuildCriteria("F", SQL_Text, RelationalOperator, FilterValue, FilterValue2, IgnoreValue)
   Assert.That "" & Actual, Iz.EqualTo(ExpectedTSql)

End Sub

'AccUnit:Row(256+2048, "a", Null, Null, "F Like 'a%'").Name("Like+WildCardSuffix")
Public Sub BuildCriteria_TextFilter_DefaultWildCardString( _
                           ByVal RelationalOperator As SqlRelationalOperators, _
                           ByVal FilterValue As Variant, ByVal FilterValue2 As Variant, ByVal IgnoreValue As Variant, _
                           ByVal Expected As String)

   Dim Actual As String

   Actual = SqlTools.BuildCriteria("F", SQL_Text, RelationalOperator, FilterValue, FilterValue2, IgnoreValue)
   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

'AccUnit:Row(2, Null, Null, Null, "").Name("Empty")
'AccUnit:Row(2, 123, Null, Null, "F = 123").Name("Equal 123")
'AccUnit:Row(1+2, 123, Null, Null, "F <> 123").Name("Not Equal")
'AccUnit:Row(2, 1.23, Null, Null, "F = 1.23").Name("Equal 1.23")
'AccUnit:Row(2+8, 123, Null, Null, "F >= 123").Name("Equal+GreaterThan")
'AccUnit:Row(2+4, 123, Null, Null, "F <= 123").Name("Equal+LessThan")
'AccUnit:Row(512, 123, 456, Null, "F Between 123 And 456").Name("Between")
'AccUnit:Row(512, 12.3, "45.*", Null, "F >= 12.3 And F < 46").Name("Between*")
'AccUnit:Row(2+2048, 12, Null, Null, "F >= 12 And F < 13").Name("Equal+*")
'AccUnit:Row(512, 123, Null, Null, "F >= 123").Name("Between+V2=Null")
'AccUnit:Row(512, Null, 456, Null, "F <= 456").Name("Between+V1=Null")
'AccUnit:Row(512+2048, Null, 45, Null, "F < 46").Name("Between+WildCardSuffix+V1=Null")
'AccUnit:Row(512+2048, 12, 45, Null, "F >= 12 And F < 46").Name("Between+WildCardSuffix")
'AccUnit:Row(512+2048, 12, Null, Null, "F >= 12").Name("Between+WildCardSuffix+V2=Null")
'AccUnit:Row(2+4+2048, -5, Null, Null, "F <= -5").Name("Equal+LessThan+WildCardSuffix negative")
'AccUnit:Row(2+4+2048, -5.3, Null, Null, "F <= -5.3").Name("Equal+LessThan+WildCardSuffix negative decimal")
'AccUnit:Row(2+2048, -5, Null, Null, "F > -6 And F <= -5").Name("Equal+WildCardSuffix negative")
'AccUnit:Row(512+2048, Null, -5, Null, "F <= -5").Name("Between+WildCardSuffix+V1=Null negative")
'AccUnit:Row(512+2048, -10, -5, Null, "F >= -10 And F <= -5").Name("Between+WildCardSuffix negative")
'AccUnit:Row(2+2048, 45.3, Null, Null, "F >= 45.3 And F < 45.4").Name("Equal+WildCardSuffix decimal")
'AccUnit:Row(2+4+2048, 45.3, Null, Null, "F < 45.4").Name("Equal+LessThan+WildCardSuffix decimal")
'AccUnit:Row(2+2048, -5.3, Null, Null, "F > -5.4 And F <= -5.3").Name("Equal+WildCardSuffix negative decimal")
'AccUnit:Row(512+2048, Null, 45.3, Null, "F < 45.4").Name("Between+WildCardSuffix+V1=Null decimal")
'AccUnit:Row(512+2048, 12.5, 45.3, Null, "F >= 12.5 And F < 45.4").Name("Between+WildCardSuffix decimal")
'AccUnit:Row(2, ">123", Null, Null, "F > 123").Name("Rel op in value: >")
'AccUnit:Row(2, "{Null}", "{Empty}", Null, "F Is Null").Name("Rel op in value: Is Null")
'AccUnit:Row(2, "1-4", Null, Null, "F Between 1 And 4").Name("Rel op in value: a-b")
'AccUnit:Row(2, "1-4*", Null, Null, "F >= 1 And F < 5").Name("Rel op in value: a-b*")
'AccUnit:Row(2, "10..20", Null, Null, "F Between 10 And 20").Name("Rel op in value: a..b")
'AccUnit:Row(2, "<=100", Null, Null, "F <= 100").Name("Rel op in value: <=")
'AccUnit:Row(2, "1,5*", Null, Null, "F >= 1.5 And F < 1.6").Name("Rel op in value: decimal*")
'AccUnit:Row(2, "*", Null, Null, "F Is Not Null").Name("* => Not Null")
'AccUnit:Row(2+16384, "{@<>5}", Null, Null, "F<>5").Name("manually expression")
Public Sub BuildCriteria_NumericFilter( _
                           ByVal RelationalOperator As SqlRelationalOperators, _
                           ByVal FilterValue As Variant, ByVal FilterValue2 As Variant, ByVal IgnoreValue As Variant, _
                           ByVal ExpectedDaoOrTSql As String)

   Dim Actual As String

   Actual = DaoTools.BuildCriteria("F", SQL_Numeric, RelationalOperator, FilterValue, FilterValue2, IgnoreValue)
   Assert.That "" & Actual, Iz.EqualTo(ExpectedDaoOrTSql)

   Actual = TSqlTools.BuildCriteria("F", SQL_Numeric, RelationalOperator, FilterValue, FilterValue2, IgnoreValue)
   Assert.That "" & Actual, Iz.EqualTo(ExpectedDaoOrTSql)

End Sub

'AccUnit:Row(2, "{@<>5}", Null, Null, "F<>5").Name("manually expression not allowed")
Public Sub BuildCriteria_NumericFilter_ThrowError( _
                           ByVal RelationalOperator As SqlRelationalOperators, _
                           ByVal FilterValue As Variant, ByVal FilterValue2 As Variant, ByVal IgnoreValue As Variant, _
                           ByVal ExpectedDaoOrTSql As String)
                           
   Dim Actual As String
   
   Assert.Throws 13
   Actual = DaoTools.BuildCriteria("F", SQL_Numeric, RelationalOperator, FilterValue, FilterValue2, IgnoreValue)
                           
End Sub

'AccUnit:Row(2, Null, Null, Null, "", "").Name("Empty")
'AccUnit:Row(2, System.Convert.ToDateTime("2014-05-16"), Null, Null, "F = #2014-05-16#", "F = '20140516'").Name("Equal")
'AccUnit:Row(2+8, System.Convert.ToDateTime("2014-05-16"), Null, Null, "F >= #2014-05-16#", "F >= '20140516'").Name("Equal+GreaterThan")
'AccUnit:Row(2+4, System.Convert.ToDateTime("2014-05-16"), Null, Null, "F <= #2014-05-16#", "F <= '20140516'").Name("Equal+LessThan")
'AccUnit:Row(2+4+2048, System.Convert.ToDateTime("2014-05-16"), Null, Null, "F < #2014-05-17#", "F < '20140517'").Name("Equal+LessThan+WildCardSuffix")
'AccUnit:Row(512, System.Convert.ToDateTime("2014-05-16"), System.Convert.ToDateTime("2014-07-18"), Null, "F Between #2014-05-16# And #2014-07-18#", "F Between '20140516' And '20140718'").Name("Between")
'AccUnit:Row(512+2048, System.Convert.ToDateTime("2014-05-16"), System.Convert.ToDateTime("2014-07-18"), Null, "F >= #2014-05-16# And F < #2014-07-19#", "F >= '20140516' And F < '20140719'").Name("Between+LessThan+WildCardSuffix")
'AccUnit:Row(512, Null, System.Convert.ToDateTime("2014-07-18"), Null, "F <= #2014-07-18#", "F <= '20140718'").Name("Between+V1=Null")
'AccUnit:Row(512+2048, Null, System.Convert.ToDateTime("2014-07-18"), Null, "F < #2014-07-19#", "F < '20140719'").Name("Between+WildCardSuffix+V1=Null")
'AccUnit:Row(512, System.Convert.ToDateTime("2014-05-16"), Null, Null, "F >= #2014-05-16#", "F >= '20140516'").Name("Between+V2=Null")
'AccUnit:Row(512+2048, System.Convert.ToDateTime("2014-05-16"), Null, Null, "F >= #2014-05-16#", "F >= '20140516'").Name("Between+WildCardSuffix+V2=Null")
'AccUnit:Row(2+4+2048, System.Convert.ToDateTime("2014-05-16 10:00"), Null, Null, "F < #2014-05-17#", "F < '20140517'").Name("Equal+LessThan+WildCardSuffix with time before noon")
'AccUnit:Row(2+4+2048, System.Convert.ToDateTime("2014-05-16 14:30"), Null, Null, "F < #2014-05-17#", "F < '20140517'").Name("Equal+LessThan+WildCardSuffix with time after noon")
'AccUnit:Row(2+2048, System.Convert.ToDateTime("2014-05-16 14:30"), Null, Null, "F >= #2014-05-16# And F < #2014-05-17#", "F >= '20140516' And F < '20140517'").Name("Equal+WildCardSuffix with time after noon")
'AccUnit:Row(512+2048, System.Convert.ToDateTime("2014-05-16"), System.Convert.ToDateTime("2014-07-18 15:00"), Null, "F >= #2014-05-16# And F < #2014-07-19#", "F >= '20140516' And F < '20140719'").Name("Between+WildCardSuffix with time")
'AccUnit:Row(512+2048, Null, System.Convert.ToDateTime("2014-07-18 15:00"), Null, "F < #2014-07-19#", "F < '20140719'").Name("Between+WildCardSuffix+V1=Null with time")
Public Sub BuildCriteria_DateFilter( _
                           ByVal RelationalOperator As SqlRelationalOperators, _
                           ByVal FilterValue As Variant, ByVal FilterValue2 As Variant, ByVal IgnoreValue As Variant, _
                           ByVal ExpectedDao As String, ByVal ExpectedTSql As String)

   Dim Actual As String

   Actual = DaoTools.BuildCriteria("F", SQL_Date, RelationalOperator, FilterValue, FilterValue2, IgnoreValue)
   Assert.That "" & Actual, Iz.EqualTo(ExpectedDao)

   Actual = TSqlTools.BuildCriteria("F", SQL_Date, RelationalOperator, FilterValue, FilterValue2, IgnoreValue)
   Assert.That "" & Actual, Iz.EqualTo(ExpectedTSql)

End Sub

'AccUnit:Row(2, "01.12.2023-05.12.2023", Null, Null, "F Between #2023-12-01# And #2023-12-05#", "F Between '20231201' And '20231205'").Name("1.- 5.12.")
'AccUnit:Row(2, "<=2023-12-10", Null, Null, "F <= #2023-12-10#", "F <= '20231210'").Name("<=2023-12-10")
'AccUnit:Row(2+8192, ">=2023-12-01 and <=2023-12-10", Null, Null, "F >= #2023-12-01# And F <= #2023-12-10#", "F >= '20231201' And F <= '20231210'").Name("SplitValueToArray with and")
'AccUnit:Row(2+8192, "<=2023-12-01 or >=2023-12-10", Null, Null, "F <= #2023-12-01# Or F >= #2023-12-10#", "F <= '20231201' Or F >= '20231210'").Name("SplitValueToArray with or")
Public Sub BuildCriteria_DateFilter_SpecialFeatures( _
                           ByVal RelationalOperator As SqlRelationalOperators, _
                           ByVal FilterValue As Variant, ByVal FilterValue2 As Variant, ByVal IgnoreValue As Variant, _
                           ByVal ExpectedDao As String, ByVal ExpectedTSql As String)

   Dim Actual As String

   Actual = DaoTools.BuildCriteria("F", SQL_Date, RelationalOperator, FilterValue, FilterValue2, IgnoreValue)
   Assert.That "" & Actual, Iz.EqualTo(ExpectedDao)

   Actual = TSqlTools.BuildCriteria("F", SQL_Date, RelationalOperator, FilterValue, FilterValue2, IgnoreValue)
   Assert.That "" & Actual, Iz.EqualTo(ExpectedTSql)

End Sub

'AccUnit:Row(2, Null, Null, Null, "").Name("Empty")
'AccUnit:Row(2, "a", "b", "c", "F = 'a' Or F = 'b' Or F = 'c'").Name("Equal")
'AccUnit:Row(2+8, "a", "b", "c", "F >= 'a' Or F >= 'b' Or F >= 'c'").Name("Equal+GreaterThan")
'AccUnit:Row(256, "a*", "b*", "c*", "F Like 'a*' Or F Like 'b*' Or F Like 'c*'").Name("Like+*")
'AccUnit:Row(256+2048, "a", "b", "c", "F Like 'a*' Or F Like 'b*' Or F Like 'c*'").Name("Like+WildCardSuffix")
'AccUnit:Row(256+2048+4096, "a", "b", "c", "F Like '*a*' Or F Like '*b*' Or F Like '*c*'").Name("Like+WildCardSuffix+Prefix")
'AccUnit:Row(1024, "a", "b", "c", "F In ('a','b','c')").Name("In")
'AccUnit:Row(1+1024, "a", "b", "c", "F Not In ('a','b','c')").Name("Not In")
Public Sub BuildCriteria_TextValueArrayFilter( _
                           ByVal RelationalOperator As SqlRelationalOperators, _
                           ByVal FilterValue1 As Variant, ByVal FilterValue2 As Variant, ByVal FilterValue3 As Variant, _
                           ByVal Expected As String)

   Dim Actual As String

   Actual = DaoTools.BuildCriteria("F", SQL_Text, RelationalOperator, Array(FilterValue1, FilterValue2, FilterValue3), , Null)
   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

'AccUnit:Row(Null, "a", "b", Null, "")
'AccUnit:Row("a", "a", "b", Null, "")
'AccUnit:Row("x", "a", "b", Null, "F = 'x'")
Public Sub BuildCriteria_IgnoreValueArray( _
                           ByVal FilterValue1 As Variant, _
                           ByVal IgnoreValue1 As Variant, ByVal IgnoreValue2 As Variant, ByVal IgnoreValue3 As Variant, _
                           ByVal Expected As String)

   Dim Actual As String

   Actual = DaoTools.BuildCriteria("F", SQL_Text, SQL_Equal, FilterValue1, , Array(IgnoreValue1, IgnoreValue2, IgnoreValue3))
   
   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

'AccUnit:Row(Null, "a", "b", "a", "b", Null, "")
'AccUnit:Row(Null, "a", "b", "a", "b", "c", "F Is Null")
'AccUnit:Row(Null, "a", "b", "x", "y", "z", "F Is Null Or F In ('a','b')")
Public Sub BuildCriteria_InAndIgnoreValueArray( _
                           ByVal FilterValue1 As Variant, ByVal FilterValue2 As Variant, ByVal FilterValue3 As Variant, _
                           ByVal IgnoreValue1 As Variant, ByVal IgnoreValue2 As Variant, ByVal IgnoreValue3 As Variant, _
                           ByVal Expected As String)

   Dim Actual As String

   Actual = DaoTools.BuildCriteria("F", SQL_Text, SQL_In, Array(FilterValue1, FilterValue2, FilterValue3), , Array(IgnoreValue1, IgnoreValue2, IgnoreValue3))
   
   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

'AccUnit:Row("a ;b; c", "F In ('a','b','c')")
'AccUnit:Row("a", "F In ('a')")
'AccUnit:Row(Null, "")
'AccUnit:Row("", "F In ('')")
Public Sub BuildCriteria_InAndSplitValueToArray( _
                           ByVal FilterValue As Variant, _
                           ByVal Expected As String)

   Dim Actual As String

   Actual = DaoTools.BuildCriteria("F", SQL_Text, SQL_In + SQL_SplitValueToArray, FilterValue, , Null)

   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

'AccUnit:Row(2, 1024+8192, "1;2;3", Null, "F In (1,2,3)").Name("Numeric")
'AccUnit:Row(3, 1+1024+8192, "a;b", Null, "F Not In ('a','b')").Name("Not In")
'AccUnit:Row(3, 1024+8192, "a;b", "b", "F In ('a')").Name("IgnoreValue")
'AccUnit:Row(3, 1024+8192, "a;b", Null, "F In ('a','b')").Name("Or list only")
'AccUnit:Row(3, 1024+8192, "a+b", Null, "F In ('a+b')").Name("+ does not split text by default")
'AccUnit:Row(3, 1024+8192, "a+b;c", Null, "F In ('a+b','c')").Name("only ; splits text by default")
'AccUnit:Row(2, 1024+8192, "1+2;3", Null, "F In (1) And F In (2) Or F In (3)").Name("Mixed + and ; numeric")
Public Sub BuildCriteria_InAndSplitValueToArrayOrList_InCriteria( _
                           ByVal FieldDataType As SqlFieldDataType, _
                           ByVal RelationalOperator As SqlRelationalOperators, _
                           ByVal FilterValue As Variant, ByVal IgnoreValue As Variant, _
                           ByVal Expected As String)

   Dim Actual As String

   Actual = DaoTools.BuildCriteria("F", FieldDataType, RelationalOperator, FilterValue, , IgnoreValue)

   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

'AccUnit:Row("*a and *b AND *c", "F Like '*a and *b AND *c*'").Name("and is an ordinary word in text")
'AccUnit:Row("*a + *b + *c", "F Like '*a + *b + *c*'").Name("+ does not split text by default")
'AccUnit:Row("a or b or c", "F Like 'a or b or c*'").Name("or is an ordinary word in text")
'AccUnit:Row("a ;b; c", "F Like 'a*' Or F Like 'b*' Or F Like 'c*'")
'AccUnit:Row(" a ; b ", "F Like 'a*' Or F Like 'b*'").Name("spaces around a split value")
'AccUnit:Row(" a + b ", "F Like ' a + b *'").Name("+ does not split text by default, value keeps its spaces")
'AccUnit:Row("a+b;c", "F Like 'a+b*' Or F Like 'c*'").Name("only ; splits text by default")
'AccUnit:Row("  a", "F Like '  a*'").Name("value without separator keeps its spaces")
'AccUnit:Row("a", "F Like 'a*'")
'AccUnit:Row(Null, "")
'AccUnit:Row("", "F Like '*'")
Public Sub BuildCriteria_LikeAndSplitValueToArray( _
                           ByVal FilterValue As Variant, _
                           ByVal Expected As String)

   Dim Actual As String

   Actual = DaoTools.BuildCriteria("F", SQL_Text, SQL_Like + SQL_Add_WildCardSuffix + SQL_SplitValueToArray, FilterValue, , Null)
   
   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

'AccUnit:Row("1,2 ;2; 3", "F = 1.2 Or F = 2 Or F = 3")
'AccUnit:Row("<2 ;>3", "F < 2 Or F > 3")
'AccUnit:Row("<2 or >3", "F < 2 Or F > 3")
'AccUnit:Row(">=2 and <=3", "F >= 2 And F <= 3")
Public Sub BuildCriteria_EqualNumericAndSplitValueToArray( _
                           ByVal FilterValue As Variant, _
                           ByVal Expected As String)

   Dim Actual As String

   Actual = DaoTools.BuildCriteria("F", SQL_Numeric, SQL_Equal + SQL_SplitValueToArray, FilterValue)
   
   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

'AccUnit:Row("1;2;3", "F = 1 Or F = 2 Or F = 3")
Public Sub BuildCriteria_EqualNumericStringArray_VbaSplit( _
                           ByVal FilterValue As Variant, _
                           ByVal Expected As String)

   Dim Actual As String

   Actual = SqlTools.BuildCriteria("F", SQL_Numeric, SQL_Equal, Split(FilterValue, ";"))
   
   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

'AccUnit:Row("{@=5}", "Not F=5")
Public Sub BuildCriteria_NotDirectCriteria( _
                           ByVal FilterValue As Variant, _
                           ByVal Expected As String)

   Dim Actual As String

   Actual = SqlTools.BuildCriteria("F", SQL_Numeric, SQL_Not + SQL_AllowSqlDirect, FilterValue)

   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

'AccUnit:Row(",", "+", "a, b", "F = 'a' Or F = 'b'").Name(", instead of ;")
'AccUnit:Row(",", "+", "a;b", "F = 'a;b'").Name("; does not split when , is set")
'AccUnit:Row({";", ","}, "+", "a, b; c", "F = 'a' Or F = 'b' Or F = 'c'").Name("several Or separators")
'AccUnit:Row(";", " + ", "C++", "F = 'C++'").Name("+ with spaces keeps C++")
'AccUnit:Row(";", " + ", "C++ + Java", "F = 'C++' And F = 'Java'").Name("+ with spaces splits")
'AccUnit:Row({";", ","}, {"+", "&"}, "a & b, c", "F = 'a' And F = 'b' Or F = 'c'").Name("several Or and And separators")
'AccUnit:Row(" or ", "", "a or b", "F = 'a' Or F = 'b'").Name("word as separator")
'AccUnit:Row("", "", "a;b+c", "F = 'a;b+c'").Name("split disabled")
'AccUnit:Row(Null, Null, "a;b+c", "F = 'a;b+c'").Name("split disabled with Null")
'AccUnit:Row("", " + ", "a;b + c", "F = 'a;b' And F = 'c'").Name("Or split disabled, And split active")
'AccUnit:Row(Null, " + ", "a;b + c", "F = 'a;b' And F = 'c'").Name("Or split disabled with Null")
Public Sub BuildCriteria_TextSplitSeparators( _
                           ByVal OrSeparators As Variant, ByVal AndSeparators As Variant, _
                           ByVal FilterValue As Variant, _
                           ByVal Expected As String)

   Dim Tools As SqlTools
   Dim Actual As String

   Set Tools = DaoTools
   Tools.TextSplitOrSeparators = OrSeparators
   Tools.TextSplitAndSeparators = AndSeparators

   Actual = Tools.BuildCriteria("F", SQL_Text, SQL_Equal + SQL_SplitValueToArray, FilterValue)

   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

'AccUnit:Row(2, "|", "", "1;2", "F = 1 Or F = 2").Name("numeric ignores text separators")
'AccUnit:Row(2, "|", "", ">=2 and <=3", "F >= 2 And F <= 3").Name("numeric keeps and with And split off for text")
'AccUnit:Row(2, ";", "+", "1,5", "F = 1.5").Name("decimal comma without , separator")
'AccUnit:Row(2, ",", "+", "1.5, 2; 3", "F = 1.5 Or F = 2 Or F = 3").Name(", also splits numbers")
'AccUnit:Row(2, {";", ", "}, "+", "1.5,2", "F = 1.5 Or F = 2").Name(", with spaces also splits numbers")
'AccUnit:Row(4, ",", "+", "01.12.2023, 10.12.2023", "F = #2023-12-01# Or F = #2023-12-10#").Name(", also splits dates")
'AccUnit:Row(4, "|", "", "01.12.2023;10.12.2023", "F = #2023-12-01# Or F = #2023-12-10#").Name("date ignores text separators")
Public Sub BuildCriteria_NonTextSplitWithTextSeparators( _
                           ByVal FieldDataType As SqlFieldDataType, _
                           ByVal OrSeparators As Variant, ByVal AndSeparators As Variant, _
                           ByVal FilterValue As Variant, _
                           ByVal Expected As String)

   Dim Tools As SqlTools
   Dim Actual As String

   Set Tools = DaoTools
   Tools.TextSplitOrSeparators = OrSeparators
   Tools.TextSplitAndSeparators = AndSeparators

   Actual = Tools.BuildCriteria("F", FieldDataType, SQL_Equal + SQL_SplitValueToArray, FilterValue)

   Assert.That "" & Actual, Iz.EqualTo(Expected)

End Sub

Public Sub TextSplitSeparators_NotSet_ReturnDefaults()

   Dim Tools As SqlTools

   Set Tools = New SqlTools

   Assert.That Join(Tools.TextSplitOrSeparators, "|"), Iz.EqualTo(";")
   Assert.That Join(Tools.TextSplitAndSeparators, "|"), Iz.EqualTo(vbNullString)

End Sub

Public Sub Clone_TextSplitSeparators_AreCopied()

   Dim Source As SqlTools
   Dim Actual As SqlTools

   Set Source = New SqlTools
   Source.TextSplitOrSeparators = Array(";", ",")
   Source.TextSplitAndSeparators = ""

   Set Actual = Source.Clone

   Assert.That Join(Actual.TextSplitOrSeparators, "|"), Iz.EqualTo(";|,")
   Assert.That UBound(Actual.TextSplitAndSeparators), Iz.EqualTo(-1)

End Sub

'AccUnit:Row("Clone", ",", "").Name("Clone copies")
'AccUnit:Row("DAO", ",", "").Name("DAO copies")
'AccUnit:Row("TSql", ",", "").Name("TSql copies")
'AccUnit:Row("FromDialect DAO", ",", "").Name("FromDialect copies")
'AccUnit:Row("NewInstance", ";", "").Name("NewInstance uses defaults")
Public Sub CreateInstance_SourceWithOtherSeparators_ExpectedSeparators( _
                           ByVal FactoryName As String, _
                           ByVal ExpectedOrSeparators As String, ByVal ExpectedAndSeparators As String)

   Dim Source As SqlTools
   Dim Actual As SqlTools

   Set Source = New SqlTools
   Source.TextSplitOrSeparators = ","
   Source.TextSplitAndSeparators = ""

   Select Case FactoryName
      Case "Clone"
         Set Actual = Source.Clone
      Case "DAO"
         Set Actual = Source.DAO
      Case "TSql"
         Set Actual = Source.TSql
      Case "FromDialect DAO"
         Set Actual = Source.FromDialect(SQL_DAO)
      Case "NewInstance"
         Set Actual = Source.NewInstance("\#yyyy-mm-dd\#", "True", "*")
   End Select

   Assert.That Join(Actual.TextSplitOrSeparators, "|"), Iz.StringCompare(StringCompareMode_vbNullStringEqualEmptyString).EqualTo(ExpectedOrSeparators)
   Assert.That Join(Actual.TextSplitAndSeparators, "|"), Iz.StringCompare(StringCompareMode_vbNullStringEqualEmptyString).EqualTo(ExpectedAndSeparators)

End Sub

' -2147221502 = vbObjectError + 2 (SqlToolsErrorNumbers.ERRNR_INVALIDSPLITSEPARATOR)
'AccUnit:Row(Array(";", "")).Name("empty element")
'AccUnit:Row(Array(";", 1)).Name("element is no string")
'AccUnit:Row(1).Name("value is no string")
Public Sub TextSplitOrSeparators_InvalidSeparator_ThrowError(ByVal Separators As Variant)

   Dim Tools As SqlTools

   Set Tools = New SqlTools

   Assert.Throws -2147221502
   Tools.TextSplitOrSeparators = Separators

End Sub
