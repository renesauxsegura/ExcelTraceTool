VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsRefToken"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' One parsed reference from a formula (precedent) or one hit cell (dependent).
' Populated in two stages: TokenizeFormula fills the structural fields only;
' ResolveToken / BuildDependentRows fill Address/DisplayValue/DisplayFormula/TargetRange afterwards.

Public Kind As String             ' "CELL", "NAME", "TABLE", "DYNAMIC", "DEPENDENT", "SELF"
Public RawOrder As Long           ' 1-based position in the formula text; used to sort left-to-right
Public DisplayText As String      ' the literal text as it appeared in the formula

Public SheetName As String        ' "" = same sheet as the host cell
Public SheetName2 As String       ' end sheet of a 3D reference; "" if not 3D
Public Address As String          ' resolved address, e.g. "B4:B20", "A1", "A:A", "1:1"

Public IsExternal As Boolean
Public ExternalBook As String     ' e.g. "[Book1.xlsx]"
Public ExternalOpen As Boolean

Public IsDynamic As Boolean
Public DynamicRaw As String       ' raw INDIRECT(...)/OFFSET(...)/INDEX(...) call text

Public IsNamedRange As Boolean
Public NamedRangeText As String

Public IsSpill As Boolean
Public IsTable As Boolean

Public Resolved As Boolean        ' True once TargetRange/DisplayValue/DisplayFormula are filled
Public TargetRange As Range       ' Nothing if not navigable (external closed, unresolved dynamic, etc.)
Public DisplayAddress As String   ' "Sheet!B4:B20" shown in the Address column
Public DisplayValue As String     ' .Text of the top-left cell, or a note
Public DisplayFormula As String   ' formula of the top-left cell, or ""
Public Note As String             ' e.g. "external workbook not open", "dynamic reference"

