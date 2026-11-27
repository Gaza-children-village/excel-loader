Attribute VB_Name = "GcvAddin"
Option Explicit

' ============================================================================
' Identity of GCV Loader, as every GCV add-in has one (ADDIN_* below). The
' release tools and the GCV desktop app read it: OnAddinSave records id,
' version and file name in the .xlam when it is saved, and the release check
' (make_addin_release.py) compares them with the tag. The loader is never
' pinged (it opens the others), so it has no GcvAddinPing.
' ============================================================================

Public Const ADDIN_ID As String = "gcv/loader"
Public Const ADDIN_NAME As String = "GCV Loader"
Public Const ADDIN_FILE As String = "GCV Loader.xlam"
Public Const ADDIN_VERSION As String = "2.1.1"
Public Const ADDIN_REPO As String = "Gaza-children-village/excel-loader"

Public Const ID_PROPERTY As String = "GcvAddinId"
Public Const VERSION_PROPERTY As String = "GcvAddinVersion"
Public Const FILE_PROPERTY As String = "GcvAddinFile"

' Workbook_BeforeSave: records id, version and file name in the .xlam, where
' make_addin_release.py reads them.
Public Sub OnAddinSave()
    SetProperty ID_PROPERTY, ADDIN_ID
    SetProperty VERSION_PROPERTY, ADDIN_VERSION
    SetProperty FILE_PROPERTY, ADDIN_FILE
End Sub

Private Sub SetProperty(ByVal propertyName As String, ByVal value As String)
    On Error Resume Next                   ' raises when the property does not exist yet
    ThisWorkbook.CustomDocumentProperties(propertyName).Delete
    On Error GoTo 0
    ThisWorkbook.CustomDocumentProperties.Add Name:=propertyName, LinkToContent:=False, _
                                              Type:=4, Value:=value     ' 4 = msoPropertyTypeString
End Sub
