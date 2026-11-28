Attribute VB_Name = "mOleActiveObject"
Option Explicit

' OleSetActiveObject registers a control again as the in-place active object of its container's frame
' and UI window. Some controls (Krool's VBCCR among them) call SetActiveObject Nothing when they lose the focus,
' without checking that the container has already registered the control that received it; from
' then on the form routes Tab and the other dialog keys to nobody.
' Called through the vtables with DispCallFunc, as in mDWriteColorGlyph, so no type library is needed

Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(7) As Byte
End Type

Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type OLEINPLACEFRAMEINFO
    cb As Long
    fMDIApp As Long
    hwndFrame As LongPtr
    haccel As LongPtr
    cAccelEntries As Long
End Type

Private Declare Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByRef prgvt As Integer, ByRef prgpvarg As LongPtr, ByRef pvargResult As Variant) As Long
Private Declare Function IIDFromString Lib "ole32" (ByVal lpsz As LongPtr, ByRef lpiid As GUID) As Long

#If Win64 Then
Private Const cPtrSize As Long = 8
#Else
Private Const cPtrSize As Long = 4
#End If

Private Const CC_STDCALL As Long = 4
Private Const E_POINTER As Long = &H80004003

Private Const cIID_IOleObject As String = "{00000112-0000-0000-C000-000000000046}"
Private Const cIID_IOleInPlaceSite As String = "{00000119-0000-0000-C000-000000000046}"
Private Const cIID_IOleInPlaceActiveObject As String = "{00000117-0000-0000-C000-000000000046}"
Private Const cIID_IOleInPlaceObject As String = "{00000113-0000-0000-C000-000000000046}"

Private Const cVtQueryInterface As Long = 0
Private Const cVtRelease As Long = 2
Private Const cVtOleObjectGetClientSite As Long = 4
Private Const cVtInPlaceSiteGetWindowContext As Long = 8
Private Const cVtUIWindowSetActiveObject As Long = 8
Private Const cVtInPlaceObjectSetObjectRects As Long = 7

Public Sub OleSetActiveObject(ByVal nControl As Object)
    Dim iUnknown As LongPtr
    Dim iIID As GUID
    Dim iOleObject As LongPtr
    Dim iClientSite As LongPtr
    Dim iInPlaceSite As LongPtr
    Dim iActiveObject As LongPtr
    Dim iFrame As LongPtr
    Dim iUIWindow As LongPtr
    Dim iNoName As LongPtr
    Dim iPosRect As RECT
    Dim iClipRect As RECT
    Dim iFrameInfo As OLEINPLACEFRAMEINFO

    iUnknown = ObjPtr(nControl)
    If iUnknown = 0 Then Exit Sub

    IIDFromString StrPtr(cIID_IOleInPlaceActiveObject), iIID
    If CallVtbl(iUnknown, cVtQueryInterface, VarPtr(iIID), VarPtr(iActiveObject)) <> 0 Then GoTo Cleanup
    IIDFromString StrPtr(cIID_IOleObject), iIID
    If CallVtbl(iUnknown, cVtQueryInterface, VarPtr(iIID), VarPtr(iOleObject)) <> 0 Then GoTo Cleanup
    If CallVtbl(iOleObject, cVtOleObjectGetClientSite, VarPtr(iClientSite)) <> 0 Then GoTo Cleanup
    IIDFromString StrPtr(cIID_IOleInPlaceSite), iIID
    If CallVtbl(iClientSite, cVtQueryInterface, VarPtr(iIID), VarPtr(iInPlaceSite)) <> 0 Then GoTo Cleanup

    iFrameInfo.cb = LenB(iFrameInfo)
    If CallVtbl(iInPlaceSite, cVtInPlaceSiteGetWindowContext, VarPtr(iFrame), VarPtr(iUIWindow), VarPtr(iPosRect), VarPtr(iClipRect), VarPtr(iFrameInfo)) <> 0 Then GoTo Cleanup

    If iFrame <> 0 Then CallVtbl iFrame, cVtUIWindowSetActiveObject, iActiveObject, iNoName
    If (iUIWindow <> 0) And (iUIWindow <> iFrame) Then CallVtbl iUIWindow, cVtUIWindowSetActiveObject, iActiveObject, iNoName

Cleanup:
    ReleaseObject iUIWindow
    ReleaseObject iFrame
    ReleaseObject iInPlaceSite
    ReleaseObject iClientSite
    ReleaseObject iOleObject
    ReleaseObject iActiveObject
End Sub

' Applies again the rectangle the container assigned to the control. At scales where the twips per
' pixel are not whole, VB sizes the control's window with the real DPI and not with its own value.
Public Sub OleSyncObjectRects(ByVal nControl As Object)
    Dim iUnknown As LongPtr
    Dim iIID As GUID
    Dim iOleObject As LongPtr
    Dim iInPlaceObject As LongPtr
    Dim iClientSite As LongPtr
    Dim iInPlaceSite As LongPtr
    Dim iFrame As LongPtr
    Dim iUIWindow As LongPtr
    Dim iPosRect As RECT
    Dim iClipRect As RECT
    Dim iFrameInfo As OLEINPLACEFRAMEINFO

    iUnknown = ObjPtr(nControl)
    If iUnknown = 0 Then Exit Sub

    IIDFromString StrPtr(cIID_IOleInPlaceObject), iIID
    If CallVtbl(iUnknown, cVtQueryInterface, VarPtr(iIID), VarPtr(iInPlaceObject)) <> 0 Then GoTo Cleanup
    IIDFromString StrPtr(cIID_IOleObject), iIID
    If CallVtbl(iUnknown, cVtQueryInterface, VarPtr(iIID), VarPtr(iOleObject)) <> 0 Then GoTo Cleanup
    If CallVtbl(iOleObject, cVtOleObjectGetClientSite, VarPtr(iClientSite)) <> 0 Then GoTo Cleanup
    IIDFromString StrPtr(cIID_IOleInPlaceSite), iIID
    If CallVtbl(iClientSite, cVtQueryInterface, VarPtr(iIID), VarPtr(iInPlaceSite)) <> 0 Then GoTo Cleanup

    iFrameInfo.cb = LenB(iFrameInfo)
    If CallVtbl(iInPlaceSite, cVtInPlaceSiteGetWindowContext, VarPtr(iFrame), VarPtr(iUIWindow), VarPtr(iPosRect), VarPtr(iClipRect), VarPtr(iFrameInfo)) <> 0 Then GoTo Cleanup
    CallVtbl iInPlaceObject, cVtInPlaceObjectSetObjectRects, VarPtr(iPosRect), VarPtr(iClipRect)

Cleanup:
    ReleaseObject iUIWindow
    ReleaseObject iFrame
    ReleaseObject iInPlaceSite
    ReleaseObject iClientSite
    ReleaseObject iOleObject
    ReleaseObject iInPlaceObject
End Sub

' Every argument has to arrive with its exact type, so the callers pass typed variables or VarPtr
Private Function CallVtbl(ByVal nObject As LongPtr, ByVal nIndex As Long, ParamArray nArgs() As Variant) As Long
    Dim iTypes() As Integer
    Dim iPtrs() As LongPtr
    Dim iArgs() As Variant
    Dim iResult As Variant
    Dim iCount As Long
    Dim iArg As Long
    Dim iHR As Long

    If nObject = 0 Then
        CallVtbl = E_POINTER
        Exit Function
    End If
    iCount = UBound(nArgs) + 1
    ' one spare slot so that element 0 exists even with no arguments
    ReDim iTypes(iCount)
    ReDim iPtrs(iCount)
    ReDim iArgs(iCount)
    For iArg = 0 To iCount - 1
        iArgs(iArg) = nArgs(iArg)
        iTypes(iArg) = VarType(iArgs(iArg))
        iPtrs(iArg) = VarPtr(iArgs(iArg))
    Next
    iHR = DispCallFunc(nObject, nIndex * cPtrSize, CC_STDCALL, vbLong, iCount, iTypes(0), iPtrs(0), iResult)
    If iHR <> 0 Then
        CallVtbl = iHR
    ElseIf VarType(iResult) = vbLong Then
        CallVtbl = iResult
    End If
End Function

Private Sub ReleaseObject(ByRef nObject As LongPtr)
    If nObject <> 0 Then
        CallVtbl nObject, cVtRelease
        nObject = 0
    End If
End Sub
