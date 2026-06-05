Attribute VB_Name = "mHook"
Option Explicit
Type POINTAPI
    x As Long
    y As Long
End Type

Type TMSG
    hwnd As Long
    message As Long
    wParam As Long
    lParam As Long
    time As Long
    pt As POINTAPI
End Type

Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (lpDest As Any, lpSource As Any, ByVal cBytes As Long)
Private Declare Function CallNextHookEx Lib "user32" (ByVal hHook As Long, ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Public hJournalHook As Long, hAppHook As Long
Public SHptr As Long
Public Const WM_CANCELJOURNAL = &H4B

Public Function JournalRecordProc(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    If nCode < 0 Then
        JournalRecordProc = CallNextHookEx(hJournalHook, nCode, wParam, lParam)
        Exit Function
    End If
    ResolvePointer(SHptr).FireEvent lParam
    Call CallNextHookEx(hJournalHook, nCode, wParam, lParam)
End Function

Public Function AppHookProc(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    If nCode < 0 Then
        AppHookProc = CallNextHookEx(hAppHook, nCode, wParam, lParam)
        Exit Function
    End If
    Dim msg As TMSG
    CopyMemory msg, ByVal lParam, Len(msg)
    Select Case msg.message
    Case WM_CANCELJOURNAL
        If wParam = 1 Then ResolvePointer(SHptr).FireEvent WM_CANCELJOURNAL
    End Select
    Call CallNextHookEx(hAppHook, nCode, wParam, ByVal lParam)
End Function

Private Function ResolvePointer(ByVal lpObj&) As cSystemHook
    Dim oSH As cSystemHook
    CopyMemory oSH, lpObj, 4&
    Set ResolvePointer = oSH
    CopyMemory oSH, 0&, 4&
End Function
