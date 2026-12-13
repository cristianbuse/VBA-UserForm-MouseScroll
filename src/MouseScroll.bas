Attribute VB_Name = "MouseScroll"
'''=============================================================================
''' VBA UserForm MouseScroll
''' --------------------------------------------------------
''' https://github.com/cristianbuse/VBA-UserForm-MouseScroll
''' --------------------------------------------------------
''' MIT License
'''
''' Copyright (c) 2019 Ion Cristian Buse
'''
''' Permission is hereby granted, free of charge, to any person obtaining a copy
''' of this software and associated documentation files (the "Software"), to
''' deal in the Software without restriction, including without limitation the
''' rights to use, copy, modify, merge, publish, distribute, sublicense, and/or
''' sell copies of the Software, and to permit persons to whom the Software is
''' furnished to do so, subject to the following conditions:
'''
''' The above copyright notice and this permission notice shall be included in
''' all copies or substantial portions of the Software.
'''
''' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
''' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
''' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
''' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
''' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING
''' FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS
''' IN THE SOFTWARE.
'''=============================================================================
''
''==============================================================================
'' Description:
''    Allows forms and form controls to be scrolled using the mouse wheel.
''    Works with both MODAL and MODELESS UserForms!
''    Simultaneoulsy tracks all forms that called the EnableMouseScroll method!
''    Hold down SHIFT key when scrolling the mouse wheel, for Horizontal Scroll!
''    Hold down CTRL key when scrolling the mouse wheel, for Zoom!
'' Notes:
''    - Installs a Mouse Hook by calling SetWindowsHookEx API with ID
''      WH_MOUSE = 7 and the address of the MouseProc callback function
''    - The Mouse Hook is active as long as there is at least one form that
''      previously enabled scrolling (i.e. called EnableMouseScroll method)
''      Relevant forms are tracked automatically by checking if the form's main
''      window is still enabled and if there are any references left pointing
'       to the form's object. When all the forms that called EnableMouseScroll
''      are destroyed then the mouse hook is removed automatically. No need to
''      call DisableMouseScroll method although you could do it in the form's
''      Terminate event if you wish to
''    - Another option would be to use ID WH_MOUSE_LL = 14 which would require a
''      LowLevelMouseProc callback but unlike the WH_MOUSE hook which is local
''      (hooked on the current thread only) the WH_MOUSE_LL hook is actually
''      global and very slow
''    - The system calls the MouseProc function whenever the Excel Application
''      calls the GetMessage or PeekMessage functions and there is a mouse
''      message to be processed
''    - This module also holds a collection of MouseOverControls that call back
''      the SetHoveredControl method in this module whenever a MouseMove event
''      is triggered
''    - You can debug code safely while hook is on
'' Requires:
''    - MouseOverControl: Container that tracks MouseMove events
''==============================================================================

Option Explicit
Option Private Module

#Const x64 = Win64
#Const x32 = (x64 = 0)

'https://github.com/cristianbuse/VBA-UserForm-MouseScroll/issues/41
#Const CompilerError35010 = False
#If Mac Then 'Placeholders
    Public Function EnableMouseScroll(ByVal uForm As MSForms.UserForm _
                                    , Optional ByVal passScrollToParentAtMargins As Boolean = True _
                                    , Optional ByVal useShiftForPerpendicularScroll As Boolean = True _
                                    , Optional ByVal useCtrlToZoom As Boolean = True _
                                    , Optional ByVal useProgressiveScroll As Boolean = True) As Boolean
    End Function
    Public Sub DisableMouseScroll(ByVal uForm As MSForms.UserForm): End Sub
    Public Sub SetHoveredControl(ByVal moCtrl As MouseOverControl): End Sub
    Public Sub ProcessMouseData(): End Sub
    Public Function IsMovingFocusForScroll() As Boolean: End Function
#Else

Private Type POINTAPI
    x As Long
    y As Long
End Type

'API declarations
#If VBA7 Then
    Private Declare PtrSafe Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd As LongPtr, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
    Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
    Private Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
    Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
    Private Declare PtrSafe Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As LongPtr
    Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpProcName As String) As LongPtr
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare PtrSafe Function GetWindowText Lib "user32" Alias "GetWindowTextA" (ByVal hwnd As LongPtr, ByVal lpString As String, ByVal cch As Long) As Long
    Private Declare PtrSafe Function GetWindowTextLength Lib "user32" Alias "GetWindowTextLengthA" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function InvalidateRect Lib "user32" (ByVal hwnd As LongPtr, ByVal lpRect As LongPtr, ByVal bErase As Long) As Long
    Private Declare PtrSafe Function IsChild Lib "user32" (ByVal hWndParent As LongPtr, ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function IsWindowEnabled Lib "user32" (ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function IUnknown_GetWindow Lib "shlwapi" Alias "#172" (ByVal pIUnk As IUnknown, ByVal hwnd As LongPtr) As Long
    Private Declare PtrSafe Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
    Private Declare PtrSafe Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Private Declare PtrSafe Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, ByVal dwThreadId As Long) As LongPtr
    Private Declare PtrSafe Function ShowWindowAsync Lib "user32" (ByVal hwnd As LongPtr, ByVal nCmdShow As Long) As Long
    Private Declare PtrSafe Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" (ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As Any, ByVal fuWinIni As Long) As Long
    #If Win64 Then
        Private Declare PtrSafe Function WindowFromPoint Lib "user32" (ByVal Point As LongLong) As LongPtr
    #Else
        Private Declare PtrSafe Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As LongPtr
    #End If
#Else
    Private Declare Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
    Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
    Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
    Private Declare Function GetForegroundWindow Lib "user32" () As Long
    Private Declare Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
    Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextA" (ByVal hwnd As Long, ByVal lpString As String, ByVal cch As Long) As Long
    Private Declare Function GetWindowTextLength Lib "user32" Alias "GetWindowTextLengthA" (ByVal hwnd As Long) As Long
    Private Declare Function InvalidateRect Lib "user32" (ByVal hwnd As Long, ByVal lpRect As Long, ByVal bErase As Long) As Long
    Private Declare Function IsChild Lib "user32" (ByVal hWndParent As Long, ByVal hwnd As Long) As Long
    Private Declare Function IsWindow Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function IsWindowEnabled Lib "user32" (ByVal hwnd As Long) As Long
    Private Declare Function IUnknown_GetWindow Lib "shlwapi" Alias "#172" (ByVal pIUnk As IUnknown, ByVal hwnd As Long) As Long
    Private Declare Function PostMessage Lib "user32" Alias "PostMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Private Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
    Private Declare Function ShowWindowAsync Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
    Private Declare Function SystemParametersInfo Lib "user32" Alias "SystemParametersInfoA" (ByVal uAction As Long, ByVal uParam As Long, ByRef lpvParam As Any, ByVal fuWinIni As Long) As Long
    Private Declare Function WindowFromPoint Lib "user32" (ByVal xPoint As Long, ByVal yPoint As Long) As Long
#End If
#If CompilerError35010 And x64 Then
    Private Declare PtrSafe Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal flAllocationType As Long, ByVal flProtect As Long) As LongPtr
    Private Declare PtrSafe Function GetEnvironmentVariable Lib "kernel32" Alias "GetEnvironmentVariableA" (ByVal lpName As String, ByVal lpBuffer As String, ByVal nSize As Long) As Long
    Private Declare PtrSafe Function SetEnvironmentVariable Lib "kernel32" Alias "SetEnvironmentVariableA" (ByVal lpName As String, ByVal lpValue As String) As Long
#End If

#If VBA7 = 0 Then
    Private Enum LongPtr: [_]: End Enum
    Private Enum LONG_PTR: [_]: End Enum
#End If

#If x64 Then
    Private Const NullPtr As LongLong = 0^
    Private Const PtrSize As Long = 8
#Else
    Private Const NullPtr As Long = 0&
    Private Const PtrSize As Long = 4
#End If

Private Type SAFEARRAYBOUND
    cElements As Long
    lLbound As Long
End Type
Private Type SAFEARRAY_1D
    cDims As Integer
    fFeatures As Integer
    cbElements As Long
    cLocks As Long
    pvData As LongPtr
    rgsabound0 As SAFEARRAYBOUND
End Type

Private Type PointerAccessor
    arr() As LongPtr
    sa As SAFEARRAY_1D
End Type

'Id of the hook procedure to be installed with SetWindowsHookExA for MouseProc
Private Const WH_MOUSE As Long = 7

'https://msdn.microsoft.com/en-us/library/windows/desktop/ms644988(v=vs.85).aspx
Private Type MOUSEHOOKSTRUCT
    pt As POINTAPI
    hwnd As LongPtr
    wHitTestCode As Long
    dwExtraInfo As LongPtr
End Type

'nCode
Private Const HC_ACTION As Long = 0
Private Const HC_NOREMOVE As Long = 3

'wParam
Private Const WM_MOUSEMOVE As Long = &H200
Private Const WM_LBUTTONDOWN As Long = &H201
Private Const WM_LBUTTONUP As Long = &H202
Private Const WM_LBUTTONDBLCLK = &H203
Private Const WM_RBUTTONDOWN As Long = &H204
Private Const WM_RBUTTONUP As Long = &H205
Private Const WM_RBUTTONDBLCLK = &H206
Private Const WM_MBUTTONDOWN = &H207
Private Const WM_MBUTTONUP = &H208
Private Const WM_MBUTTONDBLCLK = &H209
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const WM_XBUTTONDOWN As Long = &H20B
Private Const WM_XBUTTONUP As Long = &H20C
Private Const WM_XBUTTONDBLCLK As Long = &H20D
Private Const WM_MOUSEHWHEEL As Long = &H20E

'lParam
Public Type MOUSEHOOKSTRUCTEX
    tagMOUSEHOOKSTRUCT As MOUSEHOOKSTRUCT
    mouseData As Long 'DWORD
End Type

'Necessary struct and constants to calculate the number of lines/pages to scroll
'https://msdn.microsoft.com/en-us/library/ms997498.aspx
Private Const WHEEL_DELTA As Long = 120
Private Const SPI_GETWHEELSCROLLLINES As Long = &H68

Private Type SCROLL_AMOUNT
    lines As Single
    pages As Single
End Type

'Cached vertical layout metrics for TextBox
Private Type TBOX_METRICS
    tbPtr As LongPtr
    containerHwnd As LongPtr
    lineCount As Long
    textLen As Long
    tbHeight As Single
    tbWidth As Single
    fontName As String
    fontSize As Single
    fontWeight As Integer
    fontItalic As Boolean
    scrollBars As Long
    wordWrap As Boolean
    specialEffect As Long
    borderStyle As Long
    selectionMargin As Boolean
    passwordChar As String
    parentZoom As Long
    minY As Long
    linesPerPage As Long
    hmPerLine As Single
    topAdjust As Long
    valid As Boolean
End Type

Private Const WM_SETREDRAW As Long = &HB

'Window handles for all forms with scrolling enabled. Always instantiated
Private m_hWndAllForms As New Collection

'Collection of sub-collections of MouseOverControls (one for each form)
Private m_controls As New Collection

'Keeps track of options for each form
Private m_options As New Collection

'The last control that was hovered (could be the UserForm itself)
Private m_lastHoveredControl As MouseOverControl

'If VBE took focus then the form needs to retake focus via an async call
Private m_needsActivation As Boolean
Private m_needsHooking As Boolean

'The last ComboBox that was used
Private m_lastCombo As MSForms.ComboBox
Private m_isLastComboOn As Boolean

'The Scrollable Control Types/Categories
Private Enum CONTROL_TYPE
    ctNone = 0
    ctCombo = 1
    ctList = 2
    ctFrame = 3
    ctPage = 4
    ctMulti = 5
    ctForm = 6
    ctText = 7
    ctOther = 8
End Enum

'The type of Action possible when Mouse Wheel is turned (see MouseProc func)
Private Enum SCROLL_ACTION
    saScrollY = 1
    saScrollX = 2
    saZoom = 3
End Enum

Private Enum SCROLL_OPTIONS
    soNone = 0
    soPassScrollToParentAtMargins = 1 'If the current hovered control cannot
                                      ' scroll anymore, then pass (or not) the
                                      ' scroll to the Parent Control/Form
    soUseShiftForPerpendicularScroll = 2
    soUseCtrlToZoom = 4
    soUseProgressiveScroll = 8
End Enum
Private m_lastSO As SCROLL_OPTIONS

Private m_hookOnFlag As Byte 'See HookMouseIfNeeded
Private m_doingEvents As Boolean

'Fractions of a line, carried over between wheel messages, for the controls
'   that can only scroll by whole lines (ListBox, ComboBox, TextBox). Precision
'   touchpads and smooth-scrolling wheels send many deltas below WHEEL_DELTA
Private m_lineCarryY As Single
Private m_lineCarryX As Single
Private m_zoomCarry As Single

'State for progressive scroll acceleration on consecutive rapid wheel ticks
Private m_lastScrollTime As Double
Private m_lastScrollAction As SCROLL_ACTION
Private m_lastScrollDir As Integer
Private m_scrollStreak As Long

'True only while this module moves the focus as part of scrolling a control.
'   MouseOverControl then cancels the container scrolls caused by that, but not
'   the ones caused by the user (e.g. tabbing to a control that is out of view)
Private m_isMovingFocus As Boolean

Private m_tbCache As TBOX_METRICS
Private m_lastF3Hwnd As LongPtr

'*******************************************************************************
'Enables mouse wheel scroll for the specified UserForm
'*******************************************************************************
Public Function EnableMouseScroll(ByVal uForm As MSForms.UserForm _
                                , Optional ByVal passScrollToParentAtMargins As Boolean = True _
                                , Optional ByVal useShiftForPerpendicularScroll As Boolean = True _
                                , Optional ByVal useCtrlToZoom As Boolean = True _
                                , Optional ByVal useProgressiveScroll As Boolean = True) As Boolean
    If uForm Is Nothing Then Exit Function
    '
    AddForm uForm, passScrollToParentAtMargins _
                 , useShiftForPerpendicularScroll _
                 , useCtrlToZoom _
                 , useProgressiveScroll
    ResetLast
    EnableMouseScroll = True
    HookMouseIfNeeded
    m_doingEvents = False 'In case Modal form is added on top of Modal
End Function

'*******************************************************************************
'Disables mouse wheel scroll for a specific UserForm. Can be called, optionally,
'   from a form's teminate event but is not needed
'*******************************************************************************
Public Sub DisableMouseScroll(ByVal uForm As MSForms.UserForm)
    RemoveForm GetFormHandle(uForm)
    ResetLast
End Sub

'*******************************************************************************
'Resets cached controls
'*******************************************************************************
Private Sub ResetLast()
    Set m_lastHoveredControl = Nothing
    Set m_lastCombo = Nothing
    m_isLastComboOn = False
    m_lineCarryY = 0
    m_lineCarryX = 0
    m_zoomCarry = 0
    m_scrollStreak = 0
    m_lastScrollTime = 0
    m_tbCache.valid = False
    m_lastF3Hwnd = NullPtr
End Sub

'*******************************************************************************
'Hooks Mouse messages to the MouseProc procedure
'The MouseProc callback will manipulate controls/forms by calling methods like
'   ScrollY and ScrollX
'*******************************************************************************
Private Sub HookMouseIfNeeded()
#If x64 Then
    Const lateBindOffset As LongLong = 55
#Else
    Const lateBindOffset As Long = 22
#End If
    Static ctrlASM As Long
    Static ctrlASM2 As Long
    Static o As IUnknown
    Static vtbl(0 To 2) As LongPtr
    Static vtblptr As LongPtr
    Static hHookAddr As LongPtr
    Static aPtr As LongPtr
    Static aPtr2 As LongPtr
    Static retAddr As LongPtr
    Static mProcObj As New MouseOverControl
    Static tID As Long
    Dim uHookAddr As LongPtr
    Dim flagAddr As LongPtr
    Dim oPtrAddr As LongPtr
    Dim mPtr As LongPtr
    Dim needsASM As Boolean: needsASM = (aPtr = NullPtr)
    '
#If Not CompilerError35010 Then
    #If x64 Then
        MouseProcEntryASM
    #Else
        MouseProcEntryASM 0, 0, 0
    #End If
    mPtr = VBA.Int(AddressOf MouseProcEntryASM)
    If Not needsASM Then needsASM = (VBA.Int(AddressOf MouseProcASM1) <> aPtr) _
                                 Or (VBA.Int(AddressOf MouseProcASM2) <> aPtr2)
    If Not needsASM Then needsASM = (MemLongPtr(aPtr + 10) And &HFFFF&) <> ctrlASM
    If Not needsASM Then needsASM = (MemLongPtr(aPtr2 + 10) And &HFFFF&) <> ctrlASM2
#End If
    '
    If needsASM Then
#If CompilerError35010 And x64 Then
        Const MEM_COMMIT As Long = &H1000
        Const PAGE_EXECUTE_READWRITE As Long = &H40
        Dim buff As String: buff = Space$(21)
        Dim vKey As String: vKey = "MouseScroll" & CStr(VarPtr(m_hookOnFlag))
        Dim l As Long:      l = GetEnvironmentVariable(vKey, buff, 20)
        '
        If l = 0 Then
            aPtr = VirtualAlloc(NullPtr, 160, MEM_COMMIT, PAGE_EXECUTE_READWRITE)
            If aPtr = NullPtr Then Exit Sub
            SetEnvironmentVariable vKey, CStr(aPtr)
        Else
            aPtr = CLngLng(Left$(buff, l))
        End If
        aPtr2 = aPtr + 91
#Else
        'Force compilation - covers 'Compile On Demand' / 'Background Compile'
        MouseProcASM1
        MouseProcASM2
        '
        aPtr = VBA.Int(AddressOf MouseProcASM1) 'Enough for 91 bytes (x64) / 33 bytes (x32)
        aPtr2 = VBA.Int(AddressOf MouseProcASM2)
#End If
#If x64 Then
        MemLongPtr(aPtr) = &H8244C8948^        '48 89 4C 24 08       ;MOV QWORD PTR [RSP+08],RCX
        MemLongPtr(aPtr + 5) = &H1024548948^   '48 89 54 24 10       ;MOV QWORD PTR [RSP+10],RDX
        MemLongPtr(aPtr + 10) = &H182444894C^  '4C 89 44 24 18       ;MOV QWORD PTR [RSP+18],R8
        MemLongPtr(aPtr + 15) = &HB948&        '48 B9                ;MOV RCX,0...
        hHookAddr = aPtr + 17
        MemLongPtr(aPtr + 25) = &HB848&        '48 B8                ;MOV RAX,0...
        uHookAddr = aPtr + 27
        MemLongPtr(aPtr + 35) = &H55&          '55                   ;PUSH RBP
        MemLongPtr(aPtr + 36) = &HEC8B48       '48 8B EC             ;MOV RBP,RSP
        MemLongPtr(aPtr + 39) = &H20EC8348     '48 83 EC 20          ;SUB RSP,0x20
        MemLongPtr(aPtr + 43) = &HD0FF&        'FF D0                ;CALL RAX ;UnHookMouse
        MemLongPtr(aPtr + 45) = &H20C48348     '48 83 C4 20          ;ADD RSP,0x20
        MemLongPtr(aPtr + 49) = &H5D&          '5D                   ;POP RBP
        MemLongPtr(aPtr + 50) = &HB848&        '48 B8                ;MOV RAX,0...
        flagAddr = aPtr + 52
        MemLongPtr(aPtr + 60) = &H13880        '80 38 01             ;CMP BYTE PTR [RAX],0x1
        MemLongPtr(aPtr + 63) = &H174&         '74 01                ;JE ... ;Skip RET
        MemLongPtr(aPtr + 65) = &HC3&          'C3                   ;RET
        MemLongPtr(aPtr + 66) = &HC6&          'C6 00 00             ;MOV BYTE PTR [RAX],00
        MemLongPtr(aPtr + 69) = &HB948&        '48 B9                ;MOV RCX,0...
        oPtrAddr = aPtr + 71
        MemLongPtr(aPtr + 79) = &HB848&        '48 B8                ;MOV RAX,0...
        MemLongPtr(aPtr + 83) = &HE0FF000000000000^ 'FF E0           ;JMP RAX (write at aPtr + 89 without exceeding 91 boundary)
        MemLongPtr(aPtr + 81) = aPtr2
        '
        MemLongPtr(aPtr2) = &H824548B48^       '48 8B 54 24 08       ;MOV RDX,QWORD PTR [RSP+08]
        MemLongPtr(aPtr2 + 5) = &H1024448B4C^  '4C 8B 44 24 10       ;MOV R8,QWORD PTR [RSP+10]
        MemLongPtr(aPtr2 + 10) = &H18244C8B4C^ '4C 8B 4C 24 18       ;MOV R9,QWORD PTR [RSP+18
        MemLongPtr(aPtr2 + 15) = &H18B48       '48 8B 01             ;MOV RAX,QWORD PTR [RCX] ;vtbl
        MemLongPtr(aPtr2 + 18) = &H55&         '55                   ;PUSH RBP
        MemLongPtr(aPtr2 + 19) = &HEC8B48      '48 8B EC             ;MOV RBP,RSP
        MemLongPtr(aPtr2 + 22) = &H20EC8348    '48 83 EC 20          ;SUB RSP,0x20
        MemLongPtr(aPtr2 + 26) = &H6850FF      'FF 50 68             ;CALL QWORD PTR [RAX+68] ;MouseProc
        MemLongPtr(aPtr2 + 29) = &H20C48348    '48 83 C4 20          ;ADD RSP,0x20
        MemLongPtr(aPtr2 + 33) = &H5D&         '5D                   ;POP RBP
        retAddr = aPtr2 + 34
#Else
        MemLongPtr(aPtr) = &H68&               '68                   ;PUSH 0...
        hHookAddr = aPtr + 1
        MemLongPtr(aPtr + 5) = &HB8&           'B8                   ;MOV EAX,0...
        uHookAddr = aPtr + 6
        MemLongPtr(aPtr + 10) = &HD0FF&        'FF D0                ;CALL EAX ;UnHookMouse
        MemLongPtr(aPtr + 12) = &HB9&          'B9                   ;MOV ECX,0...
        flagAddr = aPtr + 13
        MemLongPtr(aPtr + 17) = &H13980        '80 39 01             ;CMP BYTE PTR [ECX],01
        MemLongPtr(aPtr + 20) = &H374&         '74 03                ;JE ... ;Skip RET
        MemLongPtr(aPtr + 22) = &HCC2&         'C2 0C 00             ;RET 000C
        MemLongPtr(aPtr + 25) = &HB8&          'B8                   ;MOV EAX,0...
        MemLongPtr(aPtr + 28) = &HE0FF0000     'FF E0                ;JMP EAX (write at aPtr + 30 without exceeding 33 boundary)
        MemLongPtr(aPtr + 26) = aPtr2
        '
        MemLongPtr(aPtr2) = &H1C6&             'C6 01 00             ;MOV BYTE PTR [ECX],00
        MemLongPtr(aPtr2 + 3) = &H2434FF       'FF 34 24             ;PUSH DWORD PTR [ESP] ;push return address
        MemLongPtr(aPtr2 + 6) = &HB9&          'B9                   ;MOV ECX,0...
        oPtrAddr = aPtr2 + 7
        MemLongPtr(aPtr2 + 11) = &H4244C89     '89 4C 24 04          ;MOV DWORD PTR [ESP+04],ECX ;mProcObj
        MemLongPtr(aPtr2 + 15) = &H18B&        '8B 01                ;MOV EAX,DWORD PTR [ECX]
        MemLongPtr(aPtr2 + 17) = &H34408B      '8B 40 34             ;MOV EAX,DWORD PTR [EAX+34]
        MemLongPtr(aPtr2 + 20) = &HE0FF&       'FF E0                ;JMP EAX
        retAddr = aPtr2 + 22
#End If
        MemLongPtr(retAddr) = &HC3 'RET
        MemLongPtr(flagAddr) = VarPtr(m_hookOnFlag)
        MemLongPtr(oPtrAddr) = ObjPtr(mProcObj)
        MemLongPtr(uHookAddr) = GetProcAddress(GetModuleHandle("user32"), "UnhookWindowsHookEx")
        tID = GetCurrentThreadId()
        '
        ctrlASM = CLng(MemLongPtr(aPtr + 10) And &HFFFF&)
        ctrlASM2 = CLng(MemLongPtr(aPtr2 + 10) And &HFFFF&)
        vtbl(0) = retAddr 'IUnknown::QueryInterface
        vtbl(1) = retAddr 'IUnknown::AddRef
        vtbl(2) = aPtr    'IUnknown::Release
    End If
    If vtblptr = NullPtr Then 'Set up state loss detection
        vtblptr = VarPtr(vtbl(0))
        MemLongPtr(VarPtr(o)) = VarPtr(vtblptr)
    End If
#If CompilerError35010 Then
    mPtr = aPtr
#Else
    MemLongPtr(mPtr + lateBindOffset) = aPtr 'In case of recompilation
#End If
    If m_hookOnFlag = 1 Then Exit Sub
    m_hookOnFlag = 1
    '
    Dim hHook As LongPtr: hHook = SetWindowsHookEx(WH_MOUSE, mPtr, 0, tID)
    If hHook = NullPtr Then 'Retry on the next MouseMove instead of never again
        m_hookOnFlag = 0
        m_needsHooking = True
        Exit Sub
    End If
    MemLongPtr(hHookAddr) = hHook
End Sub
#If x64 Then
Private Sub MouseProcEntryASM(): End Sub 'Takes care of Break Mode by default
#Else
Private Sub MouseProcEntryASM(a1, a2, a3): End Sub 'Args for correct RET 0x0C
#End If
Private Sub MouseProcASM1(): End Sub
Private Sub MouseProcASM2(): End Sub

'*******************************************************************************
'UnHooks Mouse
'*******************************************************************************
Private Sub UnHookMouse()
    m_hookOnFlag = 0
    Set m_hWndAllForms = Nothing
    Set m_controls = Nothing
    Set m_options = Nothing
    Set m_lastHoveredControl = Nothing
    Set m_lastCombo = Nothing
    m_isLastComboOn = False
    Debug.Print "Unhooked " & Now()
End Sub

'*******************************************************************************
'Adds the form handle to m_hWndAllForms collection
'Adds the passScrollAtMargins option to m_passScrollColl collection
'Adds a sub-collection of MouseMove controls to m_controls collection
'*******************************************************************************
Private Sub AddForm(ByVal uForm As MSForms.UserForm _
                  , ByVal passScrollAtMargins As Boolean _
                  , ByVal useShiftForPerpendicularScroll As Boolean _
                  , ByVal useCtrlToZoom As Boolean _
                  , ByVal useProgressiveScroll As Boolean)
    Dim hWndForm As LongPtr
    Dim keyValue As String
    Dim so As SCROLL_OPTIONS
    '
    hWndForm = GetFormHandle(uForm)
    keyValue = CStr(hWndForm)
    '
    If CollectionHasKey(m_hWndAllForms, keyValue) Then
        m_controls.Remove keyValue
        m_options.Remove keyValue
    Else
        m_hWndAllForms.Add hWndForm, keyValue
    End If
    '
    If passScrollAtMargins Then so = so Or soPassScrollToParentAtMargins
    If useShiftForPerpendicularScroll Then so = so Or soUseShiftForPerpendicularScroll
    If useCtrlToZoom Then so = so Or soUseCtrlToZoom
    If useProgressiveScroll Then so = so Or soUseProgressiveScroll
    m_options.Add so, keyValue
    '
    Dim subControls As Collection
    Set subControls = New Collection
    m_controls.Add subControls, keyValue
    '
    Dim frmCtrl As MSForms.Control
    '
    For Each frmCtrl In uForm.Controls
        subControls.Add MouseOverControl.CreateFromControl(frmCtrl, hWndForm)
    Next frmCtrl
    subControls.Add MouseOverControl.CreateFromForm(uForm, hWndForm), keyValue
End Sub
Private Function MouseOverControl() As MouseOverControl
    Static moc As MouseOverControl
    If moc Is Nothing Then Set moc = New MouseOverControl
    Set MouseOverControl = moc
End Function

'*******************************************************************************
'Removes a form (by window handle) from the internal collections
'*******************************************************************************
Private Sub RemoveForm(ByVal hWndForm As LongPtr)
    If CollectionHasKey(m_hWndAllForms, hWndForm) Then
        Dim keyValue As String: keyValue = CStr(hWndForm)
        m_hWndAllForms.Remove keyValue
        m_controls.Remove keyValue
        m_options.Remove keyValue
        'The cached ComboBox/TextBox metrics could belong to the form being removed
        Set m_lastCombo = Nothing
        m_isLastComboOn = False
        m_tbCache.valid = False
    End If
    If m_hWndAllForms.Count = 0 Then UnHookMouse
End Sub

'*******************************************************************************
'Removes any form that has been destroyed
'*******************************************************************************
Private Sub RemoveDestroyedForms()
    Dim v As Variant
    '
    For Each v In m_hWndAllForms
        If CBool(IsWindow(v)) Then
            Dim s As String:      s = CStr(v)
            Dim iUnk As IUnknown: Set iUnk = m_controls(s)(s).GetControl
            Dim ptr As LongPtr:   ptr = ObjPtr(iUnk)
            Dim refCount As Long
            '
            Set iUnk = Nothing
            '
            refCount = CLng(MemLongPtr(ptr + PtrSize) And &H7FFFFFFF)
            If refCount = 2 Then RemoveForm v
        Else
            RemoveForm v
        End If
    Next v
End Sub

'*******************************************************************************
'Returns a boolean indicating if a Collection has a specific key
'Parameters:
'   - coll: a collection to check for key
'   - keyValue: the key being searched for
'Does not raise errors
'*******************************************************************************
Private Function CollectionHasKey(ByVal coll As Collection _
                                , ByVal keyValue As String) As Boolean
    On Error Resume Next
    coll.Item keyValue
    CollectionHasKey = (Err.Number = 0)
    On Error GoTo 0
End Function

'*******************************************************************************
'Called by MouseMove capable controls (MouseOverControl) stored in m_controls
'*******************************************************************************
Public Sub SetHoveredControl(ByVal moCtrl As MouseOverControl)
    If Not moCtrl Is m_lastHoveredControl Then 'Carries belong to one control
        m_lineCarryY = 0
        m_lineCarryX = 0
        m_zoomCarry = 0
        m_scrollStreak = 0
        m_lastScrollTime = 0
    End If
    Set m_lastHoveredControl = moCtrl
    On Error Resume Next
    m_lastSO = m_options(CStr(moCtrl.FormHandle))
    On Error GoTo 0
    If m_needsActivation Then
        Const SW_SHOW As Long = 5
        ShowWindowAsync moCtrl.FormHandle, SW_SHOW
        m_needsActivation = False
        m_needsHooking = True
    End If
    If m_needsHooking Then
        m_needsHooking = False 'Reset first, HookMouseIfNeeded sets it on failure
        HookMouseIfNeeded
    End If
End Sub

'*******************************************************************************
'Called by the Scroll events in MouseOverControl. Returns True while this module
'   is moving the focus as part of scrolling a control (see m_isMovingFocus)
'*******************************************************************************
Public Function IsMovingFocusForScroll() As Boolean
    IsMovingFocusForScroll = m_isMovingFocus
End Function

'*******************************************************************************
'Keeps track of last combo box to avoid scrolling other controls while the combo
'   is expanded
'*******************************************************************************
Private Sub UpdateLastCombo()
    Dim ctrl As Object: Set ctrl = m_lastHoveredControl.GetControl
    '
    If TypeOf ctrl Is MSForms.ComboBox Then Set m_lastCombo = ctrl
    If m_lastCombo Is Nothing Then
        m_isLastComboOn = False
    Else
        m_isLastComboOn = (m_lastCombo.TopIndex >= 0)
    End If
End Sub

'*******************************************************************************
'Callback hook function - monitors mouse messages
'*******************************************************************************
Public Sub ProcessMouseData(ByVal ncode As Long _
                          , ByVal wParam As Long _
                          , ByRef lParam As MOUSEHOOKSTRUCTEX)
    If m_doingEvents Then Exit Sub
    On Error GoTo Fail 'An error must not leave the hook disarmed for good
    '
    RemoveDestroyedForms
    If m_hWndAllForms.Count = 0 Then
        UnHookMouse
        Exit Sub
    End If
    '
    If m_lastHoveredControl Is Nothing Then GoTo DelayHookAsync
    Dim fHWnd As LongPtr: fHWnd = m_lastHoveredControl.FormHandle
    '
    If Not CBool(IsWindowEnabled(fHWnd)) Then GoTo DelayHookAsync
    UpdateLastCombo
    If Not m_isLastComboOn Then
        Dim pHWnd As LongPtr: pHWnd = GetWindowUnderCursor()
        Dim className As String: className = Space$(&HFF)
        '
        If IsChild(fHWnd, pHWnd) = 0 Then GoTo DelayHookAsync
        className = Left$(className, GetClassName(pHWnd, className, Len(className)))
        If Not (className Like "F3 Server*") Then GoTo DelayHookAsync
        m_lastF3Hwnd = pHWnd
    End If
    '
    If wParam = WM_MOUSEWHEEL Or wParam = WM_MOUSEHWHEEL Then
        Dim wheelDelta As Integer: wheelDelta = GetWheelDelta(lParam.mouseData)
        Dim scrollAmount As SCROLL_AMOUNT
        Dim scrollAction As SCROLL_ACTION
        '
        scrollAmount = GetScrollAmount(wheelDelta)
        scrollAction = GetScrollAction(yWheel:=(wParam = WM_MOUSEWHEEL))
        '
        'Real H scroll direction fix - see issue #59
        If wParam = WM_MOUSEHWHEEL Then
            scrollAmount.lines = -scrollAmount.lines
            scrollAmount.pages = -scrollAmount.pages
        End If
        '
        If Not m_isLastComboOn Or scrollAction = saScrollY Then
            Dim scrollMult As Single: scrollMult = GetScrollMultiplier(wheelDelta, scrollAction)
            If scrollMult <> 1! Then
                scrollAmount.lines = scrollAmount.lines * scrollMult
                scrollAmount.pages = scrollAmount.pages * scrollMult
            End If
        End If
        '
        If m_isLastComboOn Then
            If scrollAction = saScrollY Then
                m_lastSO = m_lastSO And Not soPassScrollToParentAtMargins
                Call ScrollY(m_lastCombo, scrollAmount)
            End If
        Else
            Select Case scrollAction
            Case saScrollY
                Call ScrollY(m_lastHoveredControl.GetControl, scrollAmount)
            Case saScrollX
                Call ScrollX(m_lastHoveredControl.GetControl, scrollAmount)
            Case saZoom
                Call Zoom(m_lastHoveredControl.GetControl, scrollAmount)
            End Select
        End If
    Else
        'Here you could implement logic for:
        'WM_MOUSEMOVE
        'WM_LBUTTONDOWN
        'WM_LBUTTONUP
        'WM_LBUTTONDBLCLK
        'WM_RBUTTONDOWN
        'WM_RBUTTONUP
        'WM_RBUTTONDBLCLK
        'WM_MBUTTONDOWN
        'WM_MBUTTONUP
        'WM_MBUTTONDBLCLK
        '
        'Mouse drag by scroll wheel example:
        Static lastX As Single
        Static lastY As Single
        Const sLines As Long = 3 'Constant number of lines to scroll - change as needed
        Const VK_MBUTTON As Long = &H4
        '
        If wParam = WM_MBUTTONDOWN Then
            lastX = lParam.tagMOUSEHOOKSTRUCT.pt.x
            lastY = lParam.tagMOUSEHOOKSTRUCT.pt.y
        End If
        '
        If GetKeyState(VK_MBUTTON) And &H8000 Then
            If IsShiftKeyDown() Then
                scrollAmount.lines = sLines * Sgn(lastX - lParam.tagMOUSEHOOKSTRUCT.pt.x)
                If m_isLastComboOn Then GoTo DelayHookAsync
                Call ScrollX(m_lastHoveredControl.GetControl, scrollAmount)
            Else
                scrollAmount.lines = sLines * Sgn(lastY - lParam.tagMOUSEHOOKSTRUCT.pt.y)
                Call ScrollY(m_lastHoveredControl.GetControl, scrollAmount)
            End If
            lastX = lParam.tagMOUSEHOOKSTRUCT.pt.x
            lastY = lParam.tagMOUSEHOOKSTRUCT.pt.y
        End If
        '
        'Mouse side buttons example:
        If wParam = WM_XBUTTONDOWN Then
            Const HIGH_VALUE  As Single = 10000000
            '
            If lParam.mouseData = &H20000 Then
                scrollAmount.lines = HIGH_VALUE
                ScrollY m_lastHoveredControl.GetControl, scrollAmount
            ElseIf lParam.mouseData = &H10000 Then
                scrollAmount.lines = -HIGH_VALUE
                ScrollY m_lastHoveredControl.GetControl, scrollAmount
            End If
        End If
    End If
    '
    m_doingEvents = True 'Avoid other hook calls while other events are processed
    DoEvents
    m_doingEvents = False
    m_isMovingFocus = False 'Our focus moves and their Scroll events are done
    '
    'Make sure VBE is not activated as this would make the forms lose focus
    Const VBELabel As String = "Microsoft Visual Basic for Applications*"
    Dim foreHWnd As LongPtr: foreHWnd = GetForegroundWindow()
    If foreHWnd <> fHWnd Then
        m_needsActivation = GetWindowCaption(foreHWnd) Like VBELabel
    End If
    If Not m_needsActivation Then HookMouseIfNeeded
Exit Sub
DelayHookAsync:
    m_isMovingFocus = False
    m_needsHooking = True
Exit Sub
Fail:
    m_doingEvents = False
    m_isMovingFocus = False
    m_needsHooking = True
End Sub

'*******************************************************************************
'Returns the String Caption of a Window identified by a handle
'*******************************************************************************
Private Function GetWindowCaption(ByVal hwnd As LongPtr) As String
    Dim bufferLength As Long: bufferLength = GetWindowTextLength(hwnd)
    GetWindowCaption = Space$(bufferLength)
    GetWindowText hwnd, GetWindowCaption, bufferLength + 1
End Function

'*******************************************************************************
'Get the type of scroll action by reading Shift and Control key states
'*******************************************************************************
Private Function GetScrollAction(ByVal yWheel As Boolean) As SCROLL_ACTION
    If yWheel Then
        If IsShiftKeyDown() And CBool(m_lastSO And soUseShiftForPerpendicularScroll) Then
            GetScrollAction = saScrollX
        ElseIf IsControlKeyDown() And CBool(m_lastSO And soUseCtrlToZoom) Then
            GetScrollAction = saZoom
        Else
            GetScrollAction = saScrollY
        End If
    Else
        If IsShiftKeyDown() And CBool(m_lastSO And soUseShiftForPerpendicularScroll) Then
            GetScrollAction = saScrollY
        ElseIf IsControlKeyDown() And CBool(m_lastSO And soUseCtrlToZoom) Then
            GetScrollAction = saZoom
        Else
            GetScrollAction = saScrollX
        End If
    End If
End Function

'*******************************************************************************
'Get the wheel delta from mouseData Double Word's HiWord
'The LoWord is undefined and reserved
'*******************************************************************************
Private Function GetWheelDelta(ByVal dwMouseData As Long) As Integer
    GetWheelDelta = HiWord(dwMouseData)
End Function

'*******************************************************************************
'Function to retrieve the High Word (16-bit) from a Double Word (32-bit)
'*******************************************************************************
Private Function HiWord(ByVal dWord As Long) As Integer
    HiWord = VBA.Int(dWord / &H10000)
End Function

'*******************************************************************************
'Get the scroll amount (lines or pages) for a mouse wheel scroll value
'*******************************************************************************
Private Function GetScrollAmount(ByVal scrollValue As Integer) As SCROLL_AMOUNT
    Dim systemScrollLines As Long: systemScrollLines = GetUserScrollLines()
    Dim scrollAmount As SCROLL_AMOUNT
    '
    If systemScrollLines = -1 Then
        scrollAmount.pages = scrollValue / WHEEL_DELTA
    Else
        scrollAmount.lines = scrollValue / WHEEL_DELTA * systemScrollLines
    End If
    '
    GetScrollAmount = scrollAmount
End Function

'*******************************************************************************
'Returns a progressive speed multiplier for consecutive rapid notched wheel ticks
'   in the same direction on the same control and axis. Precision touchpads and
'   Zoom stay at 1x
'*******************************************************************************
Private Function GetScrollMultiplier(ByVal wheelDelta As Integer _
                                   , ByVal scrollAction As SCROLL_ACTION) As Single
    Const STREAK_WINDOW_SEC As Double = 0.18   'Only rapid continuous flicks accelerate
    Const SECONDS_PER_DAY As Double = 86400#
    Const DEAD_ZONE_TICKS As Long = 6          'Initial ticks kept at 1x for precision
    Const STEP_GAIN As Single = 0.08!          'Gentle ramp per tick after dead zone
    Const MAX_MULTIPLIER As Single = 2.5!
    '
    GetScrollMultiplier = 1!
    If Not CBool(m_lastSO And soUseProgressiveScroll) Then Exit Function
    If scrollAction = saZoom Or Math.Abs(CLng(wheelDelta)) < WHEEL_DELTA Then
        m_scrollStreak = 0
        Exit Function
    End If
    '
    Dim nowSec As Double: nowSec = VBA.Timer
    Dim dt As Double: dt = nowSec - m_lastScrollTime
    If dt < 0 Then dt = dt + SECONDS_PER_DAY 'Midnight rollover
    '
    Dim dir As Integer: dir = Sgn(wheelDelta)
    If m_scrollStreak > 0 And dt <= STREAK_WINDOW_SEC _
       And scrollAction = m_lastScrollAction And dir = m_lastScrollDir Then
        Dim maxStreak As Long: maxStreak = DEAD_ZONE_TICKS - VBA.Int(-(MAX_MULTIPLIER - 1!) / STEP_GAIN)
        If m_scrollStreak < maxStreak Then m_scrollStreak = m_scrollStreak + 1
    Else
        m_scrollStreak = 1
    End If
    m_lastScrollTime = nowSec
    m_lastScrollAction = scrollAction
    m_lastScrollDir = dir
    '
    If m_scrollStreak > DEAD_ZONE_TICKS Then
        Dim mult As Single: mult = 1! + (m_scrollStreak - DEAD_ZONE_TICKS) * STEP_GAIN
        If mult > MAX_MULTIPLIER Then mult = MAX_MULTIPLIER
        GetScrollMultiplier = mult
    End If
End Function

'*******************************************************************************
'Get the number of scroll lines (or page = -1) that are set in the system
'*******************************************************************************
Private Function GetUserScrollLines() As Long
    Dim result As Long: result = 3 'default
    '
    SystemParametersInfo SPI_GETWHEELSCROLLLINES, 0, result, 0
    GetUserScrollLines = result
End Function

'*******************************************************************************
'Returns the whole number of lines to scroll for controls that can only scroll
'   by whole lines or columns (ListBox, ComboBox, TextBox) and keeps the rest of
'   the fraction in 'carry' for the next wheel message. High resolution wheels
'   and precision touchpads send many deltas smaller than WHEEL_DELTA, which
'   would otherwise round to zero lines and never scroll these controls at all,
'   or would simply pass the scroll to the parent
'*******************************************************************************
Private Function TakeWholeLines(ByVal lines As Single _
                              , ByRef carry As Single) As Long
    If Sgn(lines) <> Sgn(carry) Then carry = 0 'Direction changed
    carry = carry + lines
    TakeWholeLines = Fix(carry)
    carry = carry - TakeWholeLines
End Function

'*******************************************************************************
'Vertically scroll a control or the hooked Form itself
'*******************************************************************************
Private Sub ScrollY(ByVal ctrl As Object, ByRef scrollAmount As SCROLL_AMOUNT)
    Const scrollPointsPerLine As Single = 6
    Dim ctrlType As CONTROL_TYPE: ctrlType = GetControlType(ctrl)
    '
    Select Case ctrlType
        Case ctNone
            Exit Sub
        Case ctCombo, ctList
            Call ListScrollY(ctrl, scrollAmount, ctrlType)
        Case ctFrame, ctPage, ctMulti, ctForm
            If ctrlType = ctMulti Then
                If ctrl.Pages.Count = 0 Then
                    ScrollY ctrl.Parent, scrollAmount
                    Exit Sub
                End If
                Set ctrl = ctrl.SelectedItem
                ctrlType = ctPage
            End If
            '
            Dim lastScrollTop As Single
            Dim newScrollTop As Single
            Dim maxScroll As Single
            '
            'Store the Top position of the scroll. Can throw - must guard
            On Error Resume Next
            lastScrollTop = ctrl.ScrollTop
            If Err.Number <> 0 Then
                Err.Clear
                Exit Sub
            End If
            On Error GoTo 0
            '
            'Compute the new Top position
            newScrollTop = lastScrollTop _
                - scrollAmount.lines * scrollPointsPerLine _
                - scrollAmount.pages * ctrl.InsideHeight
            '
            'Clamp the new scroll value
            maxScroll = ctrl.ScrollHeight - ctrl.InsideHeight
            If newScrollTop > maxScroll Then newScrollTop = maxScroll
            If newScrollTop < 0 Then newScrollTop = 0
            '
            'Apply new scroll if needed
            If ctrl.ScrollTop <> newScrollTop Then
                ctrl.ScrollTop = newScrollTop
                If ctrlType = ctForm Then ctrl.Repaint
            End If
            '
            'If scroll hasn't changed pass scroll to parent when non-scrollable or at margin
            If ctrl.ScrollTop = lastScrollTop And ctrlType <> ctForm Then
                If maxScroll <= 0 Or CBool(m_lastSO And soPassScrollToParentAtMargins) Then
                    If ctrlType = ctPage Then Set ctrl = ctrl.Parent 'Multi
                    Call ScrollY(ctrl.Parent, scrollAmount)
                End If
            End If
        Case ctText
            Call TBoxScrollY(ctrl, scrollAmount)
        Case Else
            'Control is not scrollable. Pass scroll to parent
            Dim parentCtrlType As CONTROL_TYPE
            '
            On Error Resume Next 'Necessary during Form Init
            parentCtrlType = GetControlType(ctrl.Parent)
            On Error GoTo 0
            If parentCtrlType <> ctNone Then ScrollY ctrl.Parent, scrollAmount
    End Select
End Sub

'*******************************************************************************
'Vertically scroll a ComboBox or a ListBox control
'*******************************************************************************
Private Sub ListScrollY(ByVal ctrl As Object _
                      , ByRef scrollAmount As SCROLL_AMOUNT _
                      , ByVal ctrlType As CONTROL_TYPE)
    Dim lastTopIndex As Long: lastTopIndex = ctrl.TopIndex
    Dim newTopIndex As Long
    '
    If Not ctrl.Enabled Or ctrl.ListCount = 0 Or (ctrlType = ctCombo And lastTopIndex < 0) Then
        'Cannot scroll. Pass the unrounded amount to the parent for smooth scrolling
        Call ScrollY(ctrl.Parent, scrollAmount)
        Exit Sub
    End If
    If scrollAmount.lines <> 0 Then
        scrollAmount.lines = TakeWholeLines(scrollAmount.lines, m_lineCarryY)
        If scrollAmount.lines = 0 Then Exit Sub 'Not a whole line yet
        newTopIndex = lastTopIndex - scrollAmount.lines
    Else
        Dim linesPerPage As Long
        '
        scrollAmount.pages = TakeWholeLines(scrollAmount.pages, m_lineCarryY)
        If scrollAmount.pages = 0 Then Exit Sub 'Not a whole page yet
        If ctrlType = ctCombo Then
            linesPerPage = ctrl.ListRows
        Else
            ctrl.TopIndex = ctrl.ListCount - 1
            linesPerPage = VBA.Int(ctrl.ListCount - ctrl.TopIndex)
            ctrl.TopIndex = lastTopIndex
        End If
        newTopIndex = lastTopIndex - scrollAmount.pages * linesPerPage
    End If
    '
    'Clamp the new scroll top
    If newTopIndex < 0 Then
        newTopIndex = 0
    ElseIf newTopIndex >= ctrl.ListCount Then
        newTopIndex = ctrl.ListCount - 1
    End If
    '
    On Error Resume Next 'could fail for undropped ComboBox
    If lastTopIndex <> newTopIndex Then ctrl.TopIndex = newTopIndex
    If Err.Number <> 0 Then
        Err.Clear
        Call ScrollY(ctrl.Parent, scrollAmount)
        Exit Sub
    End If
    On Error GoTo 0
    '
    If ctrl.TopIndex = lastTopIndex Then
        If CBool(m_lastSO And soPassScrollToParentAtMargins) Then
            Call ScrollY(ctrl.Parent, scrollAmount)
        ElseIf ctrlType = ctList And lastTopIndex = 0 Then
            If newTopIndex > 0 Or ctrl.ListCount = 1 Then
                Call ScrollY(ctrl.Parent, scrollAmount)
            Else
                ctrl.TopIndex = 1
                If ctrl.TopIndex = 0 Then
                    Call ScrollY(ctrl.Parent, scrollAmount)
                Else
                    ctrl.TopIndex = 0
                End If
            End If
        End If
    End If
End Sub

'*******************************************************************************
'Vertically scroll a TextBox control (cached O(1) CurLine + WM_SETREDRAW)
'*******************************************************************************
Private Sub TBoxScrollY(ByVal tbox As MSForms.TextBox _
                      , ByRef scrollAmount As SCROLL_AMOUNT)
    If Not tbox.Enabled Or Not tbox.MultiLine Or tbox.TextLength = 0 Then
        ScrollY tbox.Parent, scrollAmount
        Exit Sub
    End If
    '
    Dim origAmount As SCROLL_AMOUNT: origAmount = scrollAmount
    Dim deltaLines As Long
    If scrollAmount.lines <> 0 Then 'Can only scroll whole lines
        deltaLines = -TakeWholeLines(scrollAmount.lines, m_lineCarryY)
        If deltaLines = 0 Then Exit Sub 'Not a whole line yet
    End If
    '
    Dim hF3 As LongPtr
    If GetControlType(tbox.Parent) = ctForm Then
        hF3 = m_lastF3Hwnd
    Else
        hF3 = GetFormHandle(tbox.Parent)
    End If
    Dim passToParent As Boolean
    Dim needParentPass As Boolean
    '
    m_isMovingFocus = True 'Let MouseOverControl cancel the resulting scrolls
    If hF3 <> NullPtr Then SendMessage hF3, WM_SETREDRAW, NullPtr, NullPtr
    On Error GoTo Cleanup
    '
    tbox.SetFocus
    '
    'Store current state
    Dim selectionStart As Long:  selectionStart = tbox.SelStart
    Dim selectionLength As Long: selectionLength = tbox.SelLength
    Dim startY As Long:          startY = tbox.CurY
    Dim startLine As Long:       startLine = tbox.CurLine
    '
    'Determine line characteristics once per TextBox layout/font/zoom/content state
    Dim wasCached As Boolean: wasCached = IsTBoxMetricsCached(tbox, hF3)
    If Not wasCached Then MeasureTBoxMetrics tbox, hF3
    '
    If m_tbCache.linesPerPage <= 0 Or m_tbCache.linesPerPage >= tbox.LineCount Or m_tbCache.hmPerLine <= 0 Then
        If Not wasCached Then
            tbox.SelStart = selectionStart
            tbox.SelLength = selectionLength
        End If
        passToParent = True
        GoTo Cleanup
    End If
    '
    Dim adjY As Long: adjY = UnwrapTBoxCoord(startY, m_tbCache.topAdjust)
    Dim rawTop As Single: rawTop = startLine - (adjY - m_tbCache.minY) / m_tbCache.hmPerLine
    Dim maxTop As Long: maxTop = tbox.LineCount - m_tbCache.linesPerPage
    '
    'Self-heal if cached metrics drifted (e.g. form moved to monitor with different DPI)
    If wasCached And (rawTop < -1! Or rawTop > maxTop + 1!) Then
        MeasureTBoxMetrics tbox, hF3
        wasCached = False
        If m_tbCache.linesPerPage <= 0 Or m_tbCache.linesPerPage >= tbox.LineCount Or m_tbCache.hmPerLine <= 0 Then
            tbox.SelStart = selectionStart
            tbox.SelLength = selectionLength
            passToParent = True
            GoTo Cleanup
        End If
        adjY = UnwrapTBoxCoord(startY, m_tbCache.topAdjust)
        rawTop = startLine - (adjY - m_tbCache.minY) / m_tbCache.hmPerLine
        maxTop = tbox.LineCount - m_tbCache.linesPerPage
    End If
    '
    Dim topLine As Long: topLine = CLng(rawTop)
    If topLine < 0 Then topLine = 0
    If topLine > maxTop Then topLine = maxTop
    '
    If scrollAmount.lines = 0 Then
        deltaLines = -TakeWholeLines(scrollAmount.pages * m_tbCache.linesPerPage, m_lineCarryY)
        If deltaLines = 0 Then
            If Not wasCached Then
                tbox.CurLine = topLine
                tbox.Visible = False
                tbox.SelStart = selectionStart
                tbox.SelLength = selectionLength
                tbox.Visible = True
                tbox.SetFocus
            End If
            GoTo Cleanup
        End If
    End If
    '
    Dim newTop As Long: newTop = topLine + deltaLines
    If newTop < 0 Then newTop = 0
    If newTop > maxTop Then newTop = maxTop
    '
    If newTop = topLine Then
        'Already at top or bottom margin; avoid Visible toggle unless metrics just probed
        If Not wasCached Then
            tbox.CurLine = topLine
            tbox.Visible = False
            tbox.SelStart = selectionStart
            tbox.SelLength = selectionLength
            tbox.Visible = True
            tbox.SetFocus
        End If
        needParentPass = CBool(m_lastSO And soPassScrollToParentAtMargins)
        GoTo Cleanup
    End If
    '
    If Not wasCached Then
        'MeasureTBoxMetrics left viewport at bottom; setting CurLine jumps directly to newTop at top
        tbox.CurLine = newTop
    ElseIf newTop < topLine Then
        'Scrolling up: CurLine places newTop at the top edge of the viewport
        tbox.CurLine = newTop
    Else
        'Scrolling down: CurLine places the bottom visible line at the bottom edge -> top = newTop
        tbox.CurLine = newTop + m_tbCache.linesPerPage - 1
    End If
    '
    'Restore Selection. Must hide textBox first to lock scroll (hidden by WM_SETREDRAW)
    tbox.Visible = False
    tbox.SelStart = selectionStart
    tbox.SelLength = selectionLength
    tbox.Visible = True
    tbox.SetFocus
    '
    'If viewport did not move despite newTop <> topLine, cache drifted (e.g. same-length
    '   edit toggled horizontal scrollbar visibility); invalidate so next tick re-measures
    If tbox.CurY = startY Then
        m_tbCache.valid = False
        needParentPass = CBool(m_lastSO And soPassScrollToParentAtMargins)
    End If
    '
Cleanup:
    On Error GoTo 0
    If hF3 <> NullPtr Then
        SendMessage hF3, WM_SETREDRAW, 1, NullPtr
        InvalidateRect hF3, NullPtr, 0
    End If
    If passToParent Or needParentPass Then ScrollY tbox.Parent, origAmount
End Sub

'*******************************************************************************
'Returns the compounded Zoom percentage across all ancestor containers
'*******************************************************************************
Private Function GetTBoxTotalZoom(ByVal tbox As MSForms.TextBox) As Long
    Dim p As Object: Set p = tbox.Parent
    Dim z As Long: z = 100
    '
    On Error Resume Next
    Do While Not p Is Nothing
        Dim pz As Long: pz = 0
        pz = p.Zoom
        If pz > 0 Then z = (z * pz) \ 100
        Dim nextP As Object: Set nextP = Nothing
        Set nextP = p.Parent
        Set p = nextP
    Loop
    On Error GoTo 0
    GetTBoxTotalZoom = z
End Function

'*******************************************************************************
'Returns True if cached vertical metrics still match the given TextBox state
'*******************************************************************************
Private Function IsTBoxMetricsCached(ByVal tbox As MSForms.TextBox _
                                   , ByVal hF3 As LongPtr) As Boolean
    With m_tbCache
        If Not .valid Then Exit Function
        If .tbPtr <> ObjPtr(tbox) Or .containerHwnd <> hF3 Then Exit Function
        If .lineCount <> tbox.LineCount Or .textLen <> tbox.TextLength Then Exit Function
        If .tbHeight <> tbox.Height Or .tbWidth <> tbox.Width Then Exit Function
        If .scrollBars <> tbox.ScrollBars Or .wordWrap <> tbox.WordWrap Then Exit Function
        If .specialEffect <> tbox.SpecialEffect Or .borderStyle <> tbox.BorderStyle Then Exit Function
        If .selectionMargin <> tbox.SelectionMargin Or .passwordChar <> tbox.PasswordChar Then Exit Function
        If .parentZoom <> GetTBoxTotalZoom(tbox) Then Exit Function
        With tbox.Font
            If m_tbCache.fontSize <> .Size Or m_tbCache.fontWeight <> .Weight _
               Or m_tbCache.fontItalic <> .Italic Or m_tbCache.fontName <> .Name Then Exit Function
        End With
    End With
    IsTBoxMetricsCached = True
End Function

'*******************************************************************************
'Measures TextBox vertical line metrics once (caller keeps WM_SETREDRAW = 0)
'*******************************************************************************
Private Sub MeasureTBoxMetrics(ByVal tbox As MSForms.TextBox _
                             , ByVal hF3 As LongPtr)
    Dim lc As Long: lc = tbox.LineCount
    Dim pZoom As Long: pZoom = GetTBoxTotalZoom(tbox)
    Dim fName As String: fName = tbox.Font.Name
    Dim fSize As Single: fSize = tbox.Font.Size
    Dim fWeight As Integer: fWeight = tbox.Font.Weight
    Dim fItalic As Boolean: fItalic = tbox.Font.Italic
    Dim minY As Long, linesPerPage As Long
    Dim hmPerLine As Single, topAdjust As Long
    '
    With tbox
        .CurLine = 0
        .CurY = 0
        minY = .CurY
        Dim currY As Long: currY = minY
        Dim lastY As Long, i As Long
        '
        For i = 1 To lc - 1
            lastY = currY
            .CurLine = i
            currY = .CurY
            If currY = lastY Then Exit For
        Next i
        If i < lc Then linesPerPage = i Else linesPerPage = lc
        '
        If linesPerPage > 0 And linesPerPage < lc Then
            .CurLine = lc - 1
            Dim lastSelStart As Long: lastSelStart = .SelStart
            .CurLine = 0
            .Visible = False
            .SelStart = lastSelStart
            .SelLength = 0
            .Visible = True
            .SetFocus
            '
            Dim bottomY As Long: bottomY = .CurY
            .CurLine = lc - 1
            .Visible = False
            .SelStart = 0
            .SelLength = 0
            .Visible = True
            .SetFocus
            '
            If bottomY > minY Then
                hmPerLine = (bottomY - minY) / (lc - 1)
            Else
                hmPerLine = (minY - .CurY) / (lc - linesPerPage)
                minY = VBA.Int(bottomY - hmPerLine * (lc - 1))
            End If
            If hmPerLine > 0 Then
                topAdjust = .CurY - minY + (lc - linesPerPage) * hmPerLine
                If Abs(topAdjust) <= 2 Then topAdjust = 0 'Rounding error
            End If
        End If
    End With
    '
    With m_tbCache
        .tbPtr = ObjPtr(tbox)
        .containerHwnd = hF3
        .lineCount = lc
        .textLen = tbox.TextLength
        .tbHeight = tbox.Height
        .tbWidth = tbox.Width
        .fontName = fName
        .fontSize = fSize
        .fontWeight = fWeight
        .fontItalic = fItalic
        .scrollBars = tbox.ScrollBars
        .wordWrap = tbox.WordWrap
        .specialEffect = tbox.SpecialEffect
        .borderStyle = tbox.BorderStyle
        .selectionMargin = tbox.SelectionMargin
        .passwordChar = tbox.PasswordChar
        .parentZoom = pZoom
        .minY = minY
        .linesPerPage = linesPerPage
        .hmPerLine = hmPerLine
        .topAdjust = topAdjust
        .valid = True
    End With
End Sub

'*******************************************************************************
'Unwraps FM20's 16-bit unsigned pixel-to-himetric coordinate wraparound
'*******************************************************************************
Private Function UnwrapTBoxCoord(ByVal v As Long, ByVal wrapMod As Long) As Long
    If wrapMod > 0 And v > wrapMod \ 2 Then
        UnwrapTBoxCoord = v - wrapMod
    Else
        UnwrapTBoxCoord = v
    End If
End Function

'*******************************************************************************
'Horizontally scroll a control or the hooked Form itself
'Code is very similar to the ScrollY method with main difference being that
'   all values are relative to the Left instead of the Top side
'*******************************************************************************
Private Sub ScrollX(ByVal ctrl As Object, ByRef scrollAmount As SCROLL_AMOUNT)
    Const scrollPointsPerColumn As Single = 15
    Dim ctrlType As CONTROL_TYPE: ctrlType = GetControlType(ctrl)
    '
    Select Case ctrlType
        Case ctNone
            Exit Sub
        Case ctList
            Call ListScrollX(ctrl, scrollAmount)
        Case ctFrame, ctPage, ctMulti, ctForm
            If ctrlType = ctMulti Then
                If ctrl.Pages.Count = 0 Then
                    ScrollX ctrl.Parent, scrollAmount
                    Exit Sub
                End If
                Set ctrl = ctrl.SelectedItem
                ctrlType = ctPage
            End If
            '
            Dim lastScrollLeft As Single
            Dim newScrollLeft As Single
            Dim maxScroll As Single
            '
            'Store the Left position of the scroll. Can throw - must guard
            On Error Resume Next
            lastScrollLeft = ctrl.ScrollLeft
            If Err.Number <> 0 Then
                Err.Clear
                Exit Sub
            End If
            On Error GoTo 0
            '
            'Compute the new Left position
            newScrollLeft = lastScrollLeft _
                - scrollAmount.lines * scrollPointsPerColumn _
                - scrollAmount.pages * ctrl.InsideWidth
            '
            'Clamp the new scroll value
            maxScroll = ctrl.ScrollWidth - ctrl.InsideWidth
            If newScrollLeft > maxScroll Then newScrollLeft = maxScroll
            If newScrollLeft < 0 Then newScrollLeft = 0
            '
            'Apply new scroll if needed
            If ctrl.ScrollLeft <> newScrollLeft Then
                ctrl.ScrollLeft = newScrollLeft
                If ctrlType = ctForm Then ctrl.Repaint
            End If
            '
            'If scroll hasn't changed pass scroll to parent when non-scrollable or at margin
            If ctrl.ScrollLeft = lastScrollLeft And ctrlType <> ctForm Then
                If maxScroll <= 0 Or CBool(m_lastSO And soPassScrollToParentAtMargins) Then
                    If ctrlType = ctPage Then Set ctrl = ctrl.Parent 'Multi
                    ScrollX ctrl.Parent, scrollAmount
                End If
            End If
        Case Else
            'Control is not scrollable. Pass scroll to parent
            Dim parentCtrlType As CONTROL_TYPE
            '
            On Error Resume Next 'Necessary during Form Init
            parentCtrlType = GetControlType(ctrl.Parent)
            On Error GoTo 0
            If parentCtrlType <> ctNone Then ScrollX ctrl.Parent, scrollAmount
    End Select
End Sub

'*******************************************************************************
'Horizontally scroll a ListBox control
'*******************************************************************************
Private Sub ListScrollX(ByVal lbox As Object _
                      , ByRef scrollAmount As SCROLL_AMOUNT)
    Const WM_KEYDOWN As Long = &H100
    Const VK_LEFT = &H25
    Const VK_RIGHT = &H27
    Const colsPerPage As Long = 15
    '
    If Not lbox.Enabled Or lbox.ListCount = 0 Or Not ListCanScrollX(lbox) Then
        ScrollX lbox.Parent, scrollAmount
        Exit Sub
    End If
    '
    Dim msgCount As Long
    '
    If scrollAmount.lines <> 0 Then 'Can only scroll whole columns
        msgCount = TakeWholeLines(scrollAmount.lines, m_lineCarryX)
    Else
        msgCount = TakeWholeLines(scrollAmount.pages * colsPerPage, m_lineCarryX)
    End If
    If msgCount = 0 Then Exit Sub 'Not a whole column yet
    '
    m_isMovingFocus = True 'Let MouseOverControl cancel the resulting scrolls
    lbox.SetFocus
    If msgCount > 0 Then
        'A single left key will considerably move the scroll bar
        PostMessage lbox.[_GethWnd], WM_KEYDOWN, VK_LEFT, 0
    Else
        Dim i As Long
        '
        For i = 1 To Math.Abs(msgCount)
            PostMessage lbox.[_GethWnd], WM_KEYDOWN, VK_RIGHT, 0
        Next i
    End If
End Sub

'*******************************************************************************
'Returns True if a ListBox's columns exceed its width (horizontal scrollbar)
'*******************************************************************************
Private Function ListCanScrollX(ByVal lbox As Object) As Boolean
    Const DEFAULT_COL_WIDTH_PT As Single = 72! 'MSForms default column width (1 inch)
    Const BORDER_3D_PT As Single = 4!          '3D SpecialEffect border (2 pt each side)
    Const BORDER_SINGLE_PT As Single = 1.5!    'Flat single-line border (0.75 pt each side)
    Dim colCount As Long: colCount = lbox.ColumnCount
    If colCount = 0 Then Exit Function
    If colCount < 0 Then
        On Error Resume Next
        colCount = UBound(lbox.List, 2) - LBound(lbox.List, 2) + 1
        If Err.Number <> 0 Then colCount = 1: Err.Clear
        On Error GoTo 0
    End If
    '
    Dim cw As String: cw = lbox.ColumnWidths
    Dim totalWidth As Single
    If LenB(cw) = 0 Then
        If colCount <= 1 Then Exit Function
        totalWidth = colCount * DEFAULT_COL_WIDTH_PT
    Else
        Dim parts() As String: parts = Split(cw, ";")
        Dim i As Long
        For i = 0 To colCount - 1
            Dim part As String
            If i <= UBound(parts) Then part = Trim$(parts(i)) Else part = vbNullString
            If LenB(part) > 0 Then
                totalWidth = totalWidth + Val(Replace$(part, ",", "."))
            Else
                totalWidth = totalWidth + lbox.Width
            End If
        Next i
    End If
    '
    Dim borderWidth As Single
    If lbox.SpecialEffect <> fmSpecialEffectFlat Then
        borderWidth = BORDER_3D_PT
    ElseIf lbox.BorderStyle = fmBorderStyleSingle Then
        borderWidth = BORDER_SINGLE_PT
    End If
    ListCanScrollX = (totalWidth > lbox.Width - borderWidth)
End Function

'*******************************************************************************
'Zooms controls using mouse scroll
'*******************************************************************************
Private Sub Zoom(ByVal ctrl As Object, ByRef scrollAmount As SCROLL_AMOUNT _
               , Optional ByVal zoomDelta As Long = 0)
    Const minZoom As Integer = 10
    Const maxZoom As Integer = 400
    Dim ctrlType As CONTROL_TYPE: ctrlType = GetControlType(ctrl)
    '
    Select Case ctrlType
        Case ctNone
            Exit Sub
        Case ctFrame, ctPage, ctMulti, ctForm
            If ctrlType = ctMulti Then
                If ctrl.Pages.Count = 0 Then
                    Zoom ctrl.Parent, scrollAmount, zoomDelta
                    Exit Sub
                End If
                Set ctrl = ctrl.SelectedItem
                ctrlType = ctPage
            End If
            '
            If zoomDelta = 0 Then
                zoomDelta = TakeWholeLines(scrollAmount.lines * 5 + scrollAmount.pages * 25, m_zoomCarry)
                If zoomDelta = 0 Then Exit Sub
            End If
            '
            Dim lastZoom As Single
            Dim newZoom As Single
            '
            lastZoom = ctrl.Zoom
            '
            'Compute the new zoom
            newZoom = lastZoom + zoomDelta
            '
            'Clamp the new zoom value
            If newZoom > maxZoom Then newZoom = maxZoom
            If newZoom < minZoom Then newZoom = minZoom
            '
            'Apply new zoom if needed
            If lastZoom <> newZoom Then
                ctrl.Zoom = newZoom
                If ctrlType = ctForm Then ctrl.Repaint
            End If
            '
            'If zoom hasn't changed pass zoom to parent control
            If m_lastSO And soPassScrollToParentAtMargins Then
                If ctrl.Zoom = lastZoom And ctrlType <> ctForm Then
                    If ctrlType = ctPage Then Set ctrl = ctrl.Parent 'Multi
                    Zoom ctrl.Parent, scrollAmount, zoomDelta
                End If
            End If
        Case Else
            'Control cannot be zoomed. Pass zoom to parent
            Dim parentCtrlType As CONTROL_TYPE
            '
            On Error Resume Next 'Necessary during Form Init
            parentCtrlType = GetControlType(ctrl.Parent)
            On Error GoTo 0
            If parentCtrlType <> ctNone Then Zoom ctrl.Parent, scrollAmount
    End Select
End Sub

'*******************************************************************************
'Get enum of Control Type
'*******************************************************************************
Private Function GetControlType(ByVal objControl As Object) As CONTROL_TYPE
    If objControl Is Nothing Then
        GetControlType = ctNone
        Exit Function
    End If
    Select Case TypeName(objControl)
        Case "ComboBox"
            GetControlType = ctCombo
        Case "Frame"
            GetControlType = ctFrame
        Case "ListBox"
            GetControlType = ctList
        Case "MultiPage"
            GetControlType = ctMulti
        Case "Page"
            GetControlType = ctPage
        Case "TextBox"
            GetControlType = ctText
        Case Else
            If TypeOf objControl Is MSForms.UserForm Then
                GetControlType = ctForm
            Else
                GetControlType = ctOther
            End If
    End Select
End Function

'*******************************************************************************
'Returns the Window Handle for a UserForm
'https://docs.microsoft.com/en-us/windows/desktop/api/shlwapi/nf-shlwapi-iunknown_getwindow
'*******************************************************************************
Private Function GetFormHandle(ByVal objForm As MSForms.UserForm) As LongPtr
    IUnknown_GetWindow objForm, VarPtr(GetFormHandle)
End Function

'*******************************************************************************
'Get Shift/Control Key State
'https://docs.microsoft.com/en-us/windows/desktop/api/winuser/nf-winuser-getkeystate
'https://docs.microsoft.com/en-us/windows/desktop/inputdev/virtual-key-codes
'*******************************************************************************
Private Function IsShiftKeyDown() As Boolean
    Const VK_SHIFT As Long = &H10
    '
    IsShiftKeyDown = CBool(GetKeyState(VK_SHIFT) And &H8000) 'hi-order bit only
End Function
Private Function IsControlKeyDown() As Boolean
    Const VK_CONTROL As Long = &H11
    '
    IsControlKeyDown = CBool(GetKeyState(VK_CONTROL) And &H8000)
End Function

'*******************************************************************************
'Returns the handle for the window currently under cursor
'*******************************************************************************
Private Function GetWindowUnderCursor() As LongPtr
    Dim pt As POINTAPI: GetCursorPos pt
    #If Win64 Then
        GetWindowUnderCursor = WindowFromPoint(MemLongPtr(VarPtr(pt)))
    #Else
        GetWindowUnderCursor = WindowFromPoint(pt.x, pt.y)
    #End If
End Function

Private Property Get MemLongPtr(ByVal addr As LongPtr) As LongPtr
    Static pa(0 To 0) As PointerAccessor
    With pa(0)
        If .sa.cDims = 0 Then
            InitSafeArray .sa
            WritePtrNatively pa, VarPtr(.sa)
        End If
        .sa.pvData = addr
        .sa.rgsabound0.cElements = 1
        MemLongPtr = .arr(0)
        .sa.rgsabound0.cElements = 0
        .sa.pvData = NullPtr
    End With
End Property
Private Property Let MemLongPtr(ByVal addr As LongPtr, ByVal newValue As LongPtr)
    Static pa(0 To 0) As PointerAccessor
    With pa(0)
        If .sa.cDims = 0 Then
            InitSafeArray .sa
            WritePtrNatively pa, VarPtr(.sa)
        End If
        .sa.pvData = addr
        .sa.rgsabound0.cElements = 1
        .arr(0) = newValue
        .sa.rgsabound0.cElements = 0
        .sa.pvData = NullPtr
    End With
End Property
Private Sub InitSafeArray(ByRef sa As SAFEARRAY_1D)
    Const FADF_AUTO = &H1
    Const FADF_FIXEDSIZE = &H10
    sa.cDims = 1
    sa.cLocks = 1
    sa.fFeatures = FADF_AUTO Or FADF_FIXEDSIZE
End Sub
'https://github.com/WNKLER/RefTypes/discussions/3#discussion-8595790
Private Sub WritePtrNatively(ByRef ptrs() As LONG_PTR, ByVal ptr As LongPtr)
    ptrs(0) = ptr
End Sub

#End If 'End of #If Mac
