Attribute VB_Name = "MotionBankLauncher"
Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Function FindWindowW Lib "user32" ( _
        ByVal lpClassName As LongPtr, _
        ByVal lpWindowName As LongPtr) As LongPtr
    Private Declare PtrSafe Function ShowWindow Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByVal nCmdShow As Long) As Long
    Private Declare PtrSafe Function SetForegroundWindow Lib "user32" ( _
        ByVal hWnd As LongPtr) As Long
    Private Declare PtrSafe Function IsIconic Lib "user32" ( _
        ByVal hWnd As LongPtr) As Long
#Else
    Private Declare Function FindWindowW Lib "user32" ( _
        ByVal lpClassName As Long, _
        ByVal lpWindowName As Long) As Long
    Private Declare Function ShowWindow Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal nCmdShow As Long) As Long
    Private Declare Function SetForegroundWindow Lib "user32" ( _
        ByVal hWnd As Long) As Long
    Private Declare Function IsIconic Lib "user32" ( _
        ByVal hWnd As Long) As Long
#End If

Private Const SW_RESTORE As Long = 9
Private Const APP_WINDOW_TITLE As String = "PPT Motion Bank"

' Callback chính được gọi từ nút Ribbon (customUI14.xml)
Public Sub OpenMotionBank(ByVal control As IRibbonControl)
    LaunchOrFocusMotionBank
End Sub

' Hàm chạy trực tiếp để test bằng phím F5 trong cửa sổ VBA
Public Sub OpenMotionBankDirect()
    LaunchOrFocusMotionBank
End Sub

Private Sub LaunchOrFocusMotionBank()
    On Error GoTo ErrHandler

    #If VBA7 Then
        Dim hWnd As LongPtr
    #Else
        Dim hWnd As Long
    #End If

    ' 1. Nếu cửa sổ PPT Motion Bank đang chạy sẵn -> đưa lên phía trước ngay
    hWnd = FindWindowW(0, StrPtr(APP_WINDOW_TITLE))
    If hWnd <> 0 Then
        If IsIconic(hWnd) <> 0 Then
            ShowWindow hWnd, SW_RESTORE
        End If
        SetForegroundWindow hWnd
        Exit Sub
    End If

    ' 2. Tìm tệp thực thi MotionBank.exe (ưu tiên đường dẫn cài đặt chuẩn, dự phòng bản Portable)
    Dim exePath As String
    exePath = ResolveMotionBankExePath()

    If Len(exePath) = 0 Then
        MsgBox "Không tìm thấy ứng dụng MotionBank.exe." & vbCrLf & vbCrLf & _
               "Vui lòng chạy lại bộ cài PPTMotionBank_Setup.exe hoặc kiểm tra thư mục:" & vbCrLf & _
               Environ$("LOCALAPPDATA") & "\PPTMotionBank\MotionBank.exe", _
               vbExclamation, APP_WINDOW_TITLE
        Exit Sub
    End If

    Shell """" & exePath & """", vbNormalFocus
    Exit Sub

ErrHandler:
    MsgBox "Không thể khởi chạy PPT Motion Bank." & vbCrLf & _
           "Chi tiết lỗi: " & Err.Description, vbCritical, APP_WINDOW_TITLE
End Sub

Private Function ResolveMotionBankExePath() As String
    Dim candidates(1 To 3) As String
    Dim i As Long

    ' Ưu tiên 1: Cài đặt tiêu chuẩn cho từng người dùng (Inno Setup)
    candidates(1) = Environ$("LOCALAPPDATA") & "\PPTMotionBank\MotionBank.exe"
    ' Ưu tiên 2: Chế độ Portable nằm cạnh thư mục Add-in
    candidates(2) = Environ$("APPDATA") & "\Microsoft\AddIns\PPTMotionBank\MotionBank.exe"
    ' Ưu tiên 3: Chế độ phát triển (biến môi trường tùy chọn)
    If Len(Environ$("PPT_MOTION_BANK_EXE")) > 0 Then
        candidates(3) = Environ$("PPT_MOTION_BANK_EXE")
    End If

    For i = LBound(candidates) To UBound(candidates)
        If Len(candidates(i)) > 0 Then
            If Dir(candidates(i)) <> "" Then
                ResolveMotionBankExePath = candidates(i)
                Exit Function
            End If
        End If
    Next i

    ResolveMotionBankExePath = ""
End Function
