Sub BTN_REVALIDATION()
    ' ① 재검증 (기존 그대로)
    Call Run_LIVE_REVALIDATION
End Sub


Sub BTN_SAVE_AND_UPLOAD()
    ' ② 저장 및 택배업로드 덮어쓰기

    Dim pythonPath As String
    Dim scriptPath As String
    Dim shellCmd   As String
    Dim wsh        As Object
    Dim waitCode   As Long
    Dim fso        As Object

    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Python 경로 자동 탐색
    pythonPath = ""
    Dim pyBasePath As String
    Dim pyFolder   As Object
    Dim candidate  As String
    Dim pi         As Integer

    Dim pyPaths(5) As String
    pyPaths(0) = Environ("LOCALAPPDATA") & "\Programs\Python\"
    pyPaths(1) = Environ("LOCALAPPDATA") & "\Python\"
    pyPaths(2) = Environ("APPDATA") & "\Python\"
    pyPaths(3) = "C:\Python\"
    pyPaths(4) = "C:\Program Files\Python\"
    pyPaths(5) = "C:\Program Files (x86)\Python\"

    For pi = 0 To 5
        If fso.FolderExists(pyPaths(pi)) Then
            For Each pyFolder In fso.GetFolder(pyPaths(pi)).SubFolders
                candidate = pyFolder.Path & "\python.exe"
                If fso.FileExists(candidate) Then
                    pythonPath = candidate
                End If
            Next pyFolder
            candidate = pyPaths(pi) & "python.exe"
            If fso.FileExists(candidate) Then pythonPath = candidate
        End If
        If pythonPath <> "" Then Exit For
    Next pi

    If pythonPath = "" Then
        MsgBox "Python을 찾을 수 없습니다.", vbCritical
        Exit Sub
    End If

    ' 스크립트 경로 자동 탐색
    scriptPath = ""
    Dim scriptName   As String
    Dim pyBase       As String
    Dim pyProjFolder As Object
    Dim pyFile       As Object

    scriptName = "20260529-2319.py"

    Dim baseCandidates(1) As String
    baseCandidates(0) = Environ("USERPROFILE") & "\PycharmProjects\"
    baseCandidates(1) = Environ("USERPROFILE") & "\PyCharmMiscProject\"

    Dim bi As Integer
    For bi = 0 To 1
        If fso.FolderExists(baseCandidates(bi)) Then
            ' 루트 바로 아래 탐색
            For Each pyFile In fso.GetFolder(baseCandidates(bi)).Files
                If LCase(pyFile.Name) = LCase(scriptName) Then
                    scriptPath = pyFile.Path
                    Exit For
                End If
            Next pyFile
            ' 하위 폴더 탐색
            If scriptPath = "" Then
                For Each pyProjFolder In fso.GetFolder(baseCandidates(bi)).SubFolders
                    For Each pyFile In pyProjFolder.Files
                        If LCase(pyFile.Name) = LCase(scriptName) Then
                            scriptPath = pyFile.Path
                            Exit For
                        End If
                    Next pyFile
                    If scriptPath <> "" Then Exit For
                Next pyProjFolder
            End If
        End If
        If scriptPath <> "" Then Exit For
    Next bi

    If scriptPath = "" Then
        MsgBox "스크립트 파일(" & scriptName & ")을 찾을 수 없습니다.", vbCritical
        Exit Sub
    End If

    ' WORK_LIVE 저장
    ThisWorkbook.Save
    MsgBox "저장 완료! 택배업로드 덮어쓰기를 시작합니다.", vbInformation

    ' Python 호출 MODE=UPLOAD
    Dim livePath As String
    livePath = ThisWorkbook.FullName

    shellCmd = "cmd /c """"" & pythonPath & """ -X utf8 """ & _
               scriptPath & """ """ & livePath & """ """"UPLOAD"""""""

    Set wsh = CreateObject("WScript.Shell")
    Application.StatusBar = "🔄 택배업로드 덮어쓰기 중..."
    waitCode = wsh.Run(shellCmd, 0, True)
    Application.StatusBar = False

    If waitCode = 0 Then
        MsgBox "✅ 택배업로드 덮어쓰기 완료!", vbInformation
    Else
        MsgBox "❌ 오류 발생! 바탕화면의 python_error.txt를 확인하세요.", vbCritical
    End If

End Sub


Sub BTN_CJ_OPEN()
    ' ③ CJ 사이트 오픈 (기존 탭 있으면 포커스만)

    Dim url As String
    Dim wsh As Object

    url = "https://loisparcelp.cjlogistics.com/index.do"

    Set wsh = CreateObject("WScript.Shell")

    ' Chrome 실행 (기존 탭 있으면 포커스, 없으면 새 탭)
    wsh.Run "chrome.exe --new-tab " & url, 1, False

    MsgBox "CJ 사이트로 이동했습니다." & vbCrLf & _
           "다운로드 완료 후 SHIPMENT_LOG가 자동 업데이트됩니다.", vbInformation

End Sub
