Attribute VB_Name = "Dictation"
Option Explicit

' Путь к программе: папка пользователя\Dictation\stt-for-ms-word.exe
Private Function ExePath() As String
    ExePath = Environ("LOCALAPPDATA") & "\Dictation\Dictation.exe"
End Function

' Запуск программы с командой переключения диктовки
Private Sub RunDictation()
    If Dir(ExePath()) = "" Then
        MsgBox "Программа не найдена:" & vbCrLf & ExePath(), vbExclamation, "Диктовка"
        Exit Sub
    End If
    Shell """" & ExePath() & """ --toggle", vbHide
End Sub

' Для кнопки на вкладке, описанной в customUI (onAction="Dictation_Click")
Public Sub Dictation_Click(control As IRibbonControl)
    RunDictation
End Sub

' Для кнопки панели быстрого доступа и сочетания клавиш
Public Sub Dictation()
    RunDictation
End Sub
