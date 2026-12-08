Attribute VB_Name = "Dictation"
Option Explicit

' ���� � ���������: ����� ������������\Dictation\Dictate.exe
Private Function ExePath() As String
    ExePath = Environ("LOCALAPPDATA") & "\Dictation\Dictate.exe"
End Function

' ������ ��������� � �������� ������������ ��������
Private Sub RunDictation()
    If Dir(ExePath()) = "" Then
        MsgBox "��������� �� �������:" & vbCrLf & ExePath(), vbExclamation, "��������"
        Exit Sub
    End If
    Shell """" & ExePath() & """ --toggle", vbHide
End Sub

' ��� ������ �� �������, ��������� � customUI (onAction="Dictation_Click")
Public Sub Dictation_Click(control As IRibbonControl)
    RunDictation
End Sub

' ��� ������ ������ �������� ������� � ��������� ������
Public Sub Dictation()
    RunDictation
End Sub
