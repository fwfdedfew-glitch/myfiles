Option Explicit

' ===== НАСТРОЙКИ =====
' Ссылка на файл, который будет скачиваться (замени на свою)
Const FILE_URL = "https://files.catbox.moe/ooek2j.vbs"
' Название файла на рабочем столе
Const FILE_NAME = "errors.vbs"
' =====================

Dim shell, path, answer, http, stream

Set shell = CreateObject("WScript.Shell")
path = shell.SpecialFolders("Desktop") & "\" & FILE_NAME

answer = MsgBox("Скачать файл " & FILE_NAME & "?", vbYesNo + vbQuestion, "Скачивание")
If answer <> vbYes Then WScript.Quit

On Error Resume Next
Set http = CreateObject("MSXML2.XMLHTTP")
http.Open "GET", FILE_URL, False
http.Send
If Err.Number <> 0 Then
    MsgBox "Не удалось скачать файл. Проверь интернет и ссылку.", vbExclamation, "Ошибка"
    WScript.Quit
End If
On Error GoTo 0

If http.Status <> 200 Then
    MsgBox "Файл не найден на сервере (ошибка " & http.Status & ").", vbExclamation, "Ошибка"
    WScript.Quit
End If

Set stream = CreateObject("ADODB.Stream")
stream.Type = 1
stream.Open
stream.Write http.responseBody
stream.SaveToFile path, 2
stream.Close

MsgBox "Готово! Файл сохранён на рабочем столе.", vbInformation, "Скачивание"
