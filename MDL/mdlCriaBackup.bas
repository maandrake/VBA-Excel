Attribute VB_Name = "mdlCriaBackup"
Option Explicit

Sub SaveWorkbookBackup()
    Dim workbook As Workbook
    Dim extensionStart As Long
    Dim backupFileName As String

    On Error GoTo BackupFailed
    Set workbook = ActiveWorkbook

    If workbook Is Nothing Then Exit Sub
    If Len(workbook.Path) = 0 Then
        If Not Application.Dialogs(xlDialogSaveAs).Show Then Exit Sub
        If Len(workbook.Path) = 0 Then GoTo BackupFailed
    Else
        workbook.Save
    End If

    backupFileName = workbook.Name
    extensionStart = InStrRev(backupFileName, ".")
    If extensionStart > 0 Then backupFileName = Left$(backupFileName, extensionStart - 1)
    workbook.SaveCopyAs Left$(workbook.FullName, Len(workbook.FullName) - Len(workbook.Name)) & backupFileName & ".bak"
    Exit Sub

BackupFailed:
    MsgBox "Cópia de backup não salva!", vbExclamation, ThisWorkbook.Name
End Sub

Sub SaveWorkbookBackupToFloppy()

Dim AWB As Workbook, BackupFileName As String, i As Long, ok As Boolean
Dim DriveName As String

On Error GoTo NotAbleToSave
    
'Especifique o caminho da unidade para fazer o backup
DriveName = "D:\"

'Inicializando as variáveis
Set AWB = ActiveWorkbook
BackupFileName = AWB.Name
ok = False

'Verificando se o arquivo está salvo
'Se o arquivo não estiver salvo, solicitar o salvamento
If AWB.path = "" Then
    'Exibindo a caixa de diálogo Salvar como para salvar o arquivo
    Application.Dialogs(xlDialogSaveAs).Show
Else
    ' Nunca apaga o backup anterior antes de tentar gravar a nova cópia.
    If StrComp(AWB.FullName, DriveName & BackupFileName, vbTextCompare) = 0 Then
        Err.Raise vbObjectError + 525, , "O destino do backup é o próprio arquivo aberto."
    End If
    With AWB
        .Save
        'Criando o arquivo de backup
        .SaveCopyAs DriveName & BackupFileName
        ok = True
    End With
End If

NotAbleToSave:
'Código para tratamento de erros
    Set AWB = Nothing
    
    If Not ok Then
        MsgBox "Cópia de backup não salva!", vbExclamation, ThisWorkbook.Name
    End If
End Sub

