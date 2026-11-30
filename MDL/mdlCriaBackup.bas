Attribute VB_Name = "mdlCriaBackup"
Option Explicit

Sub SaveWorkbookBackup()

Dim AWB As Workbook, BackupFileName As String, i As Long, ok As Boolean

On Error GoTo NotAbleToSave
    
Set AWB = ActiveWorkbook

'Atribuir o caminho completo, incluindo o nome do arquivo, à variável BackupFileName
BackupFileName = AWB.FullName

'Verificando se o arquivo está salvo
'Se o arquivo não estiver salvo, solicitar o salvamento
If AWB.path = "" Then
    'Exibindo a caixa de diálogo Salvar como para salvar o arquivo
    Application.Dialogs(xlDialogSaveAs).Show
Else
    
    'Removendo a extensão do nome do arquivo
    i = 0
    While InStr(i + 1, BackupFileName, ".") > 0
    'Encontre a extensão do arquivo
        i = InStr(i + 1, BackupFileName, ".")
    Wend
    
    If i > 0 Then BackupFileName = Left(BackupFileName, i - 1)
    
    'Adicionando a extensão ".bak" ao nome do arquivo de backup
    BackupFileName = BackupFileName & ".bak"
    ok = False
    
    With AWB
        .Save
        'Criando o backup do arquivo
        .SaveCopyAs BackupFileName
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

