### ABAIXO O SCRIP PARA MAPEAMENTO DE IMPRESSORA EM SERVIDOR DE IMPRESSÃO PASTAS DE REDE E ATALHOS DE SISTEMAS.



On error Resume Next
Err.clear 0

'============================================================================

' instancia as classes que serão utilizadas no script
set WshShell = WScript.CreateObject("WScript.Shell")
set WshNetwork = createobject("WScript.Network")
set FSODrive = CreateObject("Scripting.FileSystemObject")

'============================================================================

' define o caminho onde serão criados os atalhos
strDesktop = WshShell.SpecialFolders("Desktop")

'============================================================================

' cria o atalho para pasta de scan
set oShellLink = WshShell.CreateShortcut(strDesktop & "\CNS_SCAN.lnk")
oShellLink.TargetPath = "\\server-print\CNS_SCAN"
oShellLink.WindowStyle = 3
oShellLink.IconLocation = "C:\Windows\System32\iexpress.exe"
oShellLink.Description = "CNS_SCAN"
oShellLink.Save

'============================================================================

'Remove Mapeamentos de Unidades de Disco

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "A:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "B:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "F:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "G:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "H:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "I:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "J:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "K:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "M:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "N:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "O:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "P:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "R:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "T:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "U:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "V:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "X:", True, True

Set WshNetwork = Wscript.CreateObject("Wscript.Network")
WshNetwork.RemoveNetworkDrive "W:", True, True

'============================================================================

' se o drive de rede existe configurado
if FSODrive.DriveExists("Y:") then
   ' remove
   WshNetwork.RemoveNetworkDrive "Y:", "True", "True"
end if

' se o drive de rede não existe
if not FSODrive.DriveExists("Y:") then
   ' cria o drive de rede
   WshNetwork.MapNetworkDrive "Y:", "\\Server-arquivo\Publica", True
end if

'============================================================================

' se o drive de rede existe configurado
if FSODrive.DriveExists("Q:") then
   ' remove
   WshNetwork.RemoveNetworkDrive "Q:", "True", "True"
end if

' se o drive de rede não existe
if not FSODrive.DriveExists("Q:") then
   ' cria o drive de rede
   WshNetwork.MapNetworkDrive "Q:", "\\Server-arquivo\Publica\Qualidade", True
end if
'============================================================================

' se o drive de rede existe configurado
if FSODrive.DriveExists("S:") then
   ' remove
   WshNetwork.RemoveNetworkDrive "S:", "True", "True"
end if

' se o drive de rede não existe
if not FSODrive.DriveExists("S:") then
   ' cria o drive de rede
   WshNetwork.MapNetworkDrive "S:", "\\Server-sql\SYSOPER", True
end if

'============================================================================

' cria o mapeamento para a impressora de rede
WshNetwork.AddWindowsPrinterConnection "\\Server-print\DP_Publico 01"
WshNetwork.SetDefaultPrinter "\\Server-print\DP_Publico 01"
CreateObject("WScript.Shell").Popup "Impressora DP_Publico 01 Instalada", 1, "Impressora"

WshNetwork.AddWindowsPrinterConnection "\\Server-print\DP_Publico 02"
CreateObject("WScript.Shell").Popup "Impressora DP_Publico 02 Instalada", 1, "Impressora"

WshNetwork.AddWindowsPrinterConnection "\\Server-print\DP_Publico 03"
CreateObject("WScript.Shell").Popup "Impressora DP_Publico 03 Instalada", 1, "Impressora"

'============================================================================
'Criação Atalho Banco do Brasil - Pagamentos de Fornecedores, Salários e Outros

'Set WshShell = WScript.CreateObject("WScript.Shell")
'	strDesktop = WshShell.SpecialFolders("Desktop")
'Set oShellLink = WshShell.CreateShortcut(strDesktop & "\Pagamentos de Fornecedores, Salários e Outros.lnk")
'	oShellLink.TargetPath = "C:\BancoBrasil\jre\bin\jrew.exe"
'	oShellLink.Arguments = "-mx128m -classpath  .;c:\windows;c:\windows\system;infra.jar;pagamento.jar;jimi.jar;externas.jar;..\..\jre\lib\rt.jar br.com.bb.plugins.controle.pagamentos.ControlePagamentos"
'	oShellLink.Description = "Pagamentos de Fornecedores, Salários e Outros"
'	oShellLink.IconLocation = "C:\BancoBrasil\BBIcone.ico"
'	oShellLink.WindowStyle = "1"
'	oShellLink.WorkingDirectory = "C:\BancoBrasil\aplicativos\classes"
'	oShellLink.Save
'Set oShellLink = Nothing

'Fim da Criação do Atalho
'============================================================================



