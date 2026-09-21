' inventory.vbs
' Script para inventário de hardware e software
' Autor original: Ruben Menezes | rubenbruno@outlook.com
' Versão 4.0 - Refatorada e melhorada
'
' Uso: cscript inventory.vbs [caminho_saida\]
'      Se nenhum caminho for informado, salva no diretório atual.

Option Explicit

' ============================================================
'  DECLARAÇÕES E CONSTANTES
' ============================================================
On Error Resume Next

Const HKLM = &H80000002

' Classes WMI
Const WMI_NET   = "Win32_NetworkAdapterConfiguration"
Const WMI_OS    = "Win32_OperatingSystem"
Const WMI_PROC  = "Win32_Processor"
Const WMI_MEM   = "Win32_PhysicalMemory"
Const WMI_DISK  = "Win32_DiskDrive"
Const WMI_PART  = "Win32_LogicalDisk"
Const WMI_PRINT = "Win32_Printer"
Const WMI_DEV   = "Win32_PnPEntity"
Const WMI_BIOS  = "Win32_BIOS"
Const WMI_BOARD = "Win32_BaseBoard"
Const WMI_CS    = "Win32_ComputerSystem"
Const WMI_BAT   = "Win32_Battery"

' ClassGuid de dispositivos
Const CNIC   = "{4d36e972-e325-11ce-bfc1-08002be10318}"
Const CVGA   = "{4d36e968-e325-11ce-bfc1-08002be10318}"
Const CMMD   = "{4d36e96c-e325-11ce-bfc1-08002be10318}"
Const CIDE   = "{4d36e96a-e325-11ce-bfc1-08002be10318}"
Const CSCSI  = "{4d36e97b-e325-11ce-bfc1-08002be10318}"
Const CUSB   = "{36fc9e60-c465-11cf-8056-444553540000}"
Const CMON   = "{4d36e96e-e325-11ce-bfc1-08002be10318}"
Const CMOUSE = "{4d36e96f-e325-11ce-bfc1-08002be10318}"
Const CPORT  = "{4d36e978-e325-11ce-bfc1-08002be10318}"
Const CPROC  = "{50127dc3-0f36-415e-a6cc-4cb3be910b65}"
Const CKEY   = "{4d36e96b-e325-11ce-bfc1-08002be10318}"
Const CDISK  = "{4d36e967-e325-11ce-bfc1-08002be10318}"
Const CDVD   = "{4d36e965-e325-11ce-bfc1-08002be10318}"
Const CVOL   = "{71a27cdd-812a-11d0-bec7-08002be2092f}"

' ============================================================
'  VARIÁVEIS GLOBAIS
' ============================================================
Dim fso, oFile, WMI, WshNetwork, FilePath, DIRPATH
Dim objReg, strComputer

' ============================================================
'  INICIALIZAÇÃO
' ============================================================
Set WshNetwork = WScript.CreateObject("WScript.Network")
Set fso        = CreateObject("Scripting.FileSystemObject")
Set WMI        = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\cimv2")
strComputer    = "."
Set objReg     = GetObject("winmgmts:{impersonationLevel=impersonate}!\\" & strComputer & "\root\default:StdRegProv")

' --- Caminho de saída ---
If WScript.Arguments.Count > 0 Then
    DIRPATH = WScript.Arguments.Item(0)
    ' Garante barra no final
    If Right(DIRPATH, 1) <> "\" Then DIRPATH = DIRPATH & "\"
Else
    DIRPATH = ".\"
End If

FilePath = DIRPATH & LCase(WshNetwork.ComputerName) & ".html"

' --- Cria arquivo ---
Err.Clear
Set oFile = fso.OpenTextFile(FilePath, 2, True)
If Err.Number <> 0 Then
    WScript.Echo "Erro ao criar arquivo " & FilePath & ": " & Err.Description
    WScript.Quit 1
End If
Err.Clear

' ============================================================
'  FUNÇÕES AUXILIARES
' ============================================================

' Escapa caracteres especiais para HTML
Function HtmlEnc(s)
    If IsNull(s) Or IsEmpty(s) Then
        HtmlEnc = "N/A"
        Exit Function
    End If
    s = CStr(s)
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    If Trim(s) = "" Then s = "N/A"
    HtmlEnc = s
End Function

' Escreve uma linha no arquivo
Sub W(s)
    oFile.WriteLine s
End Sub

' Formata bytes para GB com 2 casas
Function ToGB(bytes)
    If IsNull(bytes) Or IsEmpty(bytes) Then
        ToGB = "N/A"
    Else
        ToGB = Round(bytes / (1024 ^ 3), 2)
    End If
End Function

' Formata bytes para MB
Function ToMB(bytes)
    If IsNull(bytes) Or IsEmpty(bytes) Then
        ToMB = "N/A"
    Else
        ToMB = Round(bytes / (1024 ^ 2), 0)
    End If
End Function

' ============================================================
'  SUB: LISTA DISPOSITIVOS POR CLASSGUID (elimina repetição)
' ============================================================
Sub ListDevices(label, classGuid, filterMicrosoft)
    Dim wql, col, dev, cnt
    wql = "SELECT Name, Manufacturer, Description FROM " & WMI_DEV & _
          " WHERE ClassGuid = '" & classGuid & "'"
    If filterMicrosoft Then
        wql = wql & " AND Manufacturer <> 'Microsoft'"
    End If

    Set col = WMI.ExecQuery(wql)
    cnt = col.Count

    If cnt = 0 Then Exit Sub

    W "<tr>"
    W "<th rowspan=""" & cnt + 1 & """>" & HtmlEnc(label) & "</th>"
    W "</tr>"

    For Each dev In col
        W "<tr>"
        W "<td>" & HtmlEnc(dev.Name) & "</td>"
        W "<td>" & HtmlEnc(dev.Manufacturer) & "</td>"
        W "<td>" & HtmlEnc(dev.Description) & "</td>"
        W "</tr>"
    Next
End Sub

' Sub para listar dispositivos com OR em ClassGuid
Sub ListDevicesMulti(label, classGuids)
    Dim wql, col, dev, cnt, i, arrGuids
    arrGuids = Split(classGuids, "|")
    wql = "SELECT Name, Manufacturer, Description FROM " & WMI_DEV & " WHERE "
    For i = 0 To UBound(arrGuids)
        If i > 0 Then wql = wql & " OR "
        wql = wql & "ClassGuid = '" & arrGuids(i) & "'"
    Next

    Set col = WMI.ExecQuery(wql)
    cnt = col.Count
    If cnt = 0 Then Exit Sub

    W "<tr>"
    W "<th rowspan=""" & cnt + 1 & """>" & HtmlEnc(label) & "</th>"
    W "</tr>"

    For Each dev In col
        W "<tr>"
        W "<td>" & HtmlEnc(dev.Name) & "</td>"
        W "<td>" & HtmlEnc(dev.Manufacturer) & "</td>"
        W "<td>" & HtmlEnc(dev.Description) & "</td>"
        W "</tr>"
    Next
End Sub

' ============================================================
'  CABEÇALHO HTML
' ============================================================
W "<!DOCTYPE html>"
W "<html lang=""pt-BR"">"
W "<head>"
W "<meta charset=""UTF-8"">"
W "<title>Inventário - " & HtmlEnc(WshNetwork.ComputerName) & "</title>"
W "<style>"
W "  body { font-family: 'Segoe UI', Tahoma, Arial, sans-serif; background: #DEEDFF; margin: 20px; color: #333; }"
W "  h1   { text-align: center; color: #2c3e50; }"
W "  h4   { text-align: center; color: #e74c3c; }"
W "  table { border-collapse: collapse; width: 900px; margin: 15px auto; background: #fff; box-shadow: 0 1px 4px rgba(0,0,0,.15); }"
W "  th, td { border: 1px solid #bdc3c7; padding: 6px 10px; text-align: left; }"
W "  th { background: #2c3e50; color: #fff; text-align: center; }"
W "  tr:nth-child(even) { background: #f4f7fa; }"
W "  .total { font-weight: bold; background: #d5e8d4 !important; text-align: center; }"
W "</style>"
W "</head>"
W "<body>"
W "<h1>Inventário da máquina " & HtmlEnc(WshNetwork.ComputerName) & "</h1>"
W "<h4>Gerado em " & Date & " às " & Time & "</h4>"

' ============================================================
'  1. INFORMAÇÕES GERAIS (OS + BIOS + Placa-mãe + Sistema)
' ============================================================
W "<table>"
W "<tr><th colspan=""2"">Informações Gerais</th></tr>"
W "<tr><th>Hostname</th><td>" & HtmlEnc(WshNetwork.ComputerName) & "</td></tr>"
W "<tr><th>Usuário</th><td>" & HtmlEnc(WshNetwork.UserName) & "</td></tr>"
W "<tr><th>Domínio</th><td>" & HtmlEnc(WshNetwork.UserDomain) & "</td></tr>"

Dim oItem, colItems

' --- OS ---
Set colItems = WMI.ExecQuery("SELECT Caption, Version, ServicePackMajorVersion, OSArchitecture, LastBootUpTime FROM " & WMI_OS)
For Each oItem In colItems
    W "<tr><th>Sistema Operacional</th><td>" & HtmlEnc(oItem.Caption) & " SP" & oItem.ServicePackMajorVersion & "</td></tr>"
    W "<tr><th>Versão</th><td>" & HtmlEnc(oItem.Version) & "</td></tr>"
    W "<tr><th>Arquitetura</th><td>" & HtmlEnc(oItem.OSArchitecture) & "</td></tr>"
    ' Uptime
    Dim bootTime, uptime
    bootTime = oItem.LastBootUpTime
    If Not IsNull(bootTime) Then
        Dim dtBoot
        dtBoot = CDate(Mid(bootTime, 7, 2) & "/" & Mid(bootTime, 5, 2) & "/" & Left(bootTime, 4) & " " & _
                       Mid(bootTime, 9, 2) & ":" & Mid(bootTime, 11, 2) & ":" & Mid(bootTime, 13, 2))
        uptime = DateDiff("h", dtBoot, Now)
        W "<tr><th>Uptime</th><td>" & uptime & " horas</td></tr>"
    End If
Next

' --- BIOS / Serial ---
Set colItems = WMI.ExecQuery("SELECT SerialNumber, SMBIOSBIOSVersion, Manufacturer FROM " & WMI_BIOS)
For Each oItem In colItems
    W "<tr><th>Serial / Service Tag</th><td>" & HtmlEnc(oItem.SerialNumber) & "</td></tr>"
    W "<tr><th>BIOS</th><td>" & HtmlEnc(oItem.Manufacturer) & " v" & HtmlEnc(oItem.SMBIOSBIOSVersion) & "</td></tr>"
Next

' --- Placa-mãe ---
Set colItems = WMI.ExecQuery("SELECT Manufacturer, Product FROM " & WMI_BOARD)
For Each oItem In colItems
    W "<tr><th>Placa-mãe</th><td>" & HtmlEnc(oItem.Manufacturer) & " " & HtmlEnc(oItem.Product) & "</td></tr>"
Next

' --- ComputerSystem (modelo, RAM total, tipo) ---
Set colItems = WMI.ExecQuery("SELECT Manufacturer, Model, SystemType, TotalPhysicalMemory FROM " & WMI_CS)
For Each oItem In colItems
    W "<tr><th>Fabricante / Modelo</th><td>" & HtmlEnc(oItem.Manufacturer) & " " & HtmlEnc(oItem.Model) & "</td></tr>"
    W "<tr><th>Tipo de Sistema</th><td>" & HtmlEnc(oItem.SystemType) & "</td></tr>"
    W "<tr><th>RAM Total (sistema)</th><td>" & ToMB(oItem.TotalPhysicalMemory) & " MB</td></tr>"
Next

W "</table>"

' ============================================================
'  2. REDE
' ============================================================
Set colItems = WMI.ExecQuery("SELECT IPAddress, IPSubnet, DefaultIPGateway, DNSServerSearchOrder, MACAddress, Description FROM " & WMI_NET & " WHERE IPEnabled = True")

W "<table>"
W "<tr><th colspan=""6"">Configurações de Rede</th></tr>"
W "<tr><th>Adaptador</th><th>IP</th><th>Máscara</th><th>Gateway</th><th>DNS</th><th>MAC</th></tr>"

Dim oNet, j, dnsStr
For Each oNet In colItems
    dnsStr = ""
    If IsArray(oNet.DNSServerSearchOrder) Then
        For j = 0 To UBound(oNet.DNSServerSearchOrder)
            dnsStr = dnsStr & oNet.DNSServerSearchOrder(j)
            If j < UBound(oNet.DNSServerSearchOrder) Then dnsStr = dnsStr & "<br>"
        Next
    Else
        dnsStr = "N/A"
    End If

    W "<tr>"
    W "<td>" & HtmlEnc(oNet.Description) & "</td>"
    If IsArray(oNet.IPAddress) Then
        W "<td>" & HtmlEnc(oNet.IPAddress(0)) & "</td>"
        W "<td>" & HtmlEnc(oNet.IPSubnet(0)) & "</td>"
    Else
        W "<td>N/A</td><td>N/A</td>"
    End If
    If IsArray(oNet.DefaultIPGateway) Then
        W "<td>" & HtmlEnc(oNet.DefaultIPGateway(0)) & "</td>"
    Else
        W "<td>N/A</td>"
    End If
    W "<td>" & dnsStr & "</td>"
    W "<td>" & HtmlEnc(oNet.MACAddress) & "</td>"
    W "</tr>"
Next
W "</table>"

' ============================================================
'  3. MEMÓRIA
' ============================================================
Set colItems = WMI.ExecQuery("SELECT DeviceLocator, Capacity, Speed, Manufacturer, PartNumber FROM " & WMI_MEM)

W "<table>"
W "<tr><th colspan=""5"">Memória RAM</th></tr>"
W "<tr><th>Slot</th><th>Fabricante</th><th>Part Number</th><th>Velocidade (MHz)</th><th>Capacidade (MB)</th></tr>"

Dim totalMemory, oMem
totalMemory = 0

For Each oMem In colItems
    W "<tr>"
    W "<td>" & HtmlEnc(oMem.DeviceLocator) & "</td>"
    W "<td>" & HtmlEnc(oMem.Manufacturer) & "</td>"
    W "<td>" & HtmlEnc(oMem.PartNumber) & "</td>"
    W "<td>" & HtmlEnc(oMem.Speed) & "</td>"
    W "<td>" & ToMB(oMem.Capacity) & "</td>"
    W "</tr>"
    If Not IsNull(oMem.Capacity) Then totalMemory = totalMemory + (oMem.Capacity / 1024 / 1024)
Next

W "<tr class=""total""><td colspan=""5"">Total: " & Round(totalMemory, 0) & " MB</td></tr>"
W "</table>"

' ============================================================
'  4. PROCESSADOR
' ============================================================
Set colItems = WMI.ExecQuery("SELECT Name, MaxClockSpeed, NumberOfCores, NumberOfLogicalProcessors, L2CacheSize, L3CacheSize FROM " & WMI_PROC)

W "<table>"
W "<tr><th colspan=""6"">Processador</th></tr>"
W "<tr><th>Nome</th><th>Clock (MHz)</th><th>Núcleos</th><th>Threads</th><th>Cache L2 (KB)</th><th>Cache L3 (KB)</th></tr>"

Dim oProc
For Each oProc In colItems
    W "<tr>"
    W "<td>" & HtmlEnc(oProc.Name) & "</td>"
    W "<td>" & HtmlEnc(oProc.MaxClockSpeed) & "</td>"
    W "<td>" & HtmlEnc(oProc.NumberOfCores) & "</td>"
    W "<td>" & HtmlEnc(oProc.NumberOfLogicalProcessors) & "</td>"
    W "<td>" & HtmlEnc(oProc.L2CacheSize) & "</td>"
    W "<td>" & HtmlEnc(oProc.L3CacheSize) & "</td>"
    W "</tr>"
Next
W "</table>"

' ============================================================
'  5. DISCOS E PARTIÇÕES
' ============================================================
W "<table>"
W "<tr><th colspan=""4"">Discos Físicos</th></tr>"
W "<tr><th>Modelo</th><th>Interface</th><th>Capacidade (GB)</th><th>Partições</th></tr>"

Dim oDisk
Set colItems = WMI.ExecQuery("SELECT Model, InterfaceType, Size, Partitions FROM " & WMI_DISK)
For Each oDisk In colItems
    W "<tr>"
    W "<td>" & HtmlEnc(oDisk.Model) & "</td>"
    W "<td>" & HtmlEnc(oDisk.InterfaceType) & "</td>"
    W "<td>" & ToGB(oDisk.Size) & "</td>"
    W "<td>" & HtmlEnc(oDisk.Partitions) & "</td>"
    W "</tr>"
Next

W "<tr><th colspan=""4"">Partições Lógicas</th></tr>"
W "<tr><th>Unidade</th><th>Tamanho (GB)</th><th>Livre (GB)</th><th>Sistema de Arquivos</th></tr>"

Dim oPart
Set colItems = WMI.ExecQuery("SELECT Name, Size, FreeSpace, FileSystem FROM " & WMI_PART & " WHERE DriveType = 3")
For Each oPart In colItems
    W "<tr>"
    W "<td>" & HtmlEnc(oPart.Name) & "</td>"
    W "<td>" & ToGB(oPart.Size) & "</td>"
    W "<td>" & ToGB(oPart.FreeSpace) & "</td>"
    W "<td>" & HtmlEnc(oPart.FileSystem) & "</td>"
    W "</tr>"
Next
W "</table>"

' ============================================================
'  6. IMPRESSORAS
' ============================================================
Set colItems = WMI.ExecQuery("SELECT Name, DriverName, PortName, Default FROM " & WMI_PRINT)
If colItems.Count > 0 Then
    W "<table>"
    W "<tr><th colspan=""4"">Impressoras</th></tr>"
    W "<tr><th>Nome</th><th>Driver</th><th>Porta</th><th>Padrão</th></tr>"
    Dim oPrn
    For Each oPrn In colItems
        W "<tr>"
        W "<td>" & HtmlEnc(oPrn.Name) & "</td>"
        W "<td>" & HtmlEnc(oPrn.DriverName) & "</td>"
        W "<td>" & HtmlEnc(oPrn.PortName) & "</td>"
        W "<td>"
        If oPrn.Default Then W "Sim" Else W "Não"
        W "</td>"
        W "</tr>"
    Next
    W "</table>"
End If

' ============================================================
'  7. BATERIA (notebooks)
' ============================================================
Set colItems = WMI.ExecQuery("SELECT Name, EstimatedChargeRemaining, Status FROM " & WMI_BAT)
If colItems.Count > 0 Then
    W "<table>"
    W "<tr><th colspan=""3"">Bateria</th></tr>"
    W "<tr><th>Nome</th><th>Carga (%)</th><th>Status</th></tr>"
    Dim oBat
    For Each oBat In colItems
        W "<tr>"
        W "<td>" & HtmlEnc(oBat.Name) & "</td>"
        W "<td>" & HtmlEnc(oBat.EstimatedChargeRemaining) & "</td>"
        W "<td>" & HtmlEnc(oBat.Status) & "</td>"
        W "</tr>"
    Next
    W "</table>"
End If

' ============================================================
'  8. DISPOSITIVOS (refatorado com Sub)
' ============================================================
W "<table>"
W "<tr><th colspan=""4"">Dispositivos (PnP)</th></tr>"
W "<tr><th>Tipo</th><th>Nome</th><th>Fabricante</th><th>Descrição</th></tr>"

ListDevices "Rede",              CNIC,   True
ListDevices "Vídeo",             CVGA,   True
ListDevices "Som / Multimídia",  CMMD,   True
ListDevices "Controladora IDE",  CIDE,   True
ListDevices "SCSI / RAID",       CSCSI,  True
ListDevices "Controladora USB",  CUSB,   True
ListDevices "Monitor",           CMON,   True
ListDevicesMulti "Mouse / Teclado", CMOUSE & "|" & CKEY
ListDevices "Portas COM / LPT",  CPORT,  True
ListDevices "Processador",       CPROC,  False
ListDevices "Disco",             CDISK,  True
ListDevices "DVD / CD-ROM",      CDVD,   True
ListDevices "Volumes",           CVOL,   False

W "</table>"

' ============================================================
'  9. PROGRAMAS INSTALADOS (32 + 64 bits)
' ============================================================
W "<table>"
W "<tr><th colspan=""4"">Programas Instalados</th></tr>"
W "<tr><th>Nome</th><th>Versão</th><th>Tamanho</th><th>Fabricante</th></tr>"

Dim regPaths, rp, strKey, arrSubKeys, k
Dim strNome, strVersao, intTamanho, strFabricante
Dim strDisplayVersion, intRet

' Percorre tanto a chave 64-bit quanto a 32-bit (WOW6432Node)
regPaths = Array( _
    "SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\", _
    "SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\" _
)

Dim dictPrograms
Set dictPrograms = CreateObject("Scripting.Dictionary")
dictPrograms.CompareMode = 1 ' TextCompare (case-insensitive)

For Each rp In regPaths
    Err.Clear
    objReg.EnumKey HKLM, rp, arrSubKeys
    If Err.Number <> 0 Or IsNull(arrSubKeys) Then
        Err.Clear
    Else
        For k = 0 To UBound(arrSubKeys)
            ' DisplayName
            intRet = objReg.GetStringValue(HKLM, rp & arrSubKeys(k), "DisplayName", strNome)
            If intRet = 0 And Trim(strNome & "") <> "" Then

                ' Evita duplicatas
                If Not dictPrograms.Exists(strNome) Then
                    dictPrograms.Add strNome, ""

                    ' DisplayVersion (mais confiável que VersionMajor/Minor)
                    objReg.GetStringValue HKLM, rp & arrSubKeys(k), "DisplayVersion", strVersao
                    If IsNull(strVersao) Or Trim(strVersao & "") = "" Then strVersao = "N/A"

                    ' EstimatedSize (KB)
                    objReg.GetDWORDValue HKLM, rp & arrSubKeys(k), "EstimatedSize", intTamanho
                    If IsNull(intTamanho) Or intTamanho = 0 Then
                        intTamanho = "N/A"
                    Else
                        intTamanho = Round(intTamanho / 1024, 2) & " MB"
                    End If

                    ' Publisher
                    objReg.GetStringValue HKLM, rp & arrSubKeys(k), "Publisher", strFabricante
                    If IsNull(strFabricante) Or Trim(strFabricante & "") = "" Then strFabricante = "N/A"

                    W "<tr>"
                    W "<td>" & HtmlEnc(strNome) & "</td>"
                    W "<td>" & HtmlEnc(strVersao) & "</td>"
                    W "<td>" & HtmlEnc(intTamanho) & "</td>"
                    W "<td>" & HtmlEnc(strFabricante) & "</td>"
                    W "</tr>"
                End If
            End If
        Next
    End If
Next

W "</table>"

' ============================================================
'  RODAPÉ
' ============================================================
W "</body>"
W "</html>"

' ============================================================
'  LIMPEZA
' ============================================================
oFile.Close
Set oFile      = Nothing
Set fso        = Nothing
Set WMI        = Nothing
Set WshNetwork = Nothing
Set objReg     = Nothing
Set dictPrograms = Nothing

WScript.Echo "Inventário salvo em: " & FilePath
WScript.Quit 0
