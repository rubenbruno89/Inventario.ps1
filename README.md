# Inventário de Hardware e Software (Windows)

Script em PowerShell que coleta informações de hardware e software da máquina local e gera um relatório HTML moderno, com opção de exportar também em JSON.

É a versão modernizada do `inventory.vbs` original de **Ruben Menezes**, reescrita em PowerShell com CIM, saída em UTF-8 e um relatório responsivo.

## Recursos

- Relatório HTML responsivo, com tema claro/escuro automático e estilo próprio para impressão ou PDF
- Menu fixo no topo, tabelas com cabeçalho fixo e filtro de busca em Dispositivos e Programas
- Barras de uso de disco (verde, amarelo e vermelho conforme a ocupação)
- Exportação opcional em JSON
- Saída em UTF-8, sem problemas de acentuação
- Se uma consulta falhar, o script avisa e continua com o restante do inventário

## O que é coletado

| Seção | Informações |
|---|---|
| Informações gerais | Hostname, usuário, domínio, sistema operacional, versão/build, arquitetura, uptime, fabricante/modelo, placa-mãe, serial/service tag, BIOS, memória instalada |
| Rede | Adaptador, IP, máscara, gateway, DNS, MAC, DHCP |
| Memória RAM | Slot, fabricante, part number, velocidade, capacidade |
| Processador | Nome, clock, núcleos, threads, cache L2/L3 |
| Vídeo | Nome, driver, VRAM, resolução |
| Discos físicos | Modelo, interface, capacidade, partições, serial |
| Volumes lógicos | Unidade, rótulo, tamanho, espaço livre, uso (%), sistema de arquivos |
| Impressoras | Nome, driver, porta, padrão |
| Bateria | Nome, carga, status (notebooks) |
| Dispositivos (PnP) | Rede, vídeo, som, USB, monitor, mouse/teclado, portas, discos, DVD/CD, entre outros |
| Programas instalados | Nome, versão, tamanho e fabricante (64 bits, 32 bits e usuário atual) |

## Requisitos

- Windows com PowerShell 5.1 ou superior (já vem no Windows 10/11)
- Não precisa de módulos extras
- Permissão de administrador não é obrigatória

## Uso

```powershell
# Gera <nome-da-maquina>.html na pasta atual
.\inventory.ps1

# Define a pasta de saída e gera também o JSON
.\inventory.ps1 -OutputPath C:\Inventario -Json

# Abre o relatório no navegador ao terminar
.\inventory.ps1 C:\Temp -Open

# Salva em uma pasta de rede
.\inventory.ps1 -OutputPath \\servidor\inventario -Json
```

### Parâmetros

| Parâmetro | Descrição | Padrão |
|---|---|---|
| `-OutputPath` | Pasta de saída (criada se não existir). Também aceita como primeiro argumento. | Diretório atual |
| `-Json` | Gera também `<nome-da-maquina>.json` | Desativado |
| `-Open` | Abre o relatório no navegador ao terminar | Desativado |

### Arquivos gerados

- `<nome-da-maquina>.html`: relatório completo
- `<nome-da-maquina>.json`: dados brutos (somente com `-Json`)

## Solução de problemas

**"A execução de scripts foi desabilitada neste sistema"**

Libere a execução apenas para a sessão atual:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\inventory.ps1
```

Ou execute direto, sem alterar a política:

```powershell
powershell -ExecutionPolicy Bypass -File .\inventory.ps1
```

**Acentos aparecem errados no console ou no editor**

Salve o `inventory.ps1` como **UTF-8 com BOM**. O Windows PowerShell 5.1 precisa do BOM para ler corretamente os acentos do script.

## Migração do `inventory.vbs`

| Antes (VBScript) | Agora (PowerShell) |
|---|---|
| `cscript inventory.vbs [pasta\]` | `.\inventory.ps1 [-OutputPath pasta]` |
| WMI (`winmgmts`) | CIM (`Get-CimInstance`) |
| Arquivo gravado em ANSI | Arquivo gravado em UTF-8 |
| `On Error Resume Next` (erros ocultos) | Falhas por consulta com aviso no console |
| Uptime dependente do formato de data do sistema | Uptime calculado direto de `DateTime` |

O VBScript está em processo de descontinuação pela Microsoft, e por isso a migração para PowerShell.

## Créditos

- Script original (`inventory.vbs`): Ruben Menezes

## Licença

Defina a licença do projeto (por exemplo, MIT) e adicione o arquivo `LICENSE` ao repositório.
