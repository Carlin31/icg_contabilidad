; Instalador de Contabilidad ICG (Inno Setup 6 o 7). No se compila a mano: usa instalador\construir.bat
; Instala solo para el usuario actual (no pide contraseña de administrador) en
; %LOCALAPPDATA%\Programs\Contabilidad ICG. Los datos quedan en Documentos\Contabilidad ICG
; y NO se borran al desinstalar ni al actualizar.

#define Nombre "Contabilidad ICG"
#define Version "1.1.0"
#define Exe "Contabilidad ICG.exe"

[Setup]
; AppId fijo: así una versión nueva se instala encima de la anterior
AppId={{6B2E4C1A-9F3D-4E8B-A1C7-3D5F0E2B8C41}
AppName={#Nombre}
AppVersion={#Version}
AppVerName={#Nombre} {#Version}
AppPublisher=Integradora Comercial del Golfo
DefaultDirName={autopf}\{#Nombre}
DefaultGroupName={#Nombre}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=..\build
OutputBaseFilename=Instalar Contabilidad ICG {#Version}
SetupIconFile=icono.ico
UninstallDisplayIcon={app}\{#Exe}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
CloseApplications=yes

[Languages]
Name: "es"; MessagesFile: "compiler:Languages\Spanish.isl"

[Tasks]
Name: "escritorio"; Description: "Crear un acceso directo en el escritorio"; GroupDescription: "Accesos directos:"

[Files]
Source: "..\build\dist\{#Nombre}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[InstallDelete]
; al actualizar, quita los archivos de la versión anterior (los datos están en Documentos, no aquí)
Type: filesandordirs; Name: "{app}\_internal"

[Icons]
Name: "{group}\{#Nombre}"; Filename: "{app}\{#Exe}"
Name: "{group}\Carpeta de datos de {#Nombre}"; Filename: "{userdocs}\{#Nombre}"
Name: "{group}\Diagnóstico para soporte"; Filename: "{app}\{#Exe}"; Parameters: "--diagnostico"
Name: "{autodesktop}\{#Nombre}"; Filename: "{app}\{#Exe}"; Tasks: escritorio

[Run]
Filename: "{app}\{#Exe}"; Description: "Abrir {#Nombre}"; Flags: nowait postinstall skipifsilent
