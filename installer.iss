#define AppName "Tafqeet Pro"
#define AppVersion "2.1.0"
#define AppPublisher "م.محمد شهيد رحيم الاعاجيبي"

[Setup]
AppId={{B859ED03-C4CA-4F3A-90EE-AB2D3E06D532}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher={#AppPublisher}
SetupIconFile=TafqeetProicon.ico
DefaultDirName={autopf}\Tafqeet Pro
DefaultGroupName={#AppName}
PrivilegesRequired=lowest
CloseApplications=no
OutputDir=dist\installer
OutputBaseFilename=TafqeetPro-Setup
Compression=lzma
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\TafqeetPro.exe

[Files]
Source: "dist\TafqeetPro.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "dist\TafqeetBridge.exe"; DestDir: "{app}"; DestName: "TafqeetBridge-v21.exe"; Flags: ignoreversion
Source: "TafqeetProicon.ico"; DestDir: "{app}"; Flags: ignoreversion
Source: "bin\TafqeetOffice.dll"; DestDir: "{app}\bin"; DestName: "TafqeetOffice-v21.dll"; Flags: ignoreversion
Source: "office_bridge.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "tafqeet_engine.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "linguistic_data.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "register_office_addins.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "currencies\*"; DestDir: "{app}\currencies"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "database\*"; DestDir: "{app}\database"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "modules\*"; DestDir: "{app}\modules"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "exporters\*"; DestDir: "{app}\exporters"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\Tafqeet Pro"; Filename: "{app}\TafqeetPro.exe"
Name: "{group}\إلغاء تثبيت Tafqeet Pro"; Filename: "{uninstallexe}"
Name: "{autodesktop}\Tafqeet Pro"; Filename: "{app}\TafqeetPro.exe"; Tasks: desktopicon

[Tasks]
Name: "desktopicon"; Description: "إنشاء اختصار على سطح المكتب"; GroupDescription: "اختصارات إضافية:"
Name: "registeraddins"; Description: "تفعيل إضافات Microsoft Word و Excel و PowerPoint تلقائياً"; GroupDescription: "تكامل Microsoft Office:"; Flags: checkedonce
Name: "autostart"; Description: "تشغيل Tafqeet Pro مع بدء Windows قرب الساعة"; GroupDescription: "التشغيل في الخلفية:"; Flags: checkedonce

[Registry]
Root: HKCU; Subkey: "Software\Microsoft\Windows\CurrentVersion\Run"; ValueType: string; ValueName: "TafqeetPro"; ValueData: """{app}\TafqeetPro.exe"" --background"; Tasks: autostart; Flags: uninsdeletevalue

[Run]
Filename: "{app}\TafqeetPro.exe"; Parameters: "--register-addins"; Tasks: registeraddins; Flags: runhidden waituntilterminated; StatusMsg: "جاري تسجيل وتفعيل إضافات Word و Excel..."
Filename: "{app}\TafqeetPro.exe"; Description: "تشغيل التطبيق الآن"; Flags: nowait postinstall skipifsilent

[UninstallRun]
Filename: "{app}\TafqeetPro.exe"; Parameters: "--unregister-addins"; Flags: runhidden; RunOnceId: "UnregisterOfficeAddins"

[Languages]
Name: "arabic"; MessagesFile: "compiler:Languages\Arabic.isl"
