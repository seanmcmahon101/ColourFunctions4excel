; Inno Setup Script for Excel Colour Functions Add-In
[Setup]
AppName=Excel Colour Functions
AppVersion=1.0.0
AppPublisher=Internal
DefaultDirName={userappdata}\ExcelColorFunctions
DefaultGroupName=Excel Colour Functions
OutputDir=output
OutputBaseFilename=ExcelColorFunctions_Setup
Compression=lzma
SolidCompression=yes
PrivilegesRequired=lowest
DisableProgramGroupPage=yes
UninstallDisplayIcon={app}\ExcelColorFunctions.xll

[Files]
Source: "ExcelColorFunctions.xll"; DestDir: "{app}"; Flags: ignoreversion
Source: "ExcelColorFunctions64.xll"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelColorFunctions"; ValueType: string; ValueName: "Description"; ValueData: "Colour-based Excel UDFs"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelColorFunctions"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: "3"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelColorFunctions"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Excel Colour Functions"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Excel\Addins\ExcelColorFunctions"; ValueType: string; ValueName: "Manifest"; ValueData: "{app}\ExcelColorFunctions.xll"; Flags: uninsdeletekey

[Code]
function IsExcelRunning(): Boolean;
var
  WMI: Variant;
  Processes: Variant;
begin
  Result := False;
  try
    WMI := CreateOleObject('WbemScripting.SWbemLocator');
    WMI := WMI.ConnectServer('.', 'root\cimv2');
    Processes := WMI.ExecQuery('SELECT * FROM Win32_Process WHERE Name = ''EXCEL.EXE''');
    Result := Processes.Count > 0;
  except
    Result := False;
  end;
end;

function InitializeSetup(): Boolean;
begin
  Result := True;
  if IsExcelRunning() then
  begin
    if MsgBox('Microsoft Excel is currently running.' + #13#10 +
              'It is recommended to close Excel before installing.' + #13#10#13#10 +
              'Do you want to continue anyway?',
              mbConfirmation, MB_YESNO) = IDNO then
    begin
      Result := False;
    end;
  end;
end;

function InitializeUninstall(): Boolean;
begin
  Result := True;
  if IsExcelRunning() then
  begin
    if MsgBox('Microsoft Excel is currently running.' + #13#10 +
              'Please close Excel before uninstalling.' + #13#10#13#10 +
              'Do you want to continue anyway?',
              mbConfirmation, MB_YESNO) = IDNO then
    begin
      Result := False;
    end;
  end;
end;
