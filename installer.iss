[Setup]
AppName=Microsoft Office 2021 Professional Plus LTSC
SetupIconFile=logo-presellia.ico
AppVersion=1.0
AppPublisher=iQanto LLC
CreateAppDir=no
OutputDir=C:\Users\THINKPAD L15\Antigravity\Desktop Apps\Office 2021 LTSC Installer\Output
OutputBaseFilename=Microsoft_Office_2021_Professional_Plus_LTSC_FR_Offline_x64
Compression=lzma2/max
SolidCompression=yes
Uninstallable=no
PrivilegesRequired=admin
ShowLanguageDialog=yes
DisableWelcomePage=yes
DisableReadyPage=no
DisableFinishedPage=no
AlwaysShowGroupOnReadyPage=no
AlwaysShowDirOnReadyPage=no

[Languages]
Name: "french"; MessagesFile: "compiler:Languages\French.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"
Name: "spanish"; MessagesFile: "compiler:Languages\Spanish.isl"
Name: "portuguese"; MessagesFile: "compiler:Languages\Portuguese.isl"
Name: "german"; MessagesFile: "compiler:Languages\German.isl"

[Components]
Name: "word"; Description: "Microsoft Word 2021"; Types: full custom; Flags: fixed
Name: "excel"; Description: "Microsoft Excel 2021"; Types: full custom; Flags: fixed
Name: "powerpoint"; Description: "Microsoft PowerPoint 2021"; Types: full custom; Flags: fixed
Name: "outlook"; Description: "Microsoft Outlook 2021"; Types: full custom; Flags: fixed
Name: "access"; Description: "Microsoft Access 2021"; Types: full custom
Name: "publisher"; Description: "Microsoft Publisher 2021"; Types: full custom
Name: "onenote"; Description: "Microsoft OneNote 2021"; Types: full custom

[Files]
Source: "setup.exe"; DestDir: "{tmp}"; Flags: deleteafterinstall
Source: "Office\*"; DestDir: "{tmp}\Office"; Flags: recursesubdirs deleteafterinstall; Check: IsFrenchSelected

[Run]
Filename: "{tmp}\setup.exe"; Parameters: "/configure {tmp}\configuration.xml"; Flags: runminimized waituntilterminated; StatusMsg: "Installation de Microsoft Office 2021 LTSC en cours..."
Filename: "https://presellia.com"; Description: "Visiter presellia.com pour vos autres besoins de licences et logiciels"; Flags: postinstall shellexec

[Code]
// Helper function to check if French is selected
function IsFrenchSelected: Boolean;
begin
  Result := (ActiveLanguage = 'french');
end;

// Win32 API to check internet connectivity
function InternetGetConnectedState(var lpdwFlags: DWORD; dwReserved: DWORD): BOOL;
external 'InternetGetConnectedState@wininet.dll stdcall';

function IsInternetConnected: Boolean;
var
  Flags: DWORD;
begin
  Result := InternetGetConnectedState(Flags, 0);
end;

// Helper to check disk space in bytes
function CheckDiskSpace: Boolean;
var
  FreeSpace, TotalSpace: Int64;
  TempPath: String;
  RequiredSpace: Int64;
begin
  TempPath := ExpandConstant('{tmp}');
  if GetSpaceOnDisk64(TempPath, FreeSpace, TotalSpace) then
  begin
    // French installation requires extracting 2.5GB (so we need at least 3.5GB)
    // Non-French installation does not extract local files (but Microsoft ODT downloads, so we need ~1.5GB)
    if IsFrenchSelected then
      RequiredSpace := 3500000000 // ~3.5 GB
    else
      RequiredSpace := 1500000000; // ~1.5 GB

    if FreeSpace < RequiredSpace then
    begin
      SuppressibleMsgBox(
        'Espace disque insuffisant. Vous devez disposer d''au moins ' + 
        IntToStr(RequiredSpace div 1000000000) + ' Go d''espace libre sur le lecteur de fichiers temporaires (' + ExtractFileDrive(TempPath) + ') pour continuer.', 
        mbCriticalError, MB_OK, MB_OK
      );
      Result := False;
    end else
    begin
      Result := True;
    end;
  end else
  begin
    Result := True; // Fallback if API fails
  end;
end;

// Map Inno Setup language name to Microsoft XML LangID
function GetMicrosoftLangID: String;
begin
  if ActiveLanguage = 'french' then
    Result := 'fr-fr'
  else if ActiveLanguage = 'spanish' then
    Result := 'es-es'
  else if ActiveLanguage = 'portuguese' then
    Result := 'pt-pt'
  else if ActiveLanguage = 'german' then
    Result := 'de-de'
  else
    Result := 'en-us';
end;

// Generate configuration.xml dynamically based on selections
function GenerateXML: Boolean;
var
  XMLContent: String;
  SourcePath: String;
  LangID: String;
begin
  LangID := GetMicrosoftLangID;
  
  XMLContent := '<Configuration>' + #13#10;
  XMLContent := XMLContent + '  <Add ';
  
  // French uses the local files extracted to {tmp}
  if IsFrenchSelected then
  begin
    SourcePath := ExpandConstant('{tmp}');
    XMLContent := XMLContent + 'SourcePath="' + SourcePath + '" ';
  end;
  
  XMLContent := XMLContent + 'OfficeClientEdition="64" Channel="PerpetualVL2021">' + #13#10;
  XMLContent := XMLContent + '    <Product ID="ProPlus2021Volume">' + #13#10;
  XMLContent := XMLContent + '      <Language ID="' + LangID + '" />' + #13#10;
  
  // Exclude apps if components are not checked
  if not WizardIsComponentSelected('access') then
    XMLContent := XMLContent + '      <ExcludeApp ID="Access" />' + #13#10;
  if not WizardIsComponentSelected('publisher') then
    XMLContent := XMLContent + '      <ExcludeApp ID="Publisher" />' + #13#10;
  if not WizardIsComponentSelected('onenote') then
    XMLContent := XMLContent + '      <ExcludeApp ID="OneNote" />' + #13#10;
     
  XMLContent := XMLContent + '    </Product>' + #13#10;
  XMLContent := XMLContent + '  </Add>' + #13#10;
  XMLContent := XMLContent + '  <RemoveMSI />' + #13#10;
  XMLContent := XMLContent + '  <Display Level="Full" AcceptEULA="TRUE" />' + #13#10;
  XMLContent := XMLContent + '  <Property Name="AUTOACTIVATE" Value="0" />' + #13#10;
  XMLContent := XMLContent + '</Configuration>' + #13#10;
  
  Result := SaveStringToFile(ExpandConstant('{tmp}\configuration.xml'), XMLContent, False);
end;

// Inno Setup lifecycle event: prepare to install
function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  Result := '';
  
  // Check internet for online installs
  if (not IsFrenchSelected) and (not IsInternetConnected) then
  begin
    Result := 'Connexion Internet requise. La langue sélectionnée nécessite de télécharger les fichiers d''installation. Veuillez vous connecter et réessayer.';
    Exit;
  end;
  
  // Check disk space
  if not CheckDiskSpace then
  begin
    Result := 'Espace disque insuffisant.';
    Exit;
  end;
  
  // Generate XML
  if not GenerateXML then
  begin
    Result := 'Erreur lors de la génération du fichier de configuration.';
    Exit;
  end;
end;

// Function to detect installed Office ClickToRun products
function DetectOfficeStatus(var InstalledProducts: String): Integer;
var
  ProdIds: String;
  Found: Boolean;
begin
  Result := 0; // Not found
  InstalledProducts := '';
  
  // Check HKLM64 first (native 64-bit registry)
  Found := RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'ProductReleaseIds', ProdIds);
  
  // If not found, check HKLM (32-bit registry view)
  if not Found then
    Found := RegQueryStringValue(HKLM, 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'ProductReleaseIds', ProdIds);
    
  if Found and (ProdIds <> '') then
  begin
    InstalledProducts := ProdIds;
    // Check if it contains "ProPlus2021Volume"
    if Pos('ProPlus2021Volume', ProdIds) > 0 then
      Result := 1 // Same version (Office 2021 LTSC Volume)
    else if (Pos('ProPlus', ProdIds) > 0) or (Pos('Standard', ProdIds) > 0) or (Pos('O365', ProdIds) > 0) or (Pos('HomePrem', ProdIds) > 0) or (Pos('HomeBusiness', ProdIds) > 0) or (Pos('HomeStudent', ProdIds) > 0) then
      Result := 2 // Different Office suite version
    else
      Result := 0; // Standalone (Visio, Project, etc.) - Ignore conflict!
  end;
end;

// Inno Setup lifecycle event: initialize setup and warn on existing versions
function InitializeSetup: Boolean;
var
  OfficeStatus: Integer;
  ProdIds: String;
  Msg: String;
begin
  Result := True;
  OfficeStatus := DetectOfficeStatus(ProdIds);
  
  if OfficeStatus = 1 then
  begin
    Msg := 'Microsoft Office 2021 Professional Plus LTSC est déjà détecté comme installé sur cet ordinateur.' + #13#10 + #13#10 +
           'Pour éviter de réinstaller inutilement le même logiciel, il est vivement conseillé d''annuler.' + #13#10 + #13#10 +
           'Voulez-vous tout de même continuer l''installation ?';
    if MsgBox(Msg, mbConfirmation, MB_YESNO) = IDNO then
    begin
      Result := False; // Aborts the installation
      Exit;
    end;
  end
  else if OfficeStatus = 2 then
  begin
    Msg := 'Une autre version de Microsoft Office a été détectée sur votre ordinateur (Produits détectés : ' + ProdIds + ').' + #13#10 + #13#10 +
           'Pour éviter des conflits, des blocages de l''installation ou des erreurs d''activation, il est fortement recommandé de la désinstaller au préalable.' + #13#10 + #13#10 +
           'Voulez-vous poursuivre l''installation malgré tout ? (Non recommandé)';
    if MsgBox(Msg, mbConfirmation, MB_YESNO) = IDNO then
    begin
      Result := False; // Aborts the installation
      Exit;
    end;
  end;
end;

// Inno Setup lifecycle event: initialize wizard and replace disk space label
procedure InitializeWizard;
var
  CustomSpaceLabel: TNewStaticText;
begin
  // Hide the native disk space label
  WizardForm.DiskSpaceLabel.Visible := False;
  
  // Create our own custom label showing real space required
  CustomSpaceLabel := TNewStaticText.Create(WizardForm);
  CustomSpaceLabel.Parent := WizardForm.SelectComponentsPage;
  CustomSpaceLabel.Left := WizardForm.DiskSpaceLabel.Left;
  CustomSpaceLabel.Top := WizardForm.DiskSpaceLabel.Top;
  CustomSpaceLabel.Width := WizardForm.DiskSpaceLabel.Width;
  CustomSpaceLabel.Height := WizardForm.DiskSpaceLabel.Height;
  CustomSpaceLabel.Font := WizardForm.DiskSpaceLabel.Font;
  CustomSpaceLabel.Caption := 'L''installation de Microsoft Office 2021 nécessite environ 4 Go d''espace disque libre.';
end;

// Inno Setup lifecycle event: deinitialize setup (called on exit)
procedure DeinitializeSetup;
var
  ErrorCode: Integer;
begin
  // If a reboot was queried (YesRadio is visible) and the user selected "No, reboot later"
  if WizardForm.YesRadio.Visible and WizardForm.NoRadio.Checked then
  begin
    // Open the browser with our URL
    ShellExec('open', 'https://presellia.com', '', '', SW_SHOWNORMAL, ewNoWait, ErrorCode);
  end;
end;
