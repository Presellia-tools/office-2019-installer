[Setup]
AppName=Microsoft Office 2019 Professionnel Plus (Édition Entreprise - 32 bits)
SetupIconFile=logo-presellia.ico
AppVersion=1.0
AppPublisher=iQanto LLC
CreateAppDir=no
OutputDir=C:\Users\THINKPAD L15\Antigravity\Desktop Apps\Office 2019 Volume Installer\Output
OutputBaseFilename=Microsoft_Office_2019_Professional_Plus_Volume_Multilingual_Online_x86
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
Name: "word"; Description: "Microsoft Word 2019"; Types: full custom; Flags: fixed
Name: "excel"; Description: "Microsoft Excel 2019"; Types: full custom; Flags: fixed
Name: "powerpoint"; Description: "Microsoft PowerPoint 2019"; Types: full custom; Flags: fixed
Name: "outlook"; Description: "Microsoft Outlook 2019"; Types: full custom; Flags: fixed
Name: "access"; Description: "Microsoft Access 2019"; Types: full custom
Name: "publisher"; Description: "Microsoft Publisher 2019"; Types: full custom
Name: "onenote"; Description: "Microsoft OneNote 2019"; Types: full custom

[Files]
Source: "setup.exe"; DestDir: "{tmp}"; Flags: deleteafterinstall

[Run]
Filename: "{tmp}\setup.exe"; Parameters: "/configure {tmp}\configuration.xml"; Flags: runminimized waituntilterminated; StatusMsg: "Installation de Microsoft Office 2019 Professionnel Plus (En ligne - 32 bits) en cours..."
Filename: "https://presellia.com"; Description: "Visiter presellia.com pour vos autres besoins de licences et logiciels"; Flags: postinstall shellexec

[Code]
function InternetGetConnectedState(var lpdwFlags: DWORD; dwReserved: DWORD): BOOL;
external 'InternetGetConnectedState@wininet.dll stdcall';

function IsInternetConnected: Boolean;
var
  Flags: DWORD;
begin
  Result := InternetGetConnectedState(Flags, 0);
end;

function CheckDiskSpace: Boolean;
var
  FreeSpace, TotalSpace: Int64;
  TempPath: String;
  RequiredSpace: Int64;
begin
  TempPath := ExpandConstant('{tmp}');
  if GetSpaceOnDisk64(TempPath, FreeSpace, TotalSpace) then
  begin
    RequiredSpace := 1500000000; // ~1.5 GB
    if FreeSpace < RequiredSpace then
    begin
      SuppressibleMsgBox(
        'Espace disque insuffisant. Vous devez disposer d''au moins ' + 
        IntToStr(RequiredSpace div 1000000000) + ' Go d''espace libre sur le lecteur (' + ExtractFileDrive(TempPath) + ') pour continuer.', 
        mbCriticalError, MB_OK, MB_OK
      );
      Result := False;
    end else
    begin
      Result := True;
    end;
  end else
  begin
    Result := True;
  end;
end;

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

function GenerateXML: Boolean;
var
  XMLContent: String;
  LangID: String;
begin
  LangID := GetMicrosoftLangID;
  
  XMLContent := '<Configuration>' + #13#10;
  XMLContent := XMLContent + '  <Add OfficeClientEdition="32" Channel="PerpetualVL2019">' + #13#10;
  XMLContent := XMLContent + '    <Product ID="ProPlus2019Volume">' + #13#10;
  XMLContent := XMLContent + '      <Language ID="' + LangID + '" />' + #13#10;
  
  if not WizardIsComponentSelected('access') then
    XMLContent := XMLContent + '      <ExcludeApp ID="Access" />' + #13#10;
  if not WizardIsComponentSelected('publisher') then
    XMLContent := XMLContent + '      <ExcludeApp ID="Publisher" />' + #13#10;
  if not WizardIsComponentSelected('onenote') then
    XMLContent := XMLContent + '      <ExcludeApp ID="OneNote" />' + #13#10;
    
  XMLContent := XMLContent + '    </Product>' + #13#10;
  XMLContent := XMLContent + '  </Add>' + #13#10;
  XMLContent := XMLContent + '  <Display Level="Full" AcceptEULA="TRUE" />' + #13#10;
  XMLContent := XMLContent + '  <Property Name="AUTOACTIVATE" Value="0" />' + #13#10;
  XMLContent := XMLContent + '</Configuration>' + #13#10;
  
  Result := SaveStringToFile(ExpandConstant('{tmp}\configuration.xml'), XMLContent, False);
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  Result := '';
  if not IsInternetConnected then
  begin
    Result := 'Connexion Internet requise. Ce programme d''installation a besoin de télécharger les fichiers depuis le CDN Microsoft. Veuillez vous connecter et réessayer.';
    Exit;
  end;
  
  if not CheckDiskSpace then
  begin
    Result := 'Espace disque insuffisant.';
    Exit;
  end;
  
  if not GenerateXML then
  begin
    Result := 'Erreur lors de la génération du fichier de configuration.';
    Exit;
  end;
end;

function DetectOfficeStatus(var InstalledProducts: String): Integer;
var
  ProdIds: String;
  Found: Boolean;
begin
  Result := 0;
  InstalledProducts := '';
  
  Found := RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'ProductReleaseIds', ProdIds);
  if not Found then
    Found := RegQueryStringValue(HKLM, 'SOFTWARE\Microsoft\Office\ClickToRun\Configuration', 'ProductReleaseIds', ProdIds);
    
  if Found and (ProdIds <> '') then
  begin
    InstalledProducts := ProdIds;
    if Pos('ProPlus2019Volume', ProdIds) > 0 then
      Result := 1
    else if (Pos('ProPlus', ProdIds) > 0) or (Pos('Standard', ProdIds) > 0) or (Pos('O365', ProdIds) > 0) or (Pos('HomePrem', ProdIds) > 0) or (Pos('HomeBusiness', ProdIds) > 0) or (Pos('HomeStudent', ProdIds) > 0) then
      Result := 2
    else
      Result := 0;
  end;
end;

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
    Msg := 'Microsoft Office 2019 Professionnel Plus (Édition Entreprise) est déjà détecté comme installé sur cet ordinateur.' + #13#10 + #13#10 +
           'Pour éviter de réinstaller inutilement le même logiciel, il est conseillé d''annuler.' + #13#10 + #13#10 +
           'Voulez-vous tout de même continuer l''installation ?';
    if MsgBox(Msg, mbConfirmation, MB_YESNO) = IDNO then
    begin
      Result := False;
      Exit;
    end;
  end
  else if OfficeStatus = 2 then
  begin
    Msg := 'Une autre version de Microsoft Office a été détectée sur votre ordinateur (Produits détectés : ' + ProdIds + ').' + #13#10 + #13#10 +
           'Pour éviter des conflits, des blocages de l''installation ou des erreurs d''activation, il est fortement recommandé de la désinstaller manuellement au préalable.' + #13#10 + #13#10 +
           'Voulez-vous poursuivre l''installation malgré tout ? (Non recommandé)';
    if MsgBox(Msg, mbConfirmation, MB_YESNO) = IDNO then
    begin
      Result := False;
      Exit;
    end;
  end;
end;

procedure InitializeWizard;
var
  CustomSpaceLabel: TNewStaticText;
begin
  WizardForm.DiskSpaceLabel.Visible := False;
  
  CustomSpaceLabel := TNewStaticText.Create(WizardForm);
  CustomSpaceLabel.Parent := WizardForm.SelectComponentsPage;
  CustomSpaceLabel.Left := WizardForm.DiskSpaceLabel.Left;
  CustomSpaceLabel.Top := WizardForm.DiskSpaceLabel.Top;
  CustomSpaceLabel.Width := WizardForm.DiskSpaceLabel.Width;
  CustomSpaceLabel.Height := WizardForm.DiskSpaceLabel.Height;
  CustomSpaceLabel.Font := WizardForm.DiskSpaceLabel.Font;
  CustomSpaceLabel.Caption := 'L''installation de Microsoft Office 2019 (32 bits) nécessite environ 4 Go d''espace disque libre.';
end;

procedure DeinitializeSetup;
var
  ErrorCode: Integer;
begin
  if WizardForm.YesRadio.Visible and WizardForm.NoRadio.Checked then
  begin
    ShellExec('open', 'https://presellia.com', '', '', SW_SHOWNORMAL, ewNoWait, ErrorCode);
  end;
end;
