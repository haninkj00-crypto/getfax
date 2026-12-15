[Setup]
; 프로그램 기본 정보 (.vbp 기준)
AppName=getfax
AppVersion=1.0.0
AppPublisher=이도원
AppComments=복잡한 컬러와 무늬가 있는 문서를 최대한 보존하여 팩스용 이미지로 만듭니다.
DefaultDirName={autopf}\getfax
DefaultGroupName=getfax

; 고전 UI 스타일 강제 적용 (왼쪽 파란 배너 마법사)
WizardStyle=classic
Compression=lzma2
SolidCompression=yes
OutputDir=Output
OutputBaseFilename=getfax_Setup_v1.0.0

; 64비트 OS에서는 64비트 모드로 동작하되, 32비트 OS에서도 설치 가능
ArchitecturesAllowed=x86 x64
ArchitecturesInstallIn64BitMode=x64

; 한국어 단독 모드
LanguageDetectionMethod=none
ShowLanguageDialog=no

[Languages]
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"

[Files]
; 1. VB5 런타임 및 공용 컨트롤
Source: "MSVBVM50.DLL"; DestDir: "{sys}"; Flags: restartreplace sharedfile regserver 32bit
Source: "comctl32.ocx"; DestDir: "{sys}"; Flags: restartreplace sharedfile regserver 32bit

; 2. 단일 VB5 프론트엔드 및 PDB
Source: "getfax100.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "getfax100.pdb"; DestDir: "{app}"; Flags: ignoreversion

; 3. 백엔드 엔진 3종 및 PDB (실행 시 getfax.exe가 OS/AVX2 감지 후 자동 선택)
Source: "faxeng32.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "faxeng32.pdb"; DestDir: "{app}"; Flags: ignoreversion
Source: "faxeng64.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "faxeng64.pdb"; DestDir: "{app}"; Flags: ignoreversion
Source: "faxeng64_avx2.exe"; DestDir: "{app}"; Flags: ignoreversion
Source: "faxeng64_avx2.pdb"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
; 탐색기 우클릭: GUI 실행 (32/64비트 공통)
Root: HKCR; Subkey: "SystemFileAssociations\image\shell\FaxConvertGUI"; ValueType: string; ValueName: ""; ValueData: "팩스 변환 설정 열기..."; Flags: uninsdeletekey
Root: HKCR; Subkey: "SystemFileAssociations\image\shell\FaxConvertGUI"; ValueType: string; ValueName: "Icon"; ValueData: """{app}\getfax100.exe"""
Root: HKCR; Subkey: "SystemFileAssociations\image\shell\FaxConvertGUI\command"; ValueType: string; ValueName: ""; ValueData: """{app}\getfax100.exe"" ""%1"""

; 탐색기 우클릭: 백엔드 직접 자동 변환 (64비트 OS는 범용 SSE2, 32비트 OS는 32비트 호출)
Root: HKCR; Subkey: "SystemFileAssociations\image\shell\FaxConvertAuto"; ValueType: string; ValueName: ""; ValueData: "여기에 팩스 TIFF로 자동 변환"; Flags: uninsdeletekey
Root: HKCR; Subkey: "SystemFileAssociations\image\shell\FaxConvertAuto"; ValueType: string; ValueName: "Icon"; ValueData: """{app}\getfax100.exe"""
Root: HKCR; Subkey: "SystemFileAssociations\image\shell\FaxConvertAuto\command"; ValueType: string; ValueName: ""; ValueData: """{app}\faxeng64.exe"" ""%1"" ""%1"" adaptive 0"; Check: Is64BitInstallMode
Root: HKCR; Subkey: "SystemFileAssociations\image\shell\FaxConvertAuto\command"; ValueType: string; ValueName: ""; ValueData: """{app}\faxeng32.exe"" ""%1"" ""%1"" adaptive 0"; Check: not Is64BitInstallMode

[Icons]
Name: "{group}\getfax"; Filename: "{app}\getfax100.exe"
Name: "{group}\프로그램 제거"; Filename: "{uninstallexe}"
[InstallDelete]
Type: files; Name: "{app}\getfax_x64.exe"
Type: files; Name: "{app}\getfax_x64.pdb"
Type: files; Name: "{app}\getfax_x86.exe"
Type: files; Name: "{app}\getfax_x86.pdb"