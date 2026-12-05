unit Syntax_RancanganForm;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, jpeg, ExtCtrls, StdCtrls, Buttons, Mask, IniFiles, DateUtils,
  ADODB, uDbHelper;

type
  TForm1 = class(TForm)
    isi_username: TEdit;
    isi_password: TEdit;
    tombol_log_in: TBitBtn;
    jam: TTimer;
    kotak_grup_login: TGroupBox;
    tombol_off: TBitBtn;
    alat_geser: TTimer;
    panel_box: TPanel;
    gambar_spanduk: TImage;
    Label1: TLabel;
    teks_info: TLabel;
    panel_jam: TPanel;
    Label2: TLabel;
    ingat_login: TCheckBox;
    lihat_password: TCheckBox;
    procedure jamTimer(Sender: TObject);
    procedure tombol_log_inClick(Sender: TObject);
    procedure tombol_offClick(Sender: TObject);
    procedure alat_geserTimer(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure lihat_passwordClick(Sender: TObject);
    procedure isi_usernameEnter(Sender: TObject);
    procedure isi_passwordEnter(Sender: TObject);
    procedure isi_usernameExit(Sender: TObject);
    procedure isi_passwordExit(Sender: TObject);
  private
    { Private declarations }
  public
    { Public declarations }
  end;

var
  Form1: TForm1;
  LoggedUser: string;
  const
  PLACEHOLDER_USERNAME = ' Silahkan Masukan Username Anda';
  PLACEHOLDER_PASSWORD = ' Silahkan Masukan Password Anda';

  NamaHari: array[1..7] of string =
    ('Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu');

  NamaBulan: array[1..12] of string =
    ('Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
     'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember');

implementation

uses Syntax_dashboard, Syntax_koneksi_databae;

{$R *.dfm}

function IndoHari(Eng: string): string;
begin
  Eng := LowerCase(Eng);
  if Eng = 'january' then Result := 'Januari' else
  if Eng = 'february' then Result := 'Februari' else
  if Eng = 'march' then Result := 'Maret' else
  if Eng = 'april' then Result := 'April' else
  if Eng = 'may' then Result := 'Mei' else
  if Eng = 'june' then Result := 'Juni' else
  if Eng = 'august' then Result := 'Agustus' else
  if Eng = 'september' then Result := 'September' else
  if Eng = 'october' then Result := 'Oktober' else
  if Eng = 'november' then Result := 'November' else
  if Eng = 'december' then Result := 'Desember' else
    Result := Eng;
end;

procedure TForm1.jamTimer(Sender: TObject);
var
  D, M, Y: Word;
  HariIndex: Integer;
begin
  DecodeDate(Date, Y, M, D);
  HariIndex := DayOfWeek(Date);  // 1 = Minggu

  panel_jam.Caption := Format('%s, %.2d %s %d | %s WIB',
    [ NamaHari[HariIndex],
      D,
      NamaBulan[M],
      Y,
      FormatDateTime('hh:nn:ss', Time)
    ]);
end;

procedure TForm1.tombol_log_inClick(Sender: TObject);
var
  Q: TADOQuery;
  LoginValid: Boolean;
begin
  if (isi_username.Text = PLACEHOLDER_USERNAME) or
     (isi_password.Text = PLACEHOLDER_PASSWORD) or
     (Trim(isi_username.Text) = '') or
     (Trim(isi_password.Text) = '') then
  begin
    MessageDlg('Username dan Password wajib diisi!', mtWarning, [mbOK], 0);
    Exit;
  end;

  Q := TADOQuery.Create(nil);
  try
    try
      InitKoneksi;
      Q.Connection := ADOConnGlobal;
      Q.SQL.Text :=
        'SELECT username FROM user ' +
        'WHERE username = ' + SqlSafeStr(Trim(isi_username.Text)) +
        ' AND password = ' + SqlSafeStr(isi_password.Text);
      Q.Open;
      LoginValid := not Q.IsEmpty;
    except
      on E: Exception do
      begin
        MessageDlg('Gagal memeriksa login ke database: ' + E.Message, mtError, [mbOK], 0);
        Exit;
      end;
    end;
  finally
    Q.Free;
  end;

  if not LoginValid then
  begin
    MessageDlg('Username atau Password Salah!', mtWarning, [mbOK], 0);
    Exit;
  end;

  LoggedUser := Trim(isi_username.Text);

  Form2.UpdateWelcomeMessage;
  Form2.Show;
  Form1.Hide;
end;

{
procedure TForm1.tombol_log_inClick(Sender: TObject);
begin
  if (isi_username.Text <> 'admin') or (isi_password.Text <> '123') then
  begin
    MessageDlg('Username atau Password Salah!', mtWarning, [mbOK], 0);
    Exit;
  end;
  LoggedUser := isi_username.Text;

  Form2.UpdateWelcomeMessage;
  Form2.Show;
  Form1.Hide;
end;
}

procedure TForm1.tombol_offClick(Sender: TObject);
begin
if (MessageDlg('Yakin ingin menutup aplikasi ini?',mtConfirmation,[mbOK, mbCancel],0)=mrOK) then
//HapusLogin;
Application.Terminate;
end;

procedure TForm1.alat_geserTimer(Sender: TObject);
begin
   teks_info.Left := teks_info.Left - 2;
   if teks_info.Left + teks_info.Width < 0 then
      teks_info.Left := Form1.Width;
end;

procedure TForm1.FormCreate(Sender: TObject);
begin
  teks_info.Caption := 'Selamat Datang di Aplikasi Manajemen Koperasi Samudra Biru. Silahkan Masukan Identitas Anda';
  // Username
  isi_username.Text := PLACEHOLDER_USERNAME;
  isi_username.Font.Color := clGrayText;

  // Password
  isi_password.Text := PLACEHOLDER_PASSWORD;
  isi_password.Font.Color := clGrayText;
  isi_password.PasswordChar := #0; // sementara tidak disembunyikan
begin
  InitKoneksi;
end;
end;

//Plugin
procedure TForm1.lihat_passwordClick(Sender: TObject);
begin
  if lihat_password.Checked then
    isi_password.PasswordChar := #0   // tampil
  else
    isi_password.PasswordChar := '*'  // sembunyi
end;

procedure TForm1.isi_usernameEnter(Sender: TObject);
begin
  if isi_username.Text = PLACEHOLDER_USERNAME then
  begin
    isi_username.Text := '';
    isi_username.Font.Color := clWindowText;
  end;
end;

procedure TForm1.isi_passwordEnter(Sender: TObject);
begin
  if isi_password.Text = PLACEHOLDER_PASSWORD then
  begin
    isi_password.Text := '';
    isi_password.Font.Color := clWindowText;
    isi_password.PasswordChar := '*'; // aktifkan mask
  end;
end;

procedure TForm1.isi_usernameExit(Sender: TObject);
begin
  if Trim(isi_username.Text) = '' then
  begin
    isi_username.Text := PLACEHOLDER_USERNAME;
    isi_username.Font.Color := clGrayText;
  end;
end;

procedure TForm1.isi_passwordExit(Sender: TObject);
begin
  if Trim(isi_password.Text) = '' then
  begin
    isi_password.PasswordChar := #0;
    isi_password.Text := PLACEHOLDER_PASSWORD;
    isi_password.Font.Color := clGrayText;
  end;
end;

end.




