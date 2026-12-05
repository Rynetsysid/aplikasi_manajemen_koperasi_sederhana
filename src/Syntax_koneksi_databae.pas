unit Syntax_koneksi_databae;

interface

uses
  SysUtils, Classes, ADODB, Dialogs;

var
  ADOConnGlobal: TADOConnection;

procedure InitKoneksi;

implementation

procedure InitKoneksi;
begin
  try
    if ADOConnGlobal = nil then
      ADOConnGlobal := TADOConnection.Create(nil);

    if not ADOConnGlobal.Connected then
    begin
      ADOConnGlobal.LoginPrompt := False;
      ADOConnGlobal.ConnectionString :=
        'Provider=MSDASQL.1;Persist Security Info=False;Data Source=ODBC_PASCAL_KOPERASI';
      ADOConnGlobal.Connected := True;
    end;
  except
    on E: Exception do
      ShowMessage('? Gagal Terhubung ke Database: ' + E.Message);
  end;
end;


end.
