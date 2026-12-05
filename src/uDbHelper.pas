unit uDbHelper;

interface

uses
  SysUtils, ADODB;

{ Mengamankan string untuk query MySQL via ODBC dengan escape backslash & QuotedStr }
function SqlSafeStr(const S: string): string;

{ Memformat tanggal ke 'yyyy-mm-dd' yang aman untuk MySQL }
function SqlSafeDate(const D: TDateTime): string;

{ Mengamankan nilai integer }
function SqlSafeInt(const S: string; DefaultVal: Integer = 0): string;

{ Mengamankan nilai desimal/float }
function SqlSafeFloat(const S: string; DefaultVal: Double = 0): string;

{ Refresh TADOQuery dengan DisableControls/EnableControls agar DBGrid ringan }
procedure RefreshQuery(Q: TADOQuery);

implementation

function SqlSafeStr(const S: string): string;
var
  Clean: string;
begin
  Clean := StringReplace(S, #0, '', [rfReplaceAll]);
  Clean := StringReplace(Clean, '\', '\\', [rfReplaceAll]);
  Result := QuotedStr(Clean);
end;

function SqlSafeDate(const D: TDateTime): string;
begin
  Result := QuotedStr(FormatDateTime('yyyy-mm-dd', D));
end;

function SqlSafeInt(const S: string; DefaultVal: Integer): string;
begin
  Result := IntToStr(StrToIntDef(Trim(S), DefaultVal));
end;

function SqlSafeFloat(const S: string; DefaultVal: Double): string;
begin
  Result := FloatToStr(StrToFloatDef(Trim(S), DefaultVal));
end;

procedure RefreshQuery(Q: TADOQuery);
begin
  if Q = nil then Exit;
  Q.DisableControls;
  try
    Q.Close;
    Q.Open;
  finally
    Q.EnableControls;
  end;
end;

end.
