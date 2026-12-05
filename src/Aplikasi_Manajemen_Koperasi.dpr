program Rancangan_Form;

uses
  Forms,
  Syntax_RancanganForm in 'Syntax_RancanganForm.pas' {Form1},
  Syntax_dashboard in 'Syntax_dashboard.pas' {Form2},
  Syntax_koneksi_databae in 'Syntax_koneksi_databae.pas';

{$R *.res}

begin
  Application.Initialize;
  Application.CreateForm(TForm1, Form1);
  Application.CreateForm(TForm2, Form2);
  Application.Run;
end.
