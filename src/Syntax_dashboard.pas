unit Syntax_dashboard;

interface

uses
  Windows, Messages, SysUtils, Variants, Classes, Graphics, Controls, Forms,
  Dialogs, MMsystem, ExtCtrls, ComCtrls, Menus, Grids, DBGrids, StdCtrls, Buttons,
  jpeg, DB, ADODB, Math, QRCtrls, QuickRpt;

type
  TJenisPerubahanPetugas = (
    jpPetugasTidakAda,
    jpPetugasDataSaja,
    jpPetugasIDSaja,
    jpPetugasIDDanData,
    jpPetugasRelasiSaja,
    jpPetugasRelasiDanData,
    jpPetugasIDDanRelasi
  );
  TJenisPerubahanSimpanan = (
    jpSimpananTidakAda,
    jpSimpananDataSaja,
    jpSimpananIDSaja,
    jpSimpananIDDanData,
    jpSimpananRelasiSaja,
    jpSimpananRelasiDanData,
    jpSimpananIDDanRelasi
  );
  TJenisPerubahanAngsuran = (
    jpAngsuranTidakAda,
    jpAngsuranDataSaja,
    jpAngsuranIDSaja,
    jpAngsuranIDDanData,
    jpAngsuranRelasiSaja,
    jpAngsuranRelasiDanData,
    jpAngsuranIDDanRelasi
  );
    TJenisPerubahanDetailAngsuran = (
    jpDetailAngsuranTidakAda,
    jpDetailAngsuranDataSaja,
    jpDetailAngsuranIDSaja,
    jpDetailAngsuranIDDanData,
    jpDetailAngsuranRelasiSaja,
    jpDetailAngsuranRelasiDanData,
    jpDetailAngsuranIDDanRelasi
  );
    TJenisPerubahanKategori = (
    jkTidakAda,
    jkIDSaja,
    jkNamaSaja,
    jkIDDanNama
  );
    TJenisPerubahanPinjaman = (
    jpDetailPinjamanTidakAda,
    jpDetailPinjamanDataSaja,
    jpDetailPinjamanIDSaja,
    jpDetailPinjamanIDDanData,
    jpDetailPinjamanRelasiSaja,
    jpDetailPinjamanRelasiDanData,
    jpDetailPinjamanIDDanRelasi
  );
  TModeView = (mvNormal, mvTambah, mvEdit, mvCari, mvLihat);
  TForm2 = class(TForm)
    Panel1: TPanel;
    Page_Tabel_Koperasi: TPageControl;
    tab_anggota: TTabSheet;
    Timer1: TTimer;
    spanduk_dashboard: TImage;
    Panel2: TPanel;
    Panel3: TPanel;
    DBGrid_Anggota: TDBGrid;
    teks_info: TLabel;
    Timer2: TTimer;
    Panel4: TPanel;
    DataSource_Anggota: TDataSource;
    tab_petugaskoperasi: TTabSheet;
    GroupBox1: TGroupBox;
    Label1: TLabel;
    Label2: TLabel;
    Label3: TLabel;
    Label4: TLabel;
    Label5: TLabel;
    Label6: TLabel;
    Label8: TLabel;
    Label9: TLabel;
    Label10: TLabel;
    pilih_jeniskelamin_anggota: TComboBox;
    pilih_status_anggota: TComboBox;
    isi_kode_anggota: TEdit;
    isi_nama_lengkap_anggota: TEdit;
    isi_alamat_anggota: TEdit;
    isi_tempat_lahir_anggota: TEdit;
    isi_nomor_telepon_anggota: TEdit;
    isi_keterangan_anggota: TEdit;
    kalender_tanggal_lahir_anggota: TDateTimePicker;
    tab_simpanan: TTabSheet;
    tab_angsuran: TTabSheet;
    tab_det_angsuran: TTabSheet;
    tab_kategori_pinjaman: TTabSheet;
    tab_pinjaman: TTabSheet;
    Panel5: TPanel;
    GroupBox2: TGroupBox;
    Label11: TLabel;
    Label12: TLabel;
    Label13: TLabel;
    Label14: TLabel;
    Label15: TLabel;
    Label17: TLabel;
    isi_kode_petugas_koperasi: TEdit;
    isi_nama_petugas: TEdit;
    isi_alamat_petugas: TEdit;
    isi_tempat_lahir_petugas: TEdit;
    isi_nomor_telepon_petugas: TEdit;
    kalender_tanggal_lahir_petugas: TDateTimePicker;
    DBGrid_PetugasKoperasi: TDBGrid;
    DBGrid_Simpanan: TDBGrid;
    Panel6: TPanel;
    GroupBox3: TGroupBox;
    Label16: TLabel;
    Label18: TLabel;
    Label20: TLabel;
    Label24: TLabel;
    isi_kode_angsuran: TEdit;
    isi_urutan_angsuran: TEdit;
    isi_besaran_angsuran: TEdit;
    isi_keterangan_angsuran: TEdit;
    Panel7: TPanel;
    GroupBox4: TGroupBox;
    Label21: TLabel;
    Label22: TLabel;
    Label25: TLabel;
    Label27: TLabel;
    Label28: TLabel;
    Label31: TLabel;
    isi_kode_simpanan: TEdit;
    isi_nama_simpanan: TEdit;
    isi_keterangan_simpanan: TEdit;
    isi_besaran_simpanan: TEdit;
    DBGrid_Angsuran: TDBGrid;
    kalender_tanggal_simpanan: TDateTimePicker;
    Panel8: TPanel;
    GroupBox5: TGroupBox;
    Label33: TLabel;
    Label34: TLabel;
    Label36: TLabel;
    Label37: TLabel;
    pilih_besaran_angsuran: TComboBox;
    pilih_kode_angsuran: TComboBox;
    isi_keterangan_detailangsuran: TEdit;
    kalender_jatuhtempo: TDateTimePicker;
    DBGrid_Detail_Angsuran: TDBGrid;
    Panel9: TPanel;
    GroupBox6: TGroupBox;
    Label38: TLabel;
    Label46: TLabel;
    isi_kode_namapinjaman: TComboBox;
    isi_kode_kategori_pinjaman: TEdit;
    Panel10: TPanel;
    GroupBox7: TGroupBox;
    Label47: TLabel;
    Label48: TLabel;
    Label49: TLabel;
    Label50: TLabel;
    Label55: TLabel;
    isi_kode_pinjaman: TEdit;
    isi_nama_pinjaman: TEdit;
    isi_besaran_pinjaman: TEdit;
    DBGrid_Pinjaman: TDBGrid;
    Label23: TLabel;
    pilih_kode_kategori: TComboBox;
    Label56: TLabel;
    pilih_kode_anggota_angsuran: TComboBox;
    kalender_tanggal_pembayaran: TDateTimePicker;
    Label57: TLabel;
    pilih_kode_anggota_pinjaman: TComboBox;
    isi_keterangan_pinjaman: TEdit;
    Label29: TLabel;
    Label41: TLabel;
    Label40: TLabel;
    Label43: TLabel;
    Label42: TLabel;
    kalender_tanggal_pengajuan: TDateTimePicker;
    kaleneder_tanggal_penyerahan_pinjaman: TDateTimePicker;
    kalender_tanggal_pinjaman_dihitung: TDateTimePicker;
    kalender_tanggal_pelunasan: TDateTimePicker;
    ADO_Tabel_Anggota: TADOQuery;
    ADO_Tabel_PetugasKoperasi: TADOQuery;
    DataSource_Petugas_Koperasi: TDataSource;
    ADO_Tabel_Angsuran: TADOQuery;
    ADO_Tabel_Detail_Angsuran: TADOQuery;
    ADO_Tabel_Kategori_Pinjaman: TADOQuery;
    ADO_Tabel_Pinjaman: TADOQuery;
    DataSource_Simpanan: TDataSource;
    DataSource_Pinjaman: TDataSource;
    DataSource_Angsuran: TDataSource;
    DataSource_Detail_Angsuran: TDataSource;
    DataSource_Kategori_Pinjaman: TDataSource;
    ADO_Tabel_Simpanan: TADOQuery;
    tombol_tambah_data_anggota: TBitBtn;
    pilih_kode_angsuran_pinjaman: TComboBox;
    tombol_edit_data_anggota: TBitBtn;
    tombol_hapus_data_anggota: TBitBtn;
    tombol_simpan_data_anggota: TBitBtn;
    tombol_print_anggota: TBitBtn;
    tombol_kembali_utama: TBitBtn;
    MainMenu1: TMainMenu;
    File1: TMenuItem;
    N1: TMenuItem;
    CloseApp1: TMenuItem;
    tombol_edit_data_petugas: TBitBtn;
    tombol_hapus_data_petugas: TBitBtn;
    tombol_cari_data_petugas: TBitBtn;
    tombol_simpan_data_petugas: TBitBtn;
    tombol_print_data_petugas: TBitBtn;
    tombol_tambah_data_petugas: TBitBtn;
    tombol_tambah_data_simpanan: TBitBtn;
    tombol_edit_data_simpanan: TBitBtn;
    tombol_hapus_data_simpanan: TBitBtn;
    tombol_cari_data_simpanan: TBitBtn;
    tombol_simpan_data_simpanan: TBitBtn;
    tombol_print_data_simpanan: TBitBtn;
    tombol_batal_cekdata: TBitBtn;
    tombol_tambahdata_angsuran: TBitBtn;
    tombol_editdata_angsuran: TBitBtn;
    tombol_hapusdata_angsuran: TBitBtn;
    tombol_caridata_angsuran: TBitBtn;
    tombol_simpandata_angsuran: TBitBtn;
    tombol_printdata_angsuran: TBitBtn;
    tombol_batalcek_detail_angsuran: TBitBtn;
    tombol_tambahdata_detail_angsuran: TBitBtn;
    tombol_editdata_detail_angsuran: TBitBtn;
    tombol_hapusdata_detail_angsuran: TBitBtn;
    tombol_caridata_detail_angsuran: TBitBtn;
    tombol_simpandata_detail_angsuran: TBitBtn;
    tombol_printdata_detail_angsuran: TBitBtn;
    tombol_tambahdata_kategori_pinjaman: TBitBtn;
    tombol_editdata_kategori_pinjaman: TBitBtn;
    tombol_hapusdata_kategori_pinjaman: TBitBtn;
    tombol_caridata_kategori_pinjaman: TBitBtn;
    tombol_simpandata_kategori_pinjaman: TBitBtn;
    tombol_printdata_kategori_pinjaman: TBitBtn;
    tombol_tambahdata_pinjaman: TBitBtn;
    tombol_editdata_pinjaman: TBitBtn;
    tombol_hapusdata_pinjaman: TBitBtn;
    tombol_caridata_pinjaman: TBitBtn;
    tombol_simpandata_pinjaman: TBitBtn;
    tombol_printdata_pinjaman: TBitBtn;
    pilih_kode_anggota_simpanan: TComboBox;
    tombol_cari_data_anggota: TBitBtn;
    tombol_batalcek_petugas: TBitBtn;
    ComboBox_Percobaan_Relasi: TComboBox;
    tombol_batal_cekdata_simpanan: TBitBtn;
    tombol_batalcek_kategori_pinjaman: TBitBtn;
    DBGrid_Kategori_Pinjaman: TDBGrid;
    tombol_batalcek_pinjaman: TBitBtn;
    GroupBox_Print_Anggota: TGroupBox;
    PrintData_Anggota: TQuickRep;
    Cetakan_Anggota: TQRBand;
    QRImage2: TQRImage;
    QRLabel1: TQRLabel;
    QRLabel2: TQRLabel;
    QRLabel3: TQRLabel;
    QRLabel4: TQRLabel;
    QRShape1: TQRShape;
    QRLabel5: TQRLabel;
    QRShape4: TQRShape;
    QRLabel7: TQRLabel;
    QRShape5: TQRShape;
    QRShape6: TQRShape;
    QRLabel9: TQRLabel;
    QRShape7: TQRShape;
    QRLabel10: TQRLabel;
    QRShape8: TQRShape;
    QRLabel11: TQRLabel;
    QRShape3: TQRShape;
    QRLabel12: TQRLabel;
    QRShape9: TQRShape;
    QRLabel13: TQRLabel;
    QRShape10: TQRShape;
    QRLabel14: TQRLabel;
    QRShape11: TQRShape;
    QRLabel6: TQRLabel;
    QRLabel8: TQRLabel;
    QRShape2: TQRShape;
    QRShape13: TQRShape;
    QRShape14: TQRShape;
    QRShape15: TQRShape;
    QRShape16: TQRShape;
    QRShape17: TQRShape;
    QRShape18: TQRShape;
    QRShape19: TQRShape;
    QRShape12: TQRShape;
    cantum_id_anggota: TQRDBText;
    cantum_nama_anggota: TQRDBText;
    cantum_alamat_anggota: TQRDBText;
    cantum_tempat_lahir_anggota: TQRDBText;
    cantum_tanggal_lahir_anggota: TQRDBText;
    cantum_jenis_kelamin_anggota: TQRDBText;
    cantum_status_anggota: TQRDBText;
    cantum_nomor_telepon_anggota: TQRDBText;
    cantum_keterangan_anggota: TQRDBText;
    GroupBox_Petugas: TGroupBox;
    PrintData_Petugas: TQuickRep;
    Cetakan_Petugas: TQRBand;
    QRImage3: TQRImage;
    QRImage4: TQRImage;
    QRLabel15: TQRLabel;
    QRLabel16: TQRLabel;
    QRLabel17: TQRLabel;
    QRLabel18: TQRLabel;
    QRShape20: TQRShape;
    QRLabel19: TQRLabel;
    QRShape21: TQRShape;
    QRLabel20: TQRLabel;
    QRShape22: TQRShape;
    QRShape23: TQRShape;
    QRLabel21: TQRLabel;
    QRLabel22: TQRLabel;
    QRShape26: TQRShape;
    QRShape27: TQRShape;
    QRLabel25: TQRLabel;
    QRShape28: TQRShape;
    QRLabel26: TQRLabel;
    QRShape29: TQRShape;
    QRLabel27: TQRLabel;
    QRLabel28: TQRLabel;
    QRShape30: TQRShape;
    QRShape31: TQRShape;
    QRShape32: TQRShape;
    QRShape33: TQRShape;
    QRShape36: TQRShape;
    QRShape37: TQRShape;
    QRShape38: TQRShape;
    QRDBText1: TQRDBText;
    QRDBText2: TQRDBText;
    QRDBText3: TQRDBText;
    QRDBText4: TQRDBText;
    QRDBText5: TQRDBText;
    QRDBText8: TQRDBText;
    QRDBText9: TQRDBText;
    GroupBox_Simpanan: TGroupBox;
    PrintData_Simpanan: TQuickRep;
    Cetakan_Simpanan: TQRBand;
    QRImage5: TQRImage;
    QRImage6: TQRImage;
    QRLabel23: TQRLabel;
    QRLabel24: TQRLabel;
    QRLabel29: TQRLabel;
    QRLabel30: TQRLabel;
    QRShape24: TQRShape;
    QRLabel31: TQRLabel;
    QRShape25: TQRShape;
    QRLabel32: TQRLabel;
    QRShape35: TQRShape;
    QRLabel33: TQRLabel;
    QRShape39: TQRShape;
    QRShape40: TQRShape;
    QRLabel35: TQRLabel;
    QRShape41: TQRShape;
    QRLabel36: TQRLabel;
    QRShape42: TQRShape;
    QRLabel37: TQRLabel;
    QRLabel38: TQRLabel;
    QRShape43: TQRShape;
    QRShape44: TQRShape;
    QRShape45: TQRShape;
    QRShape47: TQRShape;
    QRShape48: TQRShape;
    QRShape49: TQRShape;
    QRDBText6: TQRDBText;
    QRDBText7: TQRDBText;
    QRDBText10: TQRDBText;
    QRDBText11: TQRDBText;
    QRDBText13: TQRDBText;
    QRDBText14: TQRDBText;
    GroupBox_Angsuran: TGroupBox;
    PrintData_Angsuran: TQuickRep;
    Cetakan_Angsuran: TQRBand;
    QRImage7: TQRImage;
    QRImage8: TQRImage;
    QRLabel34: TQRLabel;
    QRLabel39: TQRLabel;
    QRLabel40: TQRLabel;
    QRLabel41: TQRLabel;
    QRShape34: TQRShape;
    QRLabel42: TQRLabel;
    QRShape46: TQRShape;
    QRLabel43: TQRLabel;
    QRShape50: TQRShape;
    QRLabel44: TQRLabel;
    QRShape51: TQRShape;
    QRShape52: TQRShape;
    QRLabel45: TQRLabel;
    QRShape53: TQRShape;
    QRLabel46: TQRLabel;
    QRShape54: TQRShape;
    QRLabel47: TQRLabel;
    QRLabel48: TQRLabel;
    QRShape55: TQRShape;
    QRShape56: TQRShape;
    QRShape57: TQRShape;
    QRShape59: TQRShape;
    QRShape60: TQRShape;
    QRDBText12: TQRDBText;
    QRDBText17: TQRDBText;
    QRDBText18: TQRDBText;
    QRDBText19: TQRDBText;
    QRShape61: TQRShape;
    QRShape62: TQRShape;
    QRLabel49: TQRLabel;
    QRDBText21: TQRDBText;
    QRShape63: TQRShape;
    QRDBText16: TQRDBText;
    QRDBText15: TQRDBText;
    GroupBox_Detail_Angsuran: TGroupBox;
    PrintData_DetailAngsuran: TQuickRep;
    Cetakan_DetailAngsuran: TQRBand;
    QRImage9: TQRImage;
    QRImage10: TQRImage;
    QRLabel50: TQRLabel;
    QRLabel51: TQRLabel;
    QRLabel52: TQRLabel;
    QRLabel53: TQRLabel;
    QRShape58: TQRShape;
    QRLabel54: TQRLabel;
    QRShape66: TQRShape;
    QRLabel57: TQRLabel;
    QRShape68: TQRShape;
    QRLabel58: TQRLabel;
    QRShape69: TQRShape;
    QRLabel59: TQRLabel;
    QRShape70: TQRShape;
    QRShape73: TQRShape;
    QRShape74: TQRShape;
    QRDBText20: TQRDBText;
    QRDBText23: TQRDBText;
    QRDBText24: TQRDBText;
    QRShape75: TQRShape;
    QRShape76: TQRShape;
    QRLabel61: TQRLabel;
    QRDBText25: TQRDBText;
    GroupBox_Kategori_Pinjaman: TGroupBox;
    PrintData_KategoriPinjaman: TQuickRep;
    Cetakan_KategoriPinjaman: TQRBand;
    QRImage11: TQRImage;
    QRImage12: TQRImage;
    QRLabel55: TQRLabel;
    QRLabel56: TQRLabel;
    QRLabel60: TQRLabel;
    QRLabel62: TQRLabel;
    QRShape64: TQRShape;
    QRLabel63: TQRLabel;
    QRShape65: TQRShape;
    QRLabel64: TQRLabel;
    QRShape71: TQRShape;
    QRLabel66: TQRLabel;
    QRShape72: TQRShape;
    QRShape78: TQRShape;
    QRDBText22: TQRDBText;
    QRDBText26: TQRDBText;
    GroupBox_Pinjaman: TGroupBox;
    PrintData_Pinjaman: TQuickRep;
    Cetakan_Pinjaman: TQRBand;
    QRImage13: TQRImage;
    QRImage14: TQRImage;
    QRLabel68: TQRLabel;
    QRLabel69: TQRLabel;
    QRLabel70: TQRLabel;
    QRLabel71: TQRLabel;
    QRShape81: TQRShape;
    QRLabel72: TQRLabel;
    QRShape82: TQRShape;
    QRLabel73: TQRLabel;
    QRShape83: TQRShape;
    QRLabel74: TQRLabel;
    QRShape84: TQRShape;
    QRLabel75: TQRLabel;
    QRShape85: TQRShape;
    QRShape86: TQRShape;
    QRShape87: TQRShape;
    QRDBText29: TQRDBText;
    QRDBText30: TQRDBText;
    QRDBText31: TQRDBText;
    QRShape88: TQRShape;
    QRShape89: TQRShape;
    QRLabel76: TQRLabel;
    QRDBText32: TQRDBText;
    QRShape67: TQRShape;
    QRLabel65: TQRLabel;
    QRShape77: TQRShape;
    QRShape79: TQRShape;
    QRShape80: TQRShape;
    QRShape90: TQRShape;
    QRShape91: TQRShape;
    QRShape92: TQRShape;
    QRShape93: TQRShape;
    QRShape94: TQRShape;
    QRShape95: TQRShape;
    QRShape96: TQRShape;
    QRShape97: TQRShape;
    QRShape98: TQRShape;
    QRShape99: TQRShape;
    QRLabel67: TQRLabel;
    QRLabel77: TQRLabel;
    QRLabel78: TQRLabel;
    QRLabel79: TQRLabel;
    QRLabel80: TQRLabel;
    QRDBText28: TQRDBText;
    QRDBText33: TQRDBText;
    QRDBText34: TQRDBText;
    QRDBText35: TQRDBText;
    QRDBText27: TQRDBText;
    QRDBText36: TQRDBText;
    QRImage1: TQRImage;
    panel_user: TPanel;
    QRShape100: TQRShape;
    QRShape101: TQRShape;
    QRLabel81: TQRLabel;
    QRDBText37: TQRDBText;
    keterangan_petugas: TEdit;
    Label19: TLabel;
    //procedure BitBtn7Click(Sender: TObject);
    procedure Timer1Timer(Sender: TObject);
    procedure FormCreate(Sender: TObject);
    procedure Timer2Timer(Sender: TObject);
    procedure ClearFieldsAnggota;
    procedure ClearFieldsPetugasKoperasi;
    procedure FormShow(Sender: TObject);
    procedure tombol_kembali_utamaClick(Sender: TObject);
    procedure tombol_tambah_data_anggotaClick(Sender: TObject);
    procedure tombol_edit_data_anggotaClick(Sender: TObject);
    procedure tombol_simpan_data_anggotaClick(Sender: TObject);
    procedure tombol_cari_data_anggotaClick(Sender: TObject);
    procedure tombol_hapus_data_anggotaClick(Sender: TObject);
    procedure N1Click(Sender: TObject);
    procedure CloseApp1Click(Sender: TObject);
    procedure tombol_tambah_data_petugasClick(Sender: TObject);
    procedure tombol_edit_data_petugasClick(Sender: TObject);
    procedure tombol_simpan_data_petugasClick(Sender: TObject);
    procedure tombol_cari_data_petugasClick(Sender: TObject);
    procedure tombol_hapus_data_petugasClick(Sender: TObject);
    procedure tombol_batalcek_petugasClick(Sender: TObject);
    procedure DBGrid_AnggotaCellClick(Column: TColumn);
    procedure DBGrid_PetugasKoperasiCellClick(Column: TColumn);
    procedure kalender_tanggal_lahir_petugasCloseUp(Sender: TObject);
    procedure kalender_tanggal_lahir_anggotaCloseUp(Sender: TObject);
    procedure Page_Tabel_KoperasiChanging(Sender: TObject;
      var AllowChange: Boolean);
    procedure tombol_tambah_data_simpananClick(Sender: TObject);
    procedure tombol_edit_data_simpananClick(Sender: TObject);
    procedure tombol_simpan_data_simpananClick(Sender: TObject);
    procedure tombol_cari_data_simpananClick(Sender: TObject);
    procedure tombol_hapus_data_simpananClick(Sender: TObject);
    procedure tombol_batal_cekdata_simpananClick(Sender: TObject);
    procedure DBGrid_SimpananCellClick(Column: TColumn);
    procedure kalender_tanggal_simpananCloseUp(Sender: TObject);
    procedure tombol_tambahdata_detail_angsuranClick(Sender: TObject);
    procedure tombol_tambahdata_angsuranClick(Sender: TObject);
    procedure tombol_editdata_angsuranClick(Sender: TObject);
    procedure tombol_simpandata_angsuranClick(Sender: TObject);
    procedure tombol_hapusdata_angsuranClick(Sender: TObject);
    procedure DBGrid_AngsuranCellClick(Column: TColumn);
    procedure tombol_batal_cekdataClick(Sender: TObject);
    procedure tombol_caridata_angsuranClick(Sender: TObject);
    procedure tombol_editdata_detail_angsuranClick(Sender: TObject);
    procedure tombol_editdata_kategori_pinjamanClick(Sender: TObject);
    procedure tombol_simpandata_kategori_pinjamanClick(Sender: TObject);
    procedure tombol_hapusdata_kategori_pinjamanClick(Sender: TObject);
    procedure tombol_tambahdata_kategori_pinjamanClick(Sender: TObject);
    procedure tombol_caridata_kategori_pinjamanClick(Sender: TObject);
    procedure DBGrid_Kategori_PinjamanCellClick(Column: TColumn);
    procedure tombol_batalcek_kategori_pinjamanClick(Sender: TObject);
    procedure tombol_tambahdata_pinjamanClick(Sender: TObject);
    procedure tombol_editdata_pinjamanClick(Sender: TObject);
    procedure tombol_simpandata_pinjamanClick(Sender: TObject);
    procedure tombol_batalcek_pinjamanClick(Sender: TObject);
    procedure DBGrid_PinjamanCellClick(Column: TColumn);
    procedure tombol_caridata_pinjamanClick(Sender: TObject);
    procedure tombol_hapusdata_pinjamanClick(Sender: TObject);
    procedure kalender_tanggal_pembayaranCloseUp(Sender: TObject);
    procedure tombol_simpandata_detail_angsuranClick(Sender: TObject);
    procedure tombol_hapusdata_detail_angsuranClick(Sender: TObject);
    procedure tombol_caridata_detail_angsuranClick(Sender: TObject);
    procedure DBGrid_Detail_AngsuranCellClick(Column: TColumn);
    procedure tombol_batalcek_detail_angsuranClick(Sender: TObject);
    procedure pilih_kode_kategoriEnter(Sender: TObject);
    procedure kalender_jatuhtempoCloseUp(Sender: TObject);
    procedure pilih_kode_angsuranChange(Sender: TObject);
    procedure kalender_tanggal_pengajuanCloseUp(Sender: TObject);
    procedure kaleneder_tanggal_penyerahan_pinjamanCloseUp(
      Sender: TObject);
    procedure kalender_tanggal_pinjaman_dihitungCloseUp(Sender: TObject);
    procedure kalender_tanggal_pelunasanCloseUp(Sender: TObject);
    procedure DBGrid_PinjamanKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure DBGrid_Kategori_PinjamanKeyDown(Sender: TObject;
      var Key: Word; Shift: TShiftState);
    procedure DBGrid_Detail_AngsuranKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure DBGrid_AngsuranKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure DBGrid_SimpananKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure DBGrid_PetugasKoperasiKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure DBGrid_AnggotaKeyDown(Sender: TObject; var Key: Word;
      Shift: TShiftState);
    procedure tombol_print_anggotaClick(Sender: TObject);
    procedure tombol_print_data_petugasClick(Sender: TObject);
    procedure tombol_print_data_simpananClick(Sender: TObject);
    procedure tombol_printdata_angsuranClick(Sender: TObject);
    procedure QRDBText15Print(sender: TObject; var Value: String);
    procedure tombol_printdata_detail_angsuranClick(Sender: TObject);
    procedure tombol_printdata_kategori_pinjamanClick(Sender: TObject);
    procedure tombol_printdata_pinjamanClick(Sender: TObject);
    procedure QRDBText37Print(sender: TObject; var Value: String);
    procedure QRDBText10Print(sender: TObject; var Value: String);
    procedure QRDBText31Print(sender: TObject; var Value: String);
    procedure QRDBText16Print(sender: TObject; var Value: String);
  private
    function CekInputKosongAnggota: Boolean;
    function CekInputKosongPetugasKoperasi: Boolean;
    function CekInputKosongSimpananKoperasi: Boolean;
	function CekInputKosongAngsuran: Boolean;
	function CekInputKosongDetailAngsuran: Boolean;
	function CekInputKosongKategoriPinjaman: Boolean;
    function CekInputPinjamanKoperasi: Boolean;

  public
    function FiturEditKodeAnggota(const kodeLama, kodeBaru: string): Boolean;
    function FiturEditKodeAngsuran(const kodeLama, kodeBaru: string): Boolean;
    function FiturEditKodePetugasKoperasi(const kodeLama, kodeBaru: string): Boolean;
    function FiturEditKodeSimpanan(const kodeLama, kodeBaru: string): Boolean;
	function FiturEditKodeKategoriPinjaman(const kodeLama, kodeBaru: string): Boolean;
	function FiturEditKodePinjaman(const kodeLama, kodeBaru: string): Boolean;
    function CekRelasiAngsuran(const AIDAnggota: string): Boolean;
	function CekRelasiPinjaman(const AIDAnggota: string): Boolean;
	function CekRelasiSimpanan(const AIDAnggota: string): Boolean;
    function CekDuplikasiKodeAnggota(const kode: string): Boolean;
    function CekDuplikasiKodePetugasKoperasi(const kode: string): Boolean;
    function CekDuplikasiKodeSimpanan(const kode: string): Boolean;
    function CekDuplikasiKodeAngsuran(const kode: string): Boolean;
	function CekDuplikasiKodeKategoriPinjaman(const kode: string): Boolean;
	//function CekDuplikasiKodePinjaman(const kode: string): Boolean;
	//function CekDuplikasiID(const NamaTabel, NamaField, NilaiID: string): Boolean;
    function CekAnggotaAda(const Kode: string): Boolean;
    function CekPetugasKoperasiAda(const Kode: string): Boolean;
    function CekSimpanan(const Kode: string): Boolean;
    function CekAngsuran(const Kode: string): Boolean;
	function CekDetailKategoriPinjaman(const Kode: string): Boolean;
	function CekDetailPinjaman(const Kode: string): Boolean;
    function AdaPerubahanAnggota: Boolean;
    function AdaPerubahanPetugasKoperasi: Boolean;
    function AdaPerubahanSimpananKoperasi: Boolean;
    function AdaPerubahanAngsuranKoperasi: Boolean;
    function AdaPerubahanDetailAngsuranKoperasi: Boolean;
	function AdaPerubahanKategoriPinjamanKoperasi: Boolean;
	function AdaPerubahanPinjamanKoperasi: Boolean;
    function CekTanggalLahir(Picker: TDateTimePicker; const Pesan: string): Boolean;
    function GetSelectedIDAnggota: string;
    function GetSelectedIDAnggotaSimpanan: string;
    function GetSelectedIDAnggotaAngsuran: string;
    function GetSelectedIDAngsuranDetail: string;
    function GetSelectedIDDetailAngsuran: Integer;
    function KategoriIDSudahAda(const AID: string; const AIDKecuali: string = ''): Boolean;
    function RelasiAnggotaBerubah(const IDLama, IDBaru: string): Boolean;
    function RelasiPetugasSedangDipakai(const IDPetugas: string): Boolean;
    function RelasiAnggotaSimpananBerubah(const IDLama, IDBaru: string): Boolean;
    function RelasiAnggotaAngsuranBerubah(const IDLama, IDBaru: string): Boolean;
    function RelasiDetailAngsuranBerubah(const IDLama, IDBaru: string): Boolean;
	//function DetailAngsuranDipakai(IDDetail: Integer): Boolean;
	function AngsuranPunyaDetail(const AIDAngsuran: string): Boolean;
	function AngsuranDipakaiDetail(const AIDAngsuran: string): Boolean;
    function AnggotaSudahDipakaiSimpananLain(const IDAnggota, IDSimpananSekarang: string): Boolean;
	function GetIDDetailAngsuranByIDAngsuran(const AIDAngsuran: string): string;
	function CekRelasiAngsuranDipakai(const IDAngsuran, IDPinjamanLama: string): Boolean;
	procedure IsiKodeDetailAngsuranKeCombo(const AIDAngsuran: string);
	function AnggotaDipakaiAngsuranLain(const AIDAnggota, AIDAngsuranLama: string): Boolean;
	function GetIDDetailByAngsuranID(const AIDAngsuran: string): string;
	function KategoriDipakaiPinjaman(const AIDKategori: string): Boolean;
	function FormatIDDetailAngsuran(const AID: Integer): string;
    function KlasifikasiPerubahanPetugas(IDBerubah, DataBerubah, RelasiBerubah: Boolean): TJenisPerubahanPetugas;
    function KlasifikasiPerubahanSimpanan(IDBerubah, DataBerubah, RelasiBerubah: Boolean): TJenisPerubahanSimpanan;
    function KlasifikasiPerubahanAngsuran(IDBerubah, DataBerubah, RelasiBerubah: Boolean): TJenisPerubahanAngsuran;
    function KlasifikasiPerubahanDetailAngsuran(IDBerubah, DataBerubah, RelasiBerubah: Boolean): TJenisPerubahanDetailAngsuran;
	function KlasifikasiPerubahanKategori(IDBerubah, NamaBerubah: Boolean): TJenisPerubahanKategori;
    function PesanHasilEditPetugas(Jenis: TJenisPerubahanPetugas): string;
    function PesanHasilEditSimpanan(Jenis: TJenisPerubahanSimpanan): string;
    function PesanHasilEditAngsuran(Jenis: TJenisPerubahanAngsuran): string;
    function PesanHasilEditDetailAngsuran(Jenis: TJenisPerubahanDetailAngsuran): string;
	function PesanHasilEditKategori(Jenis: TJenisPerubahanKategori): string;
    function AnggotaSudahDipakaiPetugasLain(const IDAnggota, IDPetugasSekarang:string): Boolean;
	function DetailAngsuranAda(const AIDDetail: Integer): Boolean;
	function CekDuplikasiIDPinjaman(const IDPinjaman, IDLama: string): Boolean;
	function CekRelasiAnggotaDipakai(const IDAnggota, IDPinjamanLama: string): Boolean;
	function NamaPinjamanSudahDipakai(const ANama: string; const AIDKecuali: string = ''): Boolean;
	function AnggotaMasihDipakai(const AIDAnggota: string): Boolean;
	function CekRelasiAngsuranKePinjaman(const AIDAngsuran: string): Boolean;
	function CekRelasiDetailAngsuranKeAngsuran(const AIDDetailAngsuran: string): Boolean;
	function DetailAngsuranDuplikat(const AIDAngsuran, ABesaran, AIDDetailKecuali: string): Boolean;
	function CekAngsuranDipakaiDetail(const AIDAngsuran: string): Boolean;
	function CekRelasiPetugasAnggota(const AIDAnggota: string): Boolean;
	function CekRelasiDetailAngsuran(const AIDAnggota: string): Boolean;
	function HelperGetIDAngsuranAktif: string;
	function GetSelectedIDAnggotaPinjaman: string;
	procedure LoadBesaranAngsuran(const AIDAngsuran: string);
    procedure UpdateWelcomeMessage;
	procedure ComboDetailAngsuranEnter(Sender: TObject);
    procedure RefreshGridAnggota;
    procedure RefreshGridPetugasKoperasi;
    procedure RefreshGridSimpanan;
    procedure RefreshGridAngsuran;
    procedure RefreshGridDetailAngsuran;
	procedure RefreshGridKategoriPinjaman;
	procedure RefreshGridPinjaman;
    procedure ClearFieldsSimpanan;
    procedure ClearFieldsAngsuran;
    procedure ClearFieldsDetailAngsuran;
	procedure ClearFieldsKategoriPinjaman;
	procedure ClearFieldsPinjaman;
    //procedure RefreshAnggotaDanGrid;
    //procedure AutoFitDBGridColumns(AGrid: TDBGrid);
    procedure TampilSemuaAnggota;
    procedure TampilSemuaPetugasKoperasi;
    procedure TampilSemuaSimpanan;
    procedure TampilSemuaAngsuran;
    procedure TampilSemuaDetailAngsuran;
	procedure TampilSemuaDetailKategoriPinjaman;
	procedure TampilSemuaDetailPinjaman;
    procedure UpdateUXStateAnggota;
    procedure UpdateUXStatePetugasKoperasi;
    procedure UpdateUXStateSimpanan;
    procedure UpdateUXStateAngsuran;
    procedure UpdateUXStateDetailAngsuran;
	procedure UpdateUXStateKategoriPinjaman;
	procedure UpdateUXStatePinjaman;
    procedure TampilCariAnggota(const Kode: string);
    procedure TampilCariPetugasKoperasi(const Kode: string);
    procedure TampilCariSimpanan(const Kode: string);
    procedure TampilCariAngsuran(const Kode: string);
    procedure TampilCariDetailAngsuran(const Kode: string);
	procedure TampilCariDetailKategoriPinjaman(const Kode: string);
	procedure TampilCariKategoriPinjaman(const Kode: string);
    procedure SetFormReadonlyAnggota(Value: Boolean);
    procedure SetFormReadonlyPetugasKoperasi(Value: Boolean);
    procedure SetFormReadonlySimpanan(Value: Boolean);
    procedure SetFormReadonlyAngsuran(Value: Boolean);
    procedure SetFormReadonlyDetailAngsuran(Value: Boolean);
	procedure SetFormReadonlyKategoriPinjaman(Value: Boolean);
	procedure SetFormReadonlyPinjaman(Value: Boolean);
    procedure LoadComboAnggota;
    procedure LoadComboAnggotaSimpanan;
    procedure LoadComboAnggotaAngsuran;
    procedure LoadComboAngsuranDetail;
    procedure LoadComboDetailAngsuran;
	procedure LoadComboNamaKategoriPinjaman;
	procedure LoadComboAngsuran;
    procedure SetComboAnggotaByID(const AID: string);
    procedure SetComboAnggotaSimpananByID(const AID: string);
    procedure SetComboAnggotaAngsuranByID(const AID: string);
    procedure SetComboAngsuranDetailByID(const AID: string);
    procedure SetComboDetailAngsuranByID(const AID: string);
	procedure SetComboAngsuranByID(const AID: string);
	procedure SyncAngsuranKeDetailFromGrid;
	procedure LockAngsuranDetailSaatEdit;
	procedure HelperDetailAngsuran_SetComboByGrid(const AIDAngsuran: string; const AKunci: Boolean);
	procedure SyncDetailAngsuranFromGrid;
	procedure LoadComboAnggotaPinjaman;
	procedure LoadComboAngsuranPinjaman;
	procedure SetDatePicker(Picker: TDateTimePicker; Field: TField);
	procedure SyncKategoriPinjamanSetelahHapus(const ANamaPinjaman: string);
	procedure HelperLoadComboAngsuran;
	procedure HelperSetComboAngsuranByID(const AIDAngsuran: string);
	procedure HelperLockComboAngsuran(const ALock: Boolean);
	procedure HelperLoadBesaranAngsuran(const AIDAngsuran: string);
	procedure HelperInitEditDetailAngsuran;
	procedure SetComboAnggotaPinjamanByID(const AID: string);
  end;

var
  Form2: TForm2;
  pesan_index: Integer;
  daftar_pesan: array[0..6] of string;
  mode: string;
  ModeView: TModeView;
  Q: TADOQuery;
  QTemp: TADOQuery;
  jml: Integer;
  kodeAnggotaLama: string;
  IDAnggotaLama: string;
  IDDetail: Integer;

  DataLamaAnggota: record
    kode, nama, alamat, tmp_lahir, jk, status, telp, ket: string;
    tglAda: Boolean;
    tgl: TDateTime;
  end;

  BookmarkPetugas: TBookmarkStr;
  KodePetugasLama: string;

  DataLamaPetugas: record
    kode, nama, alamat, telp, tmp_lahir, ket: string;
    tglAda: Boolean;
    tgl: TDateTime;
  end;
  
  BookmarkSimpanan: TBookmarkStr;
  KodeSimpananLama: string;

  DataLamaSimpanan: record
    id, kode, nama, besarsimpan, ket: string;
    tglAda: Boolean;
    tgl: TDateTime;
  end;
  
  BookmarkAngsuran: TBookmarkStr;
  KodeAngsuranLama: string;

  DataLamaAngsuran: record
    kode           : string;
    urutanangsur   : string;
    besarangsur    : string;
    ket            : string;
    idAnggota      : string;   // <<< WAJIB ADA
    tglAda         : Boolean;
    tgl            : TDateTime;
  end;

  DataBaruAngsuran: record
    kode           : string;
    urutanangsur   : string;
    besarangsur    : string;
    ket            : string;
    idAnggota      : string;
    tglAda         : Boolean;
    tgl            : TDateTime;
  end;
  
  BookmarkDetailAngsuran: TBookmarkStr;
  KodeDetailAngsuranLama: Integer;
  IDAngsuranEdit : string;

  DataLamaDetailAngsuran: record
    idAngsuran, besarangsur, ket: string;
    tglAda: Boolean;
    tgl: TDateTime;
  end;

  BookmarkKategoriPinjaman: TBookmarkStr;
  KodeDetailKategoriPinjamanLama: string;
  IDKategoriLama: string;
  NamaKategoriLama: string;

  DataLamaKategoriPinjaman: record
    id: string;
  end;

  BookmarkPinjaman: TBookmarkStr;
  KodePinjamanLama: string;

  DataLamaPinjaman: record
  idAnggota   : string;
  idAngsuran  : string;
  id          : string;
  nama        : string;
  besarpinjam : string;
  ket         : string;

  tglPengajuanAda   : Boolean;
  tglPengajuan      : TDateTime;

  tglPenyerahanAda : Boolean;
  tglPenyerahan    : TDateTime;

  tglHitungAda     : Boolean;
  tglHitung        : TDateTime;

  tglPelunasanAda  : Boolean;
  tglPelunasan     : TDateTime;
end;


const
  NamaHari: array[1..7] of string =
    ('Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu');

  NamaBulan: array[1..12] of string =
    ('Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
     'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember');

implementation
uses Syntax_RancanganForm, Syntax_koneksi_databae, uDbHelper, DateUtils;

{$R *.dfm}

function FormatTanggal(const Tgl: TDateTime): string;
begin
  Result := FormatDateTime('yyyy-mm-dd', Tgl);
end;

procedure TForm2.UpdateWelcomeMessage;
begin
  daftar_pesan[0] := 'Selamat datang ' + LoggedUser + ' di sistem manajemen Koperasi Samudra Biru';
  pesan_index := 0;
  teks_info.Caption := daftar_pesan[pesan_index];
  panel_user.Caption := 'Halo, ' + LoggedUser;
end;


procedure TForm2.Timer1Timer(Sender: TObject);
var
  Y, M, D: Word;
  HariIndex: Integer;
begin
  DecodeDate(Date, Y, M, D);           // Y=year, M=month, D=day
  HariIndex := DayOfWeek(Date);        // 1 = Minggu

  Panel4.Caption := Format('%s, %.2d %s %d | %s WIB',
    [ NamaHari[HariIndex],
      D,
      NamaBulan[M],
      Y,
      FormatDateTime('hh:nn:ss', Time)
    ]);
end;

procedure TForm2.Timer2Timer(Sender: TObject);
begin
  teks_info.Left := teks_info.Left -2;

  if teks_info.Left + teks_info.Width < 0 then
  begin
    pesan_index := (pesan_index + 1) mod Length(daftar_pesan);
    teks_info.Caption := daftar_pesan[pesan_index];
    teks_info.Left := Form2.Width;
  end;
end;

procedure TForm2.FormCreate(Sender: TObject);
begin
  InitKoneksi;

  //Sembunyikan Cetakan PrintData
  GroupBox_Print_Anggota.Visible := False;
  GroupBox_Petugas.Visible := False;
  GroupBox_Simpanan.Visible := False;
  GroupBox_Angsuran.Visible := False;
  GroupBox_Detail_Angsuran.Visible := False;
  GroupBox_Kategori_Pinjaman.Visible := False;
  GroupBox_Pinjaman.Visible := False;

  // pastikan ADOQuery terkoneksi
  ADO_Tabel_Anggota.Connection := ADOConnGlobal;
  ADO_Tabel_PetugasKoperasi.Connection := ADOConnGlobal;
  ADO_Tabel_Simpanan.Connection := ADOConnGlobal;
  ADO_Tabel_Angsuran.Connection := ADOConnGlobal;
  ADO_Tabel_Detail_Angsuran.Connection := ADOConnGlobal;
  ADO_Tabel_Kategori_Pinjaman.Connection := ADOConnGlobal;
  ADO_Tabel_Pinjaman.Connection := ADOConnGlobal;

  // buat QTemp
  QTemp := TADOQuery.Create(Self);
  QTemp.Connection := ADOConnGlobal;

  //Daftar Pesan Running Teks
  daftar_pesan[1] := 'Salah satu fungsi manajemen koperasi adalah memastikan fungsionalitas keuangan tetap prima dan bersahabat.';
  daftar_pesan[2] := 'Dalam keuangan koperasi, pencatatan adalah salah satu fungsi utama dan paling penting dalam sistem koperasi yang sehat.';
  daftar_pesan[3] := 'Jika koperasi mengalami cacat transaksi, keuangan buruk atau skema data yang tidak jelas maka dipastikan koperasi tak akan berkembang dan bisa mengakibatkan kerugian besar.';
  daftar_pesan[4] := 'Pastikan setiap petugas yang beroperasi melakukan backup data secara rutin mencegah terjadinya loss-data atau kehilangan data akibat kelalaian, faktor sistem atau anomali data.';
  daftar_pesan[5] := 'Sistem manajemen koperasi ini sedang dalam pengembangan lebih lanjut, jika menemukan bug atau kesalahan sistem silahkan konfirmasi kepada Developer';
  daftar_pesan[6] := 'Salam sehat, tetap semangat, dan selalu sukses dalam bekerja!';

  //Isian ComboBox Tabel Anggota
  pilih_jeniskelamin_anggota.Items.Clear;
  pilih_jeniskelamin_anggota.Items.Add('None');
  pilih_jeniskelamin_anggota.Items.Add('Laki-Laki');
  pilih_jeniskelamin_anggota.Items.Add('Perempuan');

  pilih_status_anggota.Items.Clear;
  pilih_status_anggota.Items.Add('None');
  pilih_status_anggota.Items.Add('Aktif');
  pilih_status_anggota.Items.Add('Pasif');
  pilih_status_anggota.Items.Add('Non-Aktif');
end;

function TForm2.CekTanggalLahir(Picker: TDateTimePicker; const Pesan: string): Boolean;
begin
  Result := False;

  if not Picker.Checked then
  begin
    ShowMessage(Pesan);
    Picker.SetFocus;
    Result := True;
  end;
end;

//===================================
//Fitur Kalender Tanggal
//===================================
//Anggota
procedure TForm2.kalender_tanggal_lahir_anggotaCloseUp(Sender: TObject);
begin
  kalender_tanggal_lahir_anggota.Checked := True;
  kalender_tanggal_lahir_anggota.Format := 'dd/MM/yyyy';
end;
//Petugas
procedure TForm2.kalender_tanggal_lahir_petugasCloseUp(Sender: TObject);
begin
  kalender_tanggal_lahir_petugas.Checked := True;
  kalender_tanggal_lahir_petugas.Format := 'dd/MM/yyyy';
end;
//Simpanan
procedure TForm2.kalender_tanggal_simpananCloseUp(Sender: TObject);
begin
  kalender_tanggal_simpanan.Checked := True;
  kalender_tanggal_simpanan.Format := 'dd/MM/yyyy';
end;
//Angsuran
procedure TForm2.kalender_tanggal_pembayaranCloseUp(Sender: TObject);
begin
  kalender_tanggal_pembayaran.Checked := True;
  kalender_tanggal_pembayaran.Format := 'dd/MM/yyyy';
end;
//DetailAngsuran
procedure TForm2.kalender_jatuhtempoCloseUp(Sender: TObject);
begin
  kalender_jatuhtempo.Checked := True;
  kalender_jatuhtempo.Format := 'dd/MM/yyyy';
end;
//Pinjaman
procedure TForm2.kalender_tanggal_pengajuanCloseUp(Sender: TObject);
begin
  kalender_tanggal_pengajuan.Checked := True;
  kalender_tanggal_pengajuan.Format := 'dd/MM/yyyy';
end;

procedure TForm2.kaleneder_tanggal_penyerahan_pinjamanCloseUp(
  Sender: TObject);
begin
  kaleneder_tanggal_penyerahan_pinjaman.Checked := True;
  kaleneder_tanggal_penyerahan_pinjaman.Format := 'dd/MM/yyyy';
end;

procedure TForm2.kalender_tanggal_pinjaman_dihitungCloseUp(
  Sender: TObject);
begin
  kalender_tanggal_pinjaman_dihitung.Checked := True;
  kalender_tanggal_pinjaman_dihitung.Format := 'dd/MM/yyyy';
end;

procedure TForm2.kalender_tanggal_pelunasanCloseUp(Sender: TObject);
begin
  kalender_tanggal_pelunasan.Checked := True;
  kalender_tanggal_pelunasan.Format := 'dd/MM/yyyy';
end;

//Plugin
procedure TForm2.SetDatePicker(
  Picker: TDateTimePicker;
  Field: TField
);
begin
  if not Field.IsNull then
  begin
    Picker.Checked := True;
    Picker.Format  := 'dd/MM/yyyy';
    Picker.Date    := Field.AsDateTime;
  end
  else
  begin
    Picker.Checked := False;
    Picker.Format  := ' ';
  end;
end;
//=========Batas Eksekusi============

//===================================
//Fitur Cegah Kirim Data Kosong
//===================================
//Anggota
function TForm2.CekInputKosongAnggota: Boolean;
begin
  Result := False;

  if Trim(isi_kode_anggota.Text) = '' then
  begin
    ShowMessage('Kode anggota harus diisi!');
    isi_kode_anggota.SetFocus;
    Result := True;
    Exit;
  end;

  if Trim(isi_nama_lengkap_anggota.Text) = '' then
  begin
    ShowMessage('Nama lengkap harus diisi!');
    isi_nama_lengkap_anggota.SetFocus;
    Result := True;
    Exit;
  end;

  if Trim(isi_alamat_anggota.Text) = '' then
  begin
    ShowMessage('Alamat harus diisi!');
    isi_alamat_anggota.SetFocus;
    Result := True;
    Exit;
  end;

  if Trim(isi_tempat_lahir_anggota.Text) = '' then
  begin
    ShowMessage('Tempat lahir harus diisi!');
    isi_tempat_lahir_anggota.SetFocus;
    Result := True;
    Exit;
  end;

  if CekTanggalLahir(kalender_tanggal_lahir_anggota,
     'Tanggal lahir anggota harus diisi!') then
  begin
    Result := True;
    Exit;
  end;

  if Trim(pilih_jeniskelamin_anggota.Text) = '' then
  begin
    ShowMessage('Pilih jenis kelamin!');
    pilih_jeniskelamin_anggota.SetFocus;
    Result := True;
    Exit;
  end;

  if Trim(pilih_status_anggota.Text) = '' then
  begin
    ShowMessage('Pilih status!');
    pilih_status_anggota.SetFocus;
    Result := True;
    Exit;
  end;

  if Trim(isi_nomor_telepon_anggota.Text) = '' then
  begin
    ShowMessage('Nomor telepon harus diisi!');
    isi_nomor_telepon_anggota.SetFocus;
    Result := True;
    Exit;
  end;

  // jika semua OK -> Result tetap False
end;

//Petugas
function TForm2.CekInputKosongPetugasKoperasi: Boolean;
begin
  Result := False;

  if Trim(isi_kode_petugas_koperasi.Text) = '' then
  begin
    ShowMessage('Kode Petugas harus diisi!');
    isi_kode_petugas_koperasi.SetFocus;
    Result := True;
    Exit;
  end;

  if Trim(isi_nama_petugas.Text) = '' then
  begin
    ShowMessage('Nama petugas harus diisi!');
    isi_nama_petugas.SetFocus;
    Result := True;
    Exit;
  end;

  if Trim(isi_alamat_petugas.Text) = '' then
  begin
    ShowMessage('Alamat harus diisi!');
    isi_alamat_petugas.SetFocus;
    Result := True;
    Exit;
  end;
  
  if Trim(isi_nomor_telepon_petugas.Text) = '' then
  begin
     ShowMessage('Isi nomor telepon petugas!');
	 isi_nomor_telepon_petugas.SetFocus;
	 Result := True;
	 Exit;
  end;

  if Trim(isi_tempat_lahir_petugas.Text) = '' then
  begin
    ShowMessage('Tempat lahir harus diisi!');
    isi_tempat_lahir_petugas.SetFocus;
    Result := True;
    Exit;
  end;

  if CekTanggalLahir(kalender_tanggal_lahir_petugas,
     'Tanggal lahir petugas harus diisi!') then
  begin
    Result := True;
    Exit;
  end;
end;

//Simpanan
function TForm2.CekInputKosongSimpananKoperasi: Boolean;
begin
  Result := False;

  if Trim(isi_kode_simpanan.Text) = '' then
  begin
    ShowMessage('Kode Simpanan harus diisi!');
    isi_kode_simpanan.SetFocus;
    Result := True;
    Exit;
  end;

  if Trim(isi_nama_simpanan.Text) = '' then
  begin
    ShowMessage('Nama Simpanan harus diisi!');
    isi_nama_simpanan.SetFocus;
    Result := True;
    Exit;
  end;
  
  if Trim(pilih_kode_anggota_simpanan.Text) = '' then
  begin
    ShowMessage('Pilih Kode Anggota!');
	pilih_kode_anggota_simpanan.SetFocus;
	Result := True;
	Exit;
  end;

  if CekTanggalLahir(kalender_tanggal_simpanan,
     'Tanggal simpanan harus diisi!') then
  begin
    Result := True;
    Exit;
  end;

  if Trim(isi_besaran_simpanan.Text) = '' then
  begin
    ShowMessage('Besaran simpanan harus diisi!');
    isi_besaran_simpanan.SetFocus;
    Result := True;
    Exit;
  end;
  
end;

//Angsuran
function TForm2.CekInputKosongAngsuran: Boolean;
begin
  Result := False;

  if Trim(isi_kode_angsuran.Text) = '' then
  begin
    ShowMessage('Kode Angsuran harus diisi!');
    isi_kode_angsuran.SetFocus;
    Result := True;
    Exit;
  end;
  
  if Trim(pilih_kode_anggota_angsuran.Text) = '' then
  begin
    ShowMessage('Pilih kode anggota!');
	pilih_kode_anggota_angsuran.SetFocus;
	Result := True;
	Exit;
  end;

  if CekTanggalLahir(kalender_tanggal_pembayaran,
     'Tanggal Pembayaran harus diisi!') then
  begin
    Result := True;
    Exit;
  end;

  if Trim(isi_urutan_angsuran.Text) = '' then
  begin
    ShowMessage('Urutan angsuran harus jelas terisi!');
    isi_urutan_angsuran.SetFocus;
    Result := True;
    Exit;
  end;
  
  if Trim(isi_besaran_angsuran.Text) = '' then
  begin
    ShowMessage('Besaran angsuran harus jelas terisi!');
    isi_besaran_angsuran.SetFocus;
    Result := True;
    Exit;
  end;
end;

//DetailAngsuran
function TForm2.CekInputKosongDetailAngsuran: Boolean;
begin
  Result := False;

  if Trim(pilih_kode_angsuran.Text) = '' then
  begin
    ShowMessage('Pilih Kode Angsuran!');
    pilih_kode_angsuran.SetFocus;
    Result := True;
    Exit;
  end;
  
  if CekTanggalLahir(kalender_jatuhtempo,
     'Tanggal jatuh tempo harus terisi!') then
  begin
    Result := True;
    Exit;
  end;
  
  if Trim(pilih_besaran_angsuran.Text) = '' then
  begin
    ShowMessage('Pilih besaran angsuran!');
	pilih_besaran_angsuran.SetFocus;
	Result := True;
	Exit;
  end;

end;

//KategoriPinjaman
function TForm2.CekInputKosongKategoriPinjaman: Boolean;
begin
  Result := False;

  if Trim(isi_kode_kategori_pinjaman.Text) = '' then
  begin
    ShowMessage('Kode Kategori Pinjaman harus diisi!');
    isi_kode_kategori_pinjaman.SetFocus;
    Result := True;
    Exit;
  end;
  
  if Trim(isi_kode_namapinjaman.Text) = '' then
  begin 
    ShowMessage('Pilih Nama Pinjaman!');
	isi_kode_namapinjaman.SetFocus;
	Result := True;
	Exit;
  end;
end;

//Pinjaman
function TForm2.CekInputPinjamanKoperasi: Boolean;
begin
  Result := False;

  if Trim(isi_kode_pinjaman.Text) = '' then
  begin
    ShowMessage('Kode Pinjaman harus diisi!');
    isi_kode_pinjaman.SetFocus;
    Result := True;
    Exit;
  end;

  if Trim(isi_nama_pinjaman.Text) = '' then
  begin
    ShowMessage('Nama pinjaman harus diisi!');
    isi_nama_pinjaman.SetFocus;
    Result := True;
    Exit;
  end;

  if Trim(isi_besaran_pinjaman.Text) = '' then
  begin
    ShowMessage('Besaran harus jelas terisi!');
    isi_besaran_pinjaman.SetFocus;
    Result := True;
    Exit;
  end;

  if CekTanggalLahir(kalender_tanggal_pengajuan,
     'Tanggal pengajuan harus diisi!') then
  begin
    Result := True;
    Exit;
  end;
  
  if CekTanggalLahir(kaleneder_tanggal_penyerahan_pinjaman,
     'Tanggal penyerahan harus diisi!') then
  begin
    Result := True;
    Exit;
  end;
  
  if CekTanggalLahir(kalender_tanggal_pinjaman_dihitung,
     'Tanggal hitungan pinjaman harus diisi!') then
  begin
    Result := True;
    Exit;
  end;
  
  if CekTanggalLahir(kalender_tanggal_pelunasan,
     'Tanggal pelunasan harus diisi!') then
  begin
    Result := True;
    Exit;
  end;
end;


//=========Batas Eksekusi============

//========================================
// Cegah Simpan Data Tidak Berguna
//========================================
//Anggota
function TForm2.AdaPerubahanAnggota: Boolean;
begin
  Result :=
    (isi_kode_anggota.Text <> DataLamaAnggota.kode) or
    (isi_nama_lengkap_anggota.Text <> DataLamaAnggota.nama) or
    (isi_alamat_anggota.Text <> DataLamaAnggota.alamat) or
    (isi_tempat_lahir_anggota.Text <> DataLamaAnggota.tmp_lahir) or
    (pilih_jeniskelamin_anggota.Text <> DataLamaAnggota.jk) or
    (pilih_status_anggota.Text <> DataLamaAnggota.status) or
    (isi_nomor_telepon_anggota.Text <> DataLamaAnggota.telp) or
    (isi_keterangan_anggota.Text <> DataLamaAnggota.ket) or
    (kalender_tanggal_lahir_anggota.Checked <> DataLamaAnggota.tglAda) or
    (
      kalender_tanggal_lahir_anggota.Checked and
      (Trunc(kalender_tanggal_lahir_anggota.Date) <> Trunc(DataLamaAnggota.tgl))
    );
end;

//Petugas
function TForm2.AdaPerubahanPetugasKoperasi: Boolean;
begin
  Result :=
    (isi_kode_petugas_koperasi.Text <> DataLamaPetugas.kode) or
    (isi_nama_petugas.Text <> DataLamaPetugas.nama) or
    (isi_alamat_petugas.Text <> DataLamaPetugas.alamat) or
    (isi_tempat_lahir_petugas.Text <> DataLamaPetugas.tmp_lahir) or
    (isi_nomor_telepon_petugas.Text <> DataLamaPetugas.telp) or
    (keterangan_petugas.Text <> DataLamaPetugas.ket) or
    (kalender_tanggal_lahir_petugas.Checked <> DataLamaPetugas.tglAda) or
    (
      kalender_tanggal_lahir_petugas.Checked and
      (Trunc(kalender_tanggal_lahir_petugas.Date) <> Trunc(DataLamaPetugas.tgl))
    );
end;
//Simpanan
function TForm2.AdaPerubahanSimpananKoperasi: Boolean;
begin
  Result :=
    (isi_nama_simpanan.Text <> DataLamaSimpanan.nama) or
    (isi_besaran_simpanan.Text <> DataLamaSimpanan.besarsimpan) or
    (isi_keterangan_simpanan.Text <> DataLamaSimpanan.ket) or
    (kalender_tanggal_simpanan.Checked <> DataLamaSimpanan.tglAda) or
    (
      kalender_tanggal_simpanan.Checked and
      (Trunc(kalender_tanggal_simpanan.Date) <>
       Trunc(DataLamaSimpanan.tgl))
    );
end;

//Angsuran
function TForm2.AdaPerubahanAngsuranKoperasi: Boolean;
begin
  Result :=
    (isi_kode_angsuran.Text <> DataLamaAngsuran.kode) or
    (isi_besaran_angsuran.Text <> DataLamaAngsuran.besarangsur) or
	(isi_urutan_angsuran.Text <> DataLamaAngsuran.urutanangsur) or
    (isi_keterangan_angsuran.Text <> DataLamaAngsuran.ket) or
    (kalender_tanggal_pembayaran.Checked <> DataLamaAngsuran.tglAda) or
    (
      kalender_tanggal_pembayaran.Checked and
      (Trunc(kalender_tanggal_pembayaran.Date) <> Trunc(DataLamaAngsuran.tgl))
    );
end;
//Detail
function TForm2.AdaPerubahanDetailAngsuranKoperasi: Boolean;
begin
  Result :=
    (isi_keterangan_detailangsuran.Text <> DataLamaDetailAngsuran.ket) or
    (kalender_jatuhtempo.Checked <> DataLamaDetailAngsuran.tglAda) or
    (
      kalender_jatuhtempo.Checked and
      (Trunc(kalender_jatuhtempo.Date) <> Trunc(DataLamaDetailAngsuran.tgl))
    );
end;
//KategoriPinjaman
function TForm2.AdaPerubahanKategoriPinjamanKoperasi: Boolean;
begin
  Result :=
    (isi_kode_kategori_pinjaman.Text <> DataLamaKategoriPinjaman.id);
end;
//Pinjaman
function TForm2.AdaPerubahanPinjamanKoperasi: Boolean;
begin
  Result :=
    // ID & DATA TEKS
    (isi_kode_pinjaman.Text <> DataLamaPinjaman.id) or
    (isi_nama_pinjaman.Text <> DataLamaPinjaman.nama) or
    (isi_besaran_pinjaman.Text <> DataLamaPinjaman.besarpinjam) or
    (isi_keterangan_pinjaman.Text <> DataLamaPinjaman.ket) or

    // TANGGAL PENGAJUAN
    (kalender_tanggal_pengajuan.Checked <> DataLamaPinjaman.tglPengajuanAda) or
    (
      kalender_tanggal_pengajuan.Checked and
      (Trunc(kalender_tanggal_pengajuan.Date) <>
       Trunc(DataLamaPinjaman.tglPengajuan))
    ) or

    // TANGGAL PENYERAHAN
    (kaleneder_tanggal_penyerahan_pinjaman.Checked <>
     DataLamaPinjaman.tglPenyerahanAda) or
    (
      kaleneder_tanggal_penyerahan_pinjaman.Checked and
      (Trunc(kaleneder_tanggal_penyerahan_pinjaman.Date) <>
       Trunc(DataLamaPinjaman.tglPenyerahan))
    ) or

    // TANGGAL DIHITUNG
    (kalender_tanggal_pinjaman_dihitung.Checked <>
     DataLamaPinjaman.tglHitungAda) or
    (
      kalender_tanggal_pinjaman_dihitung.Checked and
      (Trunc(kalender_tanggal_pinjaman_dihitung.Date) <>
       Trunc(DataLamaPinjaman.tglHitung))
    ) or

    // TANGGAL PELUNASAN
    (kalender_tanggal_pelunasan.Checked <>
     DataLamaPinjaman.tglPelunasanAda) or
    (
      kalender_tanggal_pelunasan.Checked and
      (Trunc(kalender_tanggal_pelunasan.Date) <>
       Trunc(DataLamaPinjaman.tglPelunasan))
    );
end;




//=========Batas Eksekusi============

//===========================================
// Fitur Ubah ID Pada Tiap Tabel
//===========================================
//Anggota
function TForm2.FiturEditKodeAnggota(
  const kodeLama, kodeBaru: string): Boolean;
begin
  Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;

    // 1?? Cek ID baru duplikat
    Q.Close;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM anggota ' +
      'WHERE id_anggota = ' + SqlSafeStr(kodeBaru) +
      ' AND id_anggota <> ' + SqlSafeStr(kodeLama);
    Q.Open;

    if Q.FieldByName('jml').AsInteger > 0 then
    begin
      ShowMessage('ID Anggota sudah digunakan!');
      Exit;
    end;

    // 2?? Cek relasi (pakai ID lama)
    Q.Close;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM petugas_koperasi ' +
      'WHERE id_anggota = ' + SqlSafeStr(kodeLama);
    Q.Open;

    if Q.FieldByName('jml').AsInteger > 0 then
    begin
      ShowMessage('Data sedang digunakan oleh tabel petugas!');
      Exit;
    end;

    Result := True;
  finally
    Q.Free;
  end;
end;

//Petugas
function TForm2.FiturEditKodePetugasKoperasi(
  const kodeLama, kodeBaru: string): Boolean;
begin
  Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;

    // 1?? Cek ID baru duplikat
    Q.Close;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM petugas_koperasi ' +
      'WHERE id_petugas = ' + SqlSafeStr(kodeBaru) +
      ' AND id_petugas <> ' + SqlSafeStr(kodeLama);
    Q.Open;

    if Q.FieldByName('jml').AsInteger > 0 then
    begin
      ShowMessage('ID Anggota sudah digunakan!');
      Exit;
    end;

    Result := True;
  finally
    Q.Free;
  end;
end;

//Simpanan
function TForm2.FiturEditKodeSimpanan(
  const kodeLama, kodeBaru: string): Boolean;
begin
  Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;

    // 1?? Cek ID baru duplikat
    Q.Close;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM simpanan ' +
      'WHERE id_simpanan = ' + SqlSafeStr(kodeBaru) +
      ' AND id_simpanan <> ' + SqlSafeStr(kodeLama);
    Q.Open;

    if Q.FieldByName('jml').AsInteger > 0 then
    begin
      ShowMessage('ID Simpanan sudah digunakan!');
      Exit;
    end;

    Result := True;
  finally
    Q.Free;
  end;
end;

//Angsuran
function TForm2.FiturEditKodeAngsuran(
  const kodeLama, kodeBaru: string): Boolean;
begin
  Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;

    // 1?? Cek ID baru duplikat
    Q.Close;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM angsuran ' +
      'WHERE id_angsuran = ' + SqlSafeStr(kodeBaru) +
      ' AND id_angsuran <> ' + SqlSafeStr(kodeLama);
    Q.Open;

    if Q.FieldByName('jml').AsInteger > 0 then
    begin
      ShowMessage('ID Angsuran sudah digunakan!');
      Exit;
    end;

    Result := True;
  finally
    Q.Free;
  end;
end;

//DetailAngsuran
{
procedure TForm2.SinkronAngsuranKeDetail;
var
  IDAngsuran : string;
begin
  IDAngsuran := GetSelectedIDAngsuranDetail;

  if Trim(IDAngsuran) = '' then
  begin
    pilih_besaran_angsuran.ItemIndex := -1;
    Exit;
  end;

  QTemp.Close;
  QTemp.SQL.Clear;
  QTemp.SQL.Text :=
    'SELECT besaran_angsuran ' +
    'FROM angsuran ' +
    'WHERE id_angsuran=' + SqlSafeStr(IDAngsuran);
  QTemp.Open;

  if not QTemp.Eof then
  begin
    // karena field di detail_angsuran adalah VARCHAR
    pilih_besaran_angsuran.Text :=
      QTemp.FieldByName('besaran_angsuran').AsString;

    // kunci: ini turunan dari angsuran
    pilih_besaran_angsuran.Enabled := False;
  end
  else
  begin
    pilih_besaran_angsuran.ItemIndex := -1;
  end;
end;
}

procedure TForm2.LoadBesaranAngsuran(const AIDAngsuran: string);
begin
  pilih_besaran_angsuran.Clear;

  if AIDAngsuran = '' then Exit;

  ADO_Tabel_Detail_Angsuran.Close;
  ADO_Tabel_Detail_Angsuran.SQL.Text :=
    'SELECT besaran_angsuran ' +
    'FROM angsuran ' +
    'WHERE id_angsuran=' + SqlSafeStr(AIDAngsuran);

  ADO_Tabel_Detail_Angsuran.Open;

  while not ADO_Tabel_Detail_Angsuran.Eof do
  begin
    pilih_besaran_angsuran.Items.Add(
      ADO_Tabel_Detail_Angsuran.FieldByName('besaran_angsuran').AsString
    );
    ADO_Tabel_Detail_Angsuran.Next;
  end;

  // auto pilih item pertama (mode tambah / edit sama saja)
  if pilih_besaran_angsuran.Items.Count > 0 then
    pilih_besaran_angsuran.ItemIndex := 0;
end;


//KategoriPinjaman
function TForm2.FiturEditKodeKategoriPinjaman(
  const kodeLama, kodeBaru: string): Boolean;
begin
  Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;

    // 1?? Cek ID baru duplikat
    Q.Close;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM kategori_pinjaman ' +
      'WHERE id_kategori_pinjaman = ' + SqlSafeStr(kodeBaru) +
      ' AND id_kategori_pinjaman <> ' + SqlSafeStr(kodeLama);
    Q.Open;

    if Q.FieldByName('jml').AsInteger > 0 then
    begin
      ShowMessage('ID Kategori Pinjaman sudah digunakan!');
      Exit;
    end;

    Result := True;
  finally
    Q.Free;
  end;
end;

//Pinjaman
function TForm2.FiturEditKodePinjaman(
  const kodeLama, kodeBaru: string): Boolean;
begin
  Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;

    // 1?? Cek ID baru duplikat
    Q.Close;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM pinjaman ' +
      'WHERE id_pinjaman = ' + SqlSafeStr(kodeBaru) +
      ' AND id_pinjaman <> ' + SqlSafeStr(kodeLama);
    Q.Open;

    if Q.FieldByName('jml').AsInteger > 0 then
    begin
      ShowMessage('ID Pinjaman sudah digunakan!');
      Exit;
    end;

    Result := True;
  finally
    Q.Free;
  end;
end;


//=========Batas Eksekusi============

//=======================================
// Cegah Data Tabel Terhapus Saat Relasi
//=======================================
//Anggota
function TForm2.CekRelasiPetugasAnggota(const AIDAnggota: string): Boolean;
var
  Q: TADOQuery;
begin
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT 1 FROM petugas_koperasi ' +
      'WHERE id_anggota = ' + SqlSafeStr(AIDAnggota);
    Q.Open;

    Result := not Q.IsEmpty;
  finally
    Q.Free;
  end;
end;
{
function TForm2.CekRelasiAnggota(const KodeAnggota: string): Boolean;
var
  Q: TADOQuery;
begin
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM petugas_koperasi ' +
      'WHERE id_anggota = ' + SqlSafeStr(KodeAnggota);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;
}

//Simpanan
function TForm2.CekRelasiSimpanan(const AIDAnggota: string): Boolean;
var
  Q: TADOQuery;
begin
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT 1 FROM simpanan ' +
      'WHERE id_anggota = ' + SqlSafeStr(AIDAnggota);
    Q.Open;

    Result := not Q.IsEmpty;
  finally
    Q.Free;
  end;
end;



//Angsuran
function TForm2.CekRelasiAngsuran(const AIDAnggota: string): Boolean;
var
  Q: TADOQuery;
begin
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT 1 FROM angsuran ' +
      'WHERE id_anggota = ' + SqlSafeStr(AIDAnggota);
    Q.Open;

    Result := not Q.IsEmpty;
  finally
    Q.Free;
  end;
end;


//DetailAngsuran
function TForm2.CekRelasiDetailAngsuran(const AIDAnggota: string): Boolean;
var
  Q: TADOQuery;
begin
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT 1 FROM detail_angsuran da ' +
      'JOIN angsuran a ON da.id_angsuran = a.id_angsuran ' +
      'WHERE a.id_anggota = ' + SqlSafeStr(AIDAnggota);
    Q.Open;

    Result := not Q.IsEmpty;
  finally
    Q.Free;
  end;
end;



//Pinjaman
function TForm2.CekRelasiPinjaman(const AIDAnggota: string): Boolean;
var
  Q: TADOQuery;
begin
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT 1 FROM pinjaman ' +
      'WHERE id_anggota = ' + SqlSafeStr(AIDAnggota);
    Q.Open;

    Result := not Q.IsEmpty;
  finally
    Q.Free;
  end;
end;




//PluginAnggota
function TForm2.AnggotaMasihDipakai(const AIDAnggota: string): Boolean;
begin
  Result :=
    CekRelasiPetugasAnggota(AIDAnggota) or
    CekRelasiSimpanan(AIDAnggota) or
    CekRelasiAngsuran(AIDAnggota) or
    CekRelasiDetailAngsuran(AIDAnggota) or
    CekRelasiPinjaman(AIDAnggota);
end;


//AngsuranCek
function TForm2.CekRelasiAngsuranKePinjaman(
  const AIDAngsuran: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT 1 FROM pinjaman ' +
      'WHERE id_angsuran = ' + SqlSafeStr(AIDAngsuran);
    Q.Open;

    Result := not Q.IsEmpty;
  finally
    Q.Free;
  end;
end;

//DetailAngsuranCek
function TForm2.CekRelasiDetailAngsuranKeAngsuran(
  const AIDDetailAngsuran: string
): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT 1 FROM detail_angsuran ' +
      'WHERE id_detail_angsuran = ' + SqlSafeStr(AIDDetailAngsuran) +
      ' AND id_angsuran IS NOT NULL';
    Q.Open;

    Result := not Q.IsEmpty;
  finally
    Q.Free;
  end;
end;

function TForm2.AngsuranDipakaiDetail(const AIDAngsuran: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT 1 FROM detail_angsuran ' +
      'WHERE id_angsuran = ' + SqlSafeStr(AIDAngsuran);
    Q.Open;

    Result := not Q.IsEmpty;
  finally
    Q.Free;
  end;
end;


//CekDetailAngsuranKeAngsuran
function TForm2.DetailAngsuranDuplikat(const AIDAngsuran, ABesaran, AIDDetailKecuali: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT 1 FROM detail_angsuran ' +
      'WHERE id_angsuran=' + SqlSafeStr(AIDAngsuran) +
      ' AND besaran_angsuran=' + SqlSafeStr(ABesaran) +
      ' AND id_detail_angsuran <> ' + SqlSafeStr(AIDDetailKecuali);
    Q.Open;

    Result := not Q.IsEmpty;
  finally
    Q.Free;
  end;
end;

function TForm2.CekAngsuranDipakaiDetail(const AIDAngsuran: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT 1 FROM detail_angsuran ' +
      'WHERE id_angsuran = ' + SqlSafeStr(AIDAngsuran);
    Q.Open;

    Result := not Q.IsEmpty;
  finally
    Q.Free;
  end;
end;




//=======================================
// Cegah ID Ganda
//=======================================
//Anggota
function TForm2.CekDuplikasiKodeAnggota(const kode: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM anggota ' +
      'WHERE id_anggota=' + SqlSafeStr(kode);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;

//Petugas
function TForm2.CekDuplikasiKodePetugasKoperasi(const kode: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM petugas_koperasi ' +
      'WHERE id_petugas = ' + SqlSafeStr(kode);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;

//Simpanan
function TForm2.CekDuplikasiKodeSimpanan(const kode: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM simpanan ' +
      'WHERE id_simpanan=' + SqlSafeStr(kode);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;

//Angsuran
function TForm2.CekDuplikasiKodeAngsuran(const kode: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM angsuran ' +
      'WHERE id_angsuran=' + SqlSafeStr(kode);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;

//KategoriPinjaman
function TForm2.CekDuplikasiKodeKategoriPinjaman(const kode: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM kategori_pinjaman ' +
      'WHERE id_kategori_pinjaman =' + SqlSafeStr(kode);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;

//Pinjaman
function TForm2.CekDuplikasiIDPinjaman(const IDPinjaman, IDLama: string): Boolean;
var
  Q: TADOQuery;
begin
  Result := False;

  if Trim(IDPinjaman) = '' then Exit;

  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM pinjaman ' +
      'WHERE id_pinjaman=' + SqlSafeStr(IDPinjaman);

    if IDLama <> '' then
      Q.SQL.Text := Q.SQL.Text +
        ' AND id_pinjaman<>' + SqlSafeStr(IDLama);

    Q.Open;
    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;





//=========Batas Eksekusi============

//=======================================
// Cegah Hapus Data Yang Tidak Tersedia
//=======================================
//Anggota
function TForm2.CekAnggotaAda(const Kode: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM anggota ' +
      'WHERE id_anggota = ' + SqlSafeStr(Kode);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;

//Petugas
function TForm2.CekPetugasKoperasiAda(const Kode: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM petugas_koperasi ' +
      'WHERE id_petugas = ' + SqlSafeStr(Kode);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;

//Simpanan
function TForm2.CekSimpanan(const Kode: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM simpanan ' +
      'WHERE id_simpanan = ' + SqlSafeStr(Kode);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;

//Angsuran
function TForm2.CekAngsuran(const Kode: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM angsuran ' +
      'WHERE id_angsuran = ' + SqlSafeStr(Kode);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;

{
//DetailAngsuran
function TForm2.DetailAngsuranDipakai(IDDetail: Integer): Boolean;
var
  Q: TADOQuery;
begin
  Result := False;
  if IDDetail = 0 then Exit;

  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml ' +
      'FROM angsuran ' +
      'WHERE id_detail_angsuran = ' + IntToStr(IDDetail);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;
}


//KategoriPinjaman
function TForm2.CekDetailKategoriPinjaman(const Kode: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM kategori_pinjaman ' +
      'WHERE id_kategori_pinjaman = ' + SqlSafeStr(Kode);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;

//Pinjaman
function TForm2.CekDetailPinjaman(const Kode: string): Boolean;
var
  Q: TADOQuery;
begin
  //Result := False;
  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;
    Q.SQL.Text :=
      'SELECT COUNT(*) AS jml FROM pinjaman ' +
      'WHERE id_pinjaman = ' + SqlSafeStr(Kode);
    Q.Open;

    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;
//=========Batas Eksekusi============

//========================================
// FItur Bersihkan Feilds
//========================================
//Anggota
procedure TForm2.ClearFieldsAnggota;
begin
  isi_kode_anggota.Clear;
  isi_nama_lengkap_anggota.Clear;
  isi_alamat_anggota.Clear;
  isi_nomor_telepon_anggota.Clear;
  isi_keterangan_anggota.Clear;
  isi_tempat_lahir_anggota.Clear;

  pilih_jeniskelamin_anggota.ItemIndex := -1;
  pilih_jeniskelamin_anggota.Text := '';

  pilih_status_anggota.ItemIndex := -1;
  pilih_status_anggota.Text := '';

  kalender_tanggal_lahir_anggota.Checked := False;
  kalender_tanggal_lahir_anggota.Format := ' ';
end;

//Petugas
procedure TForm2.ClearFieldsPetugasKoperasi;
begin
  isi_kode_petugas_koperasi.Clear;
  isi_nama_petugas.Clear;
  isi_alamat_petugas.Clear;
  isi_nomor_telepon_petugas.Clear;
  isi_tempat_lahir_petugas.Clear;
  keterangan_petugas.Clear;

  kalender_tanggal_lahir_petugas.Checked := False;
  kalender_tanggal_lahir_petugas.Format := ' ';
  ComboBox_Percobaan_Relasi.ItemIndex := -1;
  ComboBox_Percobaan_Relasi.Text := '';
end;

//Simpanan
procedure TForm2.ClearFieldsSimpanan;
begin
  isi_kode_simpanan.Clear;
  isi_nama_simpanan.Clear;
  isi_besaran_simpanan.Clear;
  isi_keterangan_simpanan.Clear;

  pilih_kode_anggota_simpanan.ItemIndex := -1;
  pilih_kode_anggota_simpanan.Text := '';

  kalender_tanggal_simpanan.Checked := False;
  kalender_tanggal_simpanan.Format := ' ';
end;

//Angsuran
procedure TForm2.ClearFieldsAngsuran;
begin
  isi_kode_angsuran.Clear;
  isi_urutan_angsuran.Clear;
  isi_besaran_angsuran.Clear;
  isi_keterangan_angsuran.Clear;

  pilih_kode_kategori.ItemIndex := -1;
  pilih_kode_kategori.Text := '';
  
  pilih_kode_anggota_angsuran.ItemIndex := -1;
  pilih_kode_anggota_angsuran.Text := '';

  kalender_tanggal_pembayaran.Checked := False;
  kalender_tanggal_pembayaran.Format := ' ';
end;

//DetailAngsuran
procedure TForm2.ClearFieldsDetailAngsuran;
begin
  isi_keterangan_detailangsuran.Clear;

  pilih_kode_angsuran.ItemIndex := -1;
  pilih_kode_angsuran.Text := '';
  
  pilih_besaran_angsuran.ItemIndex := -1;
  pilih_besaran_angsuran.Text := '';

  kalender_jatuhtempo.Checked := False;
  kalender_jatuhtempo.Format := ' ';
end;

//KategoriPinjaman
procedure TForm2.ClearFieldsKategoriPinjaman;
begin
  isi_kode_kategori_pinjaman.Clear;
  isi_kode_namapinjaman.ItemIndex := -1;
  isi_kode_namapinjaman.Text := '';
end;

//Pinjaman
procedure TForm2.ClearFieldsPinjaman;
begin
  isi_kode_pinjaman.Clear;
  isi_nama_pinjaman.Clear;
  isi_besaran_pinjaman.Clear;
  isi_keterangan_pinjaman.Clear;
  
  pilih_kode_anggota_pinjaman.ItemIndex := -1;
  pilih_kode_anggota_pinjaman.Text := '';
  pilih_kode_angsuran_pinjaman.ItemIndex := -1;
  pilih_kode_angsuran_pinjaman.Text :='';
  
  kalender_tanggal_pengajuan.Checked := False;
  kalender_tanggal_pengajuan.Format :=' ';
  kaleneder_tanggal_penyerahan_pinjaman.Checked := False;
  kaleneder_tanggal_penyerahan_pinjaman.Format := ' ';
  kalender_tanggal_pinjaman_dihitung.Checked := False;
  kalender_tanggal_pinjaman_dihitung.Format := ' ';
  kalender_tanggal_pelunasan.Checked := False;
  kalender_tanggal_pelunasan.Format := ' ';
end;
//=========Batas Eksekusi============

//======================================
// Fitur Refresh Grid
//======================================
//Anggota
procedure TForm2.RefreshGridAnggota;
begin
  // tampilkan seluruh data di grid
  ADO_Tabel_Anggota.Close;
  ADO_Tabel_Anggota.SQL.Text := 'SELECT * FROM anggota ORDER BY id_anggota';
  ADO_Tabel_Anggota.Open;
end;

//Petugas
procedure TForm2.RefreshGridPetugasKoperasi;
begin
  ADO_Tabel_PetugasKoperasi.Close;
  ADO_Tabel_PetugasKoperasi.SQL.Text :=
    'SELECT * FROM petugas_koperasi ORDER BY id_petugas';
  ADO_Tabel_PetugasKoperasi.Open;
end;

//Simpanan
procedure TForm2.RefreshGridSimpanan;
begin
  // tampilkan seluruh data di grid
  ADO_Tabel_Simpanan.Close;
  ADO_Tabel_Simpanan.SQL.Text := 'SELECT * FROM simpanan ORDER BY id_simpanan';
  ADO_Tabel_Simpanan.Open;
end;

//Angsuran
procedure TForm2.RefreshGridAngsuran;
begin
  // tampilkan seluruh data di grid
  ADO_Tabel_Angsuran.Close;
  ADO_Tabel_Angsuran.SQL.Text := 'SELECT * FROM angsuran ORDER BY id_angsuran';
  ADO_Tabel_Angsuran.Open;
end;

//DetailAngsuran
procedure TForm2.RefreshGridDetailAngsuran;
begin
  // tampilkan seluruh data di grid
  ADO_Tabel_Detail_Angsuran.Close;
  ADO_Tabel_Detail_Angsuran.SQL.Text := 'SELECT * FROM detail_angsuran ORDER BY id_detail_angsuran';
  ADO_Tabel_Detail_Angsuran.Open;
end;

//KategoriPinjaman
procedure TForm2.RefreshGridKategoriPinjaman;
begin
  // tampilkan seluruh data di grid
  ADO_Tabel_Kategori_Pinjaman.Close;
  ADO_Tabel_Kategori_Pinjaman.SQL.Text := 'SELECT * FROM kategori_pinjaman ORDER BY id_kategori_pinjaman';
  ADO_Tabel_Kategori_Pinjaman.Open;
end;

//Pinjaman
procedure TForm2.RefreshGridPinjaman;
begin
  // tampilkan seluruh data di gridp
  ADO_Tabel_Pinjaman.Close;
  ADO_Tabel_Pinjaman.SQL.Text := 'SELECT * FROM pinjaman ORDER BY id_pinjaman';
  ADO_Tabel_Pinjaman.Open;
end;


//=========Batas Eksekusi============

//=======================================
// Set Fitur Allow/Not Allowed Read
//=======================================
procedure TForm2.SetFormReadonlyAnggota(Value: Boolean);
begin
  isi_kode_anggota.ReadOnly := Value;
  isi_nama_lengkap_anggota.ReadOnly := Value;
  isi_alamat_anggota.ReadOnly := Value;
  isi_tempat_lahir_anggota.ReadOnly := Value;
  isi_nomor_telepon_anggota.ReadOnly := Value;
  isi_keterangan_anggota.ReadOnly := Value;

  pilih_jeniskelamin_anggota.Enabled := not Value;
  pilih_status_anggota.Enabled := not Value;
  kalender_tanggal_lahir_anggota.Enabled := not Value;
end;

//Petugas
procedure TForm2.SetFormReadonlyPetugasKoperasi(Value: Boolean);
begin
  isi_kode_petugas_koperasi.ReadOnly := Value;
  isi_nama_petugas.ReadOnly := Value;
  isi_alamat_petugas.ReadOnly := Value;
  isi_nomor_telepon_petugas.ReadOnly := Value;
  isi_tempat_lahir_petugas.ReadOnly := Value;
  keterangan_petugas.ReadOnly := Value;
  kalender_tanggal_lahir_petugas.Enabled := not Value;
end;

//Simpanan
procedure TForm2.SetFormReadonlySimpanan(Value: Boolean);
begin
  isi_kode_simpanan.ReadOnly := Value;
  isi_nama_simpanan.ReadOnly := Value;
  isi_besaran_simpanan.ReadOnly := Value;
  isi_keterangan_simpanan.ReadOnly := Value;

  pilih_kode_anggota_simpanan.Enabled := not Value;
  kalender_tanggal_simpanan.Enabled := not Value;
end;

//Angsuran
procedure TForm2.SetFormReadonlyAngsuran(Value: Boolean);
begin
  isi_kode_angsuran.ReadOnly := Value;
  isi_urutan_angsuran.ReadOnly := Value;
  isi_besaran_angsuran.ReadOnly := Value;
  isi_keterangan_angsuran.ReadOnly := Value;

  pilih_kode_kategori.Enabled := not Value;
  pilih_kode_anggota_angsuran.Enabled := not Value;
  kalender_tanggal_pembayaran.Enabled := not Value;
end;

//DetailAngsuran
procedure TForm2.SetFormReadonlyDetailAngsuran(Value: Boolean);
begin
  isi_keterangan_detailangsuran.ReadOnly := Value;

  pilih_kode_angsuran.Enabled := not Value;
  pilih_besaran_angsuran.Enabled := not Value;
  kalender_jatuhtempo.Enabled := not Value;
end;

//KategoriPinjaman
procedure TForm2.SetFormReadonlyKategoriPinjaman(Value: Boolean);
begin
  isi_kode_kategori_pinjaman.ReadOnly := Value;
  isi_kode_namapinjaman.Enabled := not Value;
end;

//Pinjaman
procedure TForm2.SetFormReadonlyPinjaman(Value: Boolean);
begin
  isi_kode_pinjaman.ReadOnly := Value;
  isi_nama_pinjaman.ReadOnly := Value;
  isi_besaran_pinjaman.ReadOnly := Value;
  isi_keterangan_pinjaman.ReadOnly := Value;

  pilih_kode_anggota_pinjaman.Enabled := not Value;
  pilih_kode_angsuran_pinjaman.Enabled := not Value;
  
  kalender_tanggal_pengajuan.Enabled := not Value;
  kaleneder_tanggal_penyerahan_pinjaman.Enabled := not Value;
  kalender_tanggal_pinjaman_dihitung.Enabled := not Value;
  kalender_tanggal_pelunasan.Enabled := not Value;
end;

//=========Batas Eksekusi============

//=============================================
// Fitur Menampilkan Seluruh Data Dengan Button
//=============================================
//Anggota
procedure TForm2.TampilSemuaAnggota;
begin
  ADO_Tabel_Anggota.Close;
  ADO_Tabel_Anggota.SQL.Text := 'SELECT * FROM anggota';
  ADO_Tabel_Anggota.Open;

  ModeView := mvNormal;
end;

//Petugas
procedure TForm2.TampilSemuaPetugasKoperasi;
begin
  ADO_Tabel_PetugasKoperasi.Close;
  ADO_Tabel_PetugasKoperasi.SQL.Text :=
    'SELECT * FROM petugas_koperasi ORDER BY id_petugas';
  ADO_Tabel_PetugasKoperasi.Open;

 ModeView := MvNormal;
end;

//Simpanan
procedure TForm2.TampilSemuaSimpanan;
begin
  ADO_Tabel_Simpanan.Close;
  ADO_Tabel_Simpanan.SQL.Text := 'SELECT * FROM simpanan';
  ADO_Tabel_Simpanan.Open;

  ModeView := mvNormal;
end;

//Angsuran
procedure TForm2.TampilSemuaAngsuran;
begin
  ADO_Tabel_Angsuran.Close;
  ADO_Tabel_Angsuran.SQL.Text := 'SELECT * FROM angsuran';
  ADO_Tabel_Angsuran.Open;

  ModeView := mvNormal;
end;

//DetailAngsuran
procedure TForm2.TampilSemuaDetailAngsuran;
begin
  ADO_Tabel_Detail_Angsuran.Close;
  ADO_Tabel_Detail_Angsuran.SQL.Text := 'SELECT * FROM detail_angsuran';
  ADO_Tabel_Detail_Angsuran.Open;

  ModeView := mvNormal;
end;

//KategoriPinjaman
procedure TForm2.TampilSemuaDetailKategoriPinjaman;
begin
  ADO_Tabel_Kategori_Pinjaman.Close;
  ADO_Tabel_Kategori_Pinjaman.SQL.Text := 'SELECT * FROM kategori_pinjaman';
  ADO_Tabel_Kategori_Pinjaman.Open;

  ModeView := mvNormal;
end;

//Pinjaman
procedure TForm2.TampilSemuaDetailPinjaman;
begin
  ADO_Tabel_Pinjaman.Close;
  ADO_Tabel_Pinjaman.SQL.Text := 'SELECT * FROM pinjaman';
  ADO_Tabel_Pinjaman.Open;

  ModeView := mvNormal;
end;


//=========Batas Eksekusi============

//=============================================
// Fitur Mencari Data
//=============================================
//Anggota
procedure TForm2.TampilCariAnggota(const Kode: string);
begin
  ADO_Tabel_Anggota.Close;
  ADO_Tabel_Anggota.SQL.Text :=
    'SELECT * FROM anggota WHERE id_anggota = ' + SqlSafeStr(Kode);
  ADO_Tabel_Anggota.Open;

  ModeView := mvCari;

  tombol_kembali_utama.Visible := True;

  SetFormReadonlyAnggota(True); // default view-only
end;

//petugas
procedure TForm2.TampilCariPetugasKoperasi(const Kode: string);
begin
  ADO_Tabel_PetugasKoperasi.Close;
  ADO_Tabel_PetugasKoperasi.SQL.Text :=
    'SELECT * FROM petugas_koperasi WHERE id_petugas = ' +
    SqlSafeStr(Kode);
  ADO_Tabel_PetugasKoperasi.Open;

  ModeView := mvCari;

  tombol_batalcek_petugas.Visible := True;


  SetFormReadonlyPetugasKoperasi(True); // default view-only
end;

//Simpanan
procedure TForm2.TampilCariSimpanan(const Kode: string);
begin
  ADO_Tabel_Simpanan.Close;
  ADO_Tabel_Simpanan.SQL.Text :=
    'SELECT * FROM simpanan WHERE id_simpanan = ' + SqlSafeStr(Kode);
  ADO_Tabel_Simpanan.Open;

  ModeView := mvCari;

  tombol_batal_cekdata_simpanan.Visible := True;

  SetFormReadonlySimpanan(True); // default view-only
end;

//Angsuran
procedure TForm2.TampilCariAngsuran(const Kode: string);
begin
  ADO_Tabel_Angsuran.Close;
  ADO_Tabel_Angsuran.SQL.Text :=
    'SELECT * FROM angsuran WHERE id_angsuran = ' + SqlSafeStr(Kode);
  ADO_Tabel_Angsuran.Open;

  ModeView := mvCari;

  tombol_batal_cekdata.Visible := True;

  SetFormReadonlyAngsuran(True); // default view-only
end;

//DetailAngsuran
procedure TForm2.TampilCariDetailAngsuran(const Kode: string);
begin
  ADO_Tabel_Detail_Angsuran.Close;
  ADO_Tabel_Detail_Angsuran.SQL.Text :=
    'SELECT * FROM detail_angsuran WHERE id_angsuran = ' + SqlSafeStr(Kode);
  ADO_Tabel_Detail_Angsuran.Open;

  ModeView := mvCari;

  tombol_batalcek_detail_angsuran.Visible := True;

  SetFormReadonlyDetailAngsuran(True); // default view-only
end;

//KategoriPinjaman
procedure TForm2.TampilCariDetailKategoriPinjaman(const Kode: string);
begin
  ADO_Tabel_Kategori_Pinjaman.Close;
  ADO_Tabel_Kategori_Pinjaman.SQL.Text :=
    'SELECT * FROM kategori_pinjaman WHERE id_kategori_pinjaman = ' + SqlSafeStr(Kode);
  ADO_Tabel_Kategori_Pinjaman.Open;

  ModeView := mvCari;

  tombol_batalcek_kategori_pinjaman.Visible := True;

  SetFormReadonlyKategoriPinjaman(True); // default view-only
end;

//Pinjaman
procedure TForm2.TampilCariKategoriPinjaman(const Kode: string);
begin
  ADO_Tabel_Kategori_Pinjaman.Close;
  ADO_Tabel_Kategori_Pinjaman.SQL.Text :=
    'SELECT * FROM kategori_pinjaman WHERE id_kategori_pinjaman = ' + SqlSafeStr(Kode);
  ADO_Tabel_Kategori_Pinjaman.Open;

  ModeView := mvCari;

  tombol_batalcek_kategori_pinjaman.Visible := True;

  SetFormReadonlyPinjaman(True); // default view-only
end;
//=========Batas Eksekusi============

//==============================================
// FItur UX para Tabel
//==============================================
//Anggota
procedure TForm2.UpdateUXStateAnggota;
begin
  // =========================
  // RESET TOTAL (WAJIB)
  // =========================
  // Tombol
  tombol_tambah_data_anggota.Enabled := False;
  tombol_edit_data_anggota.Enabled   := False;
  tombol_hapus_data_anggota.Enabled  := False;
  tombol_simpan_data_anggota.Enabled := False;
  tombol_cari_data_anggota.Enabled   := False;
  tombol_kembali_utama.Enabled       := False;

  tombol_hapus_data_anggota.Caption  := 'Hapus';
  tombol_kembali_utama.Caption       := 'Batal';

  // Kunci semua field (default)
  SetFormReadonlyAnggota(True);

  // =========================
  // MODE NORMAL
  // =========================
  if ModeView = mvNormal then
  begin
    tombol_tambah_data_anggota.Enabled := True;
    tombol_edit_data_anggota.Enabled   := True;
    tombol_hapus_data_anggota.Enabled  := True;
    tombol_cari_data_anggota.Enabled   := True;

    // =========================
    // PENGECUALIAN UX PENTING
    // =========================
    isi_kode_anggota.ReadOnly := False;

    Exit;
  end;

  // =========================
  // MODE TAMBAH
  // =========================
  if ModeView = mvTambah then
  begin
    SetFormReadonlyAnggota(False);

    tombol_tambah_data_anggota.Enabled := True;
    tombol_simpan_data_anggota.Enabled := True;
    tombol_hapus_data_anggota.Enabled  := True;
    tombol_hapus_data_anggota.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE EDIT
  // =========================
  if ModeView = mvEdit then
  begin
    SetFormReadonlyAnggota(False);

    tombol_edit_data_anggota.Enabled   := True;
    tombol_simpan_data_anggota.Enabled := True;
    tombol_hapus_data_anggota.Enabled  := True;
    tombol_hapus_data_anggota.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE CARI
  // =========================
  if ModeView = mvCari then
  begin
    tombol_tambah_data_anggota.Enabled := True;
    tombol_edit_data_anggota.Enabled   := True;
    tombol_hapus_data_anggota.Enabled  := True;
    tombol_cari_data_anggota.Enabled   := True;
    tombol_kembali_utama.Enabled       := True;
    tombol_kembali_utama.Caption       := 'Batal Cari';

    Exit;
  end;

  // =========================
  // MODE CEK / LIHAT
  // =========================
  if ModeView = mvLihat then
  begin
    tombol_tambah_data_anggota.Enabled := True;
    tombol_edit_data_anggota.Enabled   := True;
    tombol_hapus_data_anggota.Enabled  := True;
    tombol_cari_data_anggota.Enabled   := True;
    tombol_kembali_utama.Enabled       := True;
    tombol_kembali_utama.Caption       := 'Batal Cek';

    Exit;
  end;
end;

//Petugas
procedure TForm2.UpdateUXStatePetugasKoperasi;
begin
  // =========================
  // RESET TOTAL (WAJIB)
  // =========================
  // Tombol
  tombol_tambah_data_petugas.Enabled := False;
  tombol_edit_data_petugas.Enabled   := False;
  tombol_hapus_data_petugas.Enabled  := False;
  tombol_simpan_data_petugas.Enabled := False;
  tombol_cari_data_petugas.Enabled   := False;
  tombol_batalcek_petugas.Enabled       := False;
  //ComboBox_Percobaan_Relasi.Enabled := False;

  tombol_hapus_data_petugas.Caption  := 'Hapus';
  tombol_batalcek_petugas.Caption       := 'Batal';

  // Kunci semua field (default)
  SetFormReadonlyPetugasKoperasi(True);

  // =========================
  // MODE NORMAL
  // =========================
  if ModeView = mvNormal then
  begin
    tombol_tambah_data_petugas.Enabled := True;
    tombol_edit_data_petugas.Enabled   := True;
    tombol_hapus_data_petugas.Enabled  := True;
    tombol_cari_data_petugas.Enabled   := True;
    ComboBox_Percobaan_Relasi.Enabled  := False;


    // =========================
    // PENGECUALIAN UX PENTING
    // =========================
    isi_kode_petugas_koperasi.ReadOnly := False;

    Exit;
  end;

  // =========================
  // MODE TAMBAH
  // =========================
  if ModeView = mvTambah then
  begin
    SetFormReadonlyPetugasKoperasi(False);

    tombol_tambah_data_petugas.Enabled := True;
    tombol_simpan_data_petugas.Enabled := True;
    tombol_hapus_data_petugas.Enabled  := True;
    tombol_hapus_data_petugas.Caption  := 'Batal';
    ComboBox_Percobaan_Relasi.Enabled := True;
    kalender_tanggal_lahir_petugas.Enabled  := True;
    kalender_tanggal_lahir_petugas.DateMode := dmComboBox;

    Exit;
  end;

  // =========================
  // MODE EDIT
  // =========================
  if ModeView = mvEdit then
  begin
    SetFormReadonlyPetugasKoperasi(False);

    tombol_edit_data_petugas.Enabled   := True;
    tombol_simpan_data_petugas.Enabled := True;
    tombol_hapus_data_petugas.Enabled  := True;
    tombol_hapus_data_petugas.Caption  := 'Batal';
    ComboBox_Percobaan_Relasi.Enabled := True;
    kalender_tanggal_lahir_petugas.Enabled  := True;
    kalender_tanggal_lahir_petugas.DateMode := dmComboBox;

    Exit;
  end;

  // =========================
  // MODE CARI
  // =========================
  if ModeView = mvCari then
  begin
    tombol_tambah_data_petugas.Enabled := True;
    tombol_edit_data_petugas.Enabled   := True;
    tombol_hapus_data_petugas.Enabled  := True;
    tombol_cari_data_petugas.Enabled   := True;

    tombol_batalcek_petugas.Enabled       := True;
    tombol_batalcek_petugas.Caption       := 'Batal Cari';

    Exit;
  end;

  // =========================
  // MODE CEK / LIHAT
  // =========================
  if ModeView = mvLihat then
  begin
    tombol_tambah_data_petugas.Enabled := True;
    tombol_edit_data_petugas.Enabled   := True;
    tombol_hapus_data_petugas.Enabled  := True;
    tombol_cari_data_petugas.Enabled   := True;
    tombol_batalcek_petugas.Enabled    := True;
    tombol_batalcek_petugas.Caption    := 'Batal Cek';

  // >>> INI KUNCI UTAMANYA <<<
    ComboBox_Percobaan_Relasi.Enabled := False;   // WAJIB
    kalender_tanggal_lahir_petugas.Enabled  := True;
  Exit;
end;
end;

//Simpanan
procedure TForm2.UpdateUXStateSimpanan;
begin
  // =========================
  // RESET TOTAL (WAJIB)
  // =========================
  // Tombol
  tombol_tambah_data_simpanan.Enabled := False;
  tombol_edit_data_simpanan.Enabled   := False;
  tombol_hapus_data_simpanan.Enabled  := False;
  tombol_simpan_data_simpanan.Enabled := False;
  tombol_cari_data_simpanan.Enabled   := False;
  tombol_batal_cekdata_simpanan.Enabled       := False;

  tombol_hapus_data_simpanan.Caption  := 'Hapus';
  tombol_batal_cekdata_simpanan.Caption       := 'Batal';

  // Kunci semua field (default)
  SetFormReadonlySimpanan(True);

  // =========================
  // MODE NORMAL
  // =========================
  if ModeView = mvNormal then
  begin
    tombol_tambah_data_simpanan.Enabled := True;
    tombol_edit_data_simpanan.Enabled   := True;
    tombol_hapus_data_simpanan.Enabled  := True;
    tombol_cari_data_simpanan.Enabled   := True;

    // =========================
    // PENGECUALIAN UX PENTING
    // =========================
    isi_kode_simpanan.ReadOnly := False;

    Exit;
  end;

  // =========================
  // MODE TAMBAH
  // =========================
  if ModeView = mvTambah then
  begin
    SetFormReadonlySimpanan(False);

    tombol_tambah_data_simpanan.Enabled := True;
    tombol_simpan_data_simpanan.Enabled := True;
    tombol_hapus_data_simpanan.Enabled  := True;
    tombol_hapus_data_simpanan.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE EDIT
  // =========================
  if ModeView = mvEdit then
  begin
    SetFormReadonlySimpanan(False);

    tombol_edit_data_simpanan.Enabled   := True;
    tombol_simpan_data_simpanan.Enabled := True;
    tombol_hapus_data_simpanan.Enabled  := True;
    tombol_hapus_data_simpanan.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE CARI
  // =========================
  if ModeView = mvCari then
  begin
    tombol_tambah_data_simpanan.Enabled := True;
    tombol_edit_data_simpanan.Enabled   := True;
    tombol_hapus_data_simpanan.Enabled  := True;
    tombol_cari_data_simpanan.Enabled   := True;
    tombol_batal_cekdata_simpanan.Enabled       := True;
    tombol_batal_cekdata_simpanan.Caption       := 'Batal Cari';

    Exit;
  end;

  // =========================
  // MODE CEK / LIHAT
  // =========================
  if ModeView = mvLihat then
  begin
    tombol_tambah_data_simpanan.Enabled := True;
    tombol_edit_data_simpanan.Enabled   := True;
    tombol_hapus_data_simpanan.Enabled  := True;
    tombol_cari_data_simpanan.Enabled   := True;
    tombol_batal_cekdata_simpanan.Enabled       := True;
    tombol_batal_cekdata_simpanan.Caption       := 'Batal Cek';

    Exit;
  end;
end;

//Angsuran
procedure TForm2.UpdateUXStateAngsuran;
begin
  // =========================
  // RESET TOTAL (WAJIB)
  // =========================
  // Tombol
  tombol_tambahdata_angsuran.Enabled := False;
  tombol_editdata_angsuran.Enabled   := False;
  tombol_hapusdata_angsuran.Enabled  := False;
  tombol_simpandata_angsuran.Enabled := False;
  tombol_caridata_angsuran.Enabled   := False;
  tombol_batal_cekdata.Enabled       := False;

  tombol_hapusdata_angsuran.Caption  := 'Hapus';
  tombol_batal_cekdata.Caption       := 'Batal';

  // Kunci semua field (default)
  SetFormReadonlyAngsuran(True);

  // =========================
  // MODE NORMAL
  // =========================
  if ModeView = mvNormal then
  begin
    tombol_tambahdata_angsuran.Enabled := True;
    tombol_editdata_angsuran.Enabled   := True;
    tombol_hapusdata_angsuran.Enabled  := True;
    tombol_caridata_angsuran.Enabled   := True;

    // =========================
    // PENGECUALIAN UX PENTING
    // =========================
    isi_kode_angsuran.ReadOnly := False;

    Exit;
  end;

  // =========================
  // MODE TAMBAH
  // =========================
  if ModeView = mvTambah then
  begin
    SetFormReadonlyAngsuran(False);

    tombol_tambahdata_angsuran.Enabled := True;
    tombol_simpandata_angsuran.Enabled := True;
    tombol_hapusdata_angsuran.Enabled  := True;
    tombol_hapusdata_angsuran.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE EDIT
  // =========================
  if ModeView = mvEdit then
  begin
    SetFormReadonlyAngsuran(False);

    tombol_editdata_angsuran.Enabled   := True;
    tombol_simpandata_angsuran.Enabled := True;
    tombol_hapusdata_angsuran.Enabled  := True;
    tombol_hapusdata_angsuran.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE CARI
  // =========================
  if ModeView = mvCari then
  begin
    tombol_tambahdata_angsuran.Enabled := True;
    tombol_editdata_angsuran.Enabled   := True;
    tombol_hapusdata_angsuran.Enabled  := True;
    tombol_caridata_angsuran.Enabled   := True;
    tombol_batal_cekdata.Enabled       := True;
    tombol_batal_cekdata.Caption       := 'Batal Cari';

    Exit;
  end;

  // =========================
  // MODE CEK / LIHAT
  // =========================
  if ModeView = mvLihat then
  begin
    tombol_tambahdata_angsuran.Enabled := True;
    tombol_editdata_angsuran.Enabled   := True;
    tombol_hapusdata_angsuran.Enabled  := True;
    tombol_caridata_angsuran.Enabled   := True;
    tombol_batal_cekdata.Enabled       := True;
    tombol_batal_cekdata.Caption       := 'Batal Cek';

    Exit;
  end;
end;

//DetailAngsuran
procedure TForm2.UpdateUXStateDetailAngsuran;
begin
  // =========================
  // RESET TOTAL (WAJIB)
  // =========================
  // Tombol
  tombol_tambahdata_detail_angsuran.Enabled := False;
  tombol_editdata_detail_angsuran.Enabled   := False;
  tombol_hapusdata_detail_angsuran.Enabled  := False;
  tombol_simpandata_detail_angsuran.Enabled := False;
  tombol_caridata_detail_angsuran.Enabled   := False;
  tombol_batalcek_detail_angsuran.Enabled       := False;

  tombol_hapusdata_detail_angsuran.Caption  := 'Hapus';
  tombol_batalcek_detail_angsuran.Caption       := 'Batal';

  // Kunci semua field (default)
  SetFormReadonlyDetailAngsuran(True);

  // =========================
  // MODE NORMAL
  // =========================
  if ModeView = mvNormal then
  begin
    tombol_tambahdata_detail_angsuran.Enabled := True;
    tombol_editdata_detail_angsuran.Enabled   := True;
    tombol_hapusdata_detail_angsuran.Enabled  := True;
    tombol_caridata_detail_angsuran.Enabled   := True;

    // =========================
    // PENGECUALIAN UX PENTING
    // =========================
	// PAKAI AUTO ID

    Exit;
  end;

  // =========================
  // MODE TAMBAH
  // =========================
  if ModeView = mvTambah then
  begin
    SetFormReadonlyDetailAngsuran(False);

    tombol_tambahdata_detail_angsuran.Enabled := True;
    tombol_simpandata_detail_angsuran.Enabled := True;
    tombol_hapusdata_detail_angsuran.Enabled  := True;
    tombol_hapusdata_detail_angsuran.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE EDIT
  // =========================
  if ModeView = mvEdit then
  begin
    SetFormReadonlyDetailAngsuran(False);

    tombol_editdata_detail_angsuran.Enabled   := True;
    tombol_simpandata_detail_angsuran.Enabled := True;
    tombol_hapusdata_detail_angsuran.Enabled  := True;
    tombol_hapusdata_detail_angsuran.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE CARI
  // =========================
  if ModeView = mvCari then
  begin
    tombol_tambahdata_detail_angsuran.Enabled := True;
    tombol_editdata_detail_angsuran.Enabled   := True;
    tombol_hapusdata_detail_angsuran.Enabled  := True;
    tombol_caridata_detail_angsuran.Enabled   := True;
    tombol_batalcek_detail_angsuran.Enabled       := True;
    tombol_batalcek_detail_angsuran.Caption       := 'Batal Cari';

    Exit;
  end;

  // =========================
  // MODE CEK / LIHAT
  // =========================
  if ModeView = mvLihat then
  begin
    tombol_tambahdata_detail_angsuran.Enabled := True;
    tombol_editdata_detail_angsuran.Enabled   := True;
    tombol_hapusdata_detail_angsuran.Enabled  := True;
    tombol_caridata_detail_angsuran.Enabled   := True;
    tombol_batalcek_detail_angsuran.Enabled       := True;
    tombol_batalcek_detail_angsuran.Caption       := 'Batal Cek';

    Exit;
  end;
end;

//KategoriPinjaman
procedure TForm2.UpdateUXStateKategoriPinjaman;
begin
  // =========================
  // RESET TOTAL (WAJIB)
  // =========================
  // Tombol
  tombol_tambahdata_kategori_pinjaman.Enabled := False;
  tombol_editdata_kategori_pinjaman.Enabled   := False;
  tombol_hapusdata_kategori_pinjaman.Enabled  := False;
  tombol_simpandata_kategori_pinjaman.Enabled := False;
  tombol_caridata_kategori_pinjaman.Enabled   := False;
  tombol_batalcek_kategori_pinjaman.Enabled       := False;

  tombol_hapusdata_kategori_pinjaman.Caption  := 'Hapus';
  tombol_batalcek_kategori_pinjaman.Caption       := 'Batal';

  // Kunci semua field (default)
  SetFormReadonlyKategoriPinjaman(True);

  // =========================
  // MODE NORMAL
  // =========================
  if ModeView = mvNormal then
  begin
    tombol_tambahdata_kategori_pinjaman.Enabled := True;
    tombol_editdata_kategori_pinjaman.Enabled   := True;
    tombol_hapusdata_kategori_pinjaman.Enabled  := True;
    tombol_caridata_kategori_pinjaman.Enabled   := True;

    // =========================
    // PENGECUALIAN UX PENTING
    // =========================
    isi_kode_kategori_pinjaman.ReadOnly := False;

    Exit;
  end;

  // =========================
  // MODE TAMBAH
  // =========================
  if ModeView = mvTambah then
  begin
    SetFormReadonlyKategoriPinjaman(False);

    tombol_tambahdata_kategori_pinjaman.Enabled := True;
    tombol_simpandata_kategori_pinjaman.Enabled := True;
    tombol_hapusdata_kategori_pinjaman.Enabled  := True;
    tombol_hapusdata_kategori_pinjaman.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE EDIT
  // =========================
  if ModeView = mvEdit then
  begin
    SetFormReadonlyKategoriPinjaman(False);

    tombol_editdata_kategori_pinjaman.Enabled   := True;
    tombol_simpandata_kategori_pinjaman.Enabled := True;
    tombol_hapusdata_kategori_pinjaman.Enabled  := True;
    tombol_hapusdata_kategori_pinjaman.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE CARI
  // =========================
  if ModeView = mvCari then
  begin
    tombol_tambahdata_kategori_pinjaman.Enabled := True;
    tombol_editdata_kategori_pinjaman.Enabled   := True;
    tombol_hapusdata_kategori_pinjaman.Enabled  := True;
    tombol_caridata_kategori_pinjaman.Enabled   := True;
    tombol_batalcek_kategori_pinjaman.Enabled       := True;
    tombol_batalcek_kategori_pinjaman.Caption       := 'Batal Cari';

    Exit;
  end;

  // =========================
  // MODE CEK / LIHAT
  // =========================
  if ModeView = mvLihat then
  begin
    tombol_tambahdata_kategori_pinjaman.Enabled := True;
    tombol_editdata_kategori_pinjaman.Enabled   := True;
    tombol_hapusdata_kategori_pinjaman.Enabled  := True;
    tombol_caridata_kategori_pinjaman.Enabled   := True;
    tombol_batalcek_kategori_pinjaman.Enabled       := True;
    tombol_batalcek_kategori_pinjaman.Caption       := 'Batal Cek';

    Exit;
  end;
end;

//Pinjaman
procedure TForm2.UpdateUXStatePinjaman;
begin
  // =========================
  // RESET TOTAL (WAJIB)
  // =========================
  // Tombol
  tombol_tambahdata_pinjaman.Enabled := False;
  tombol_editdata_pinjaman.Enabled   := False;
  tombol_hapusdata_pinjaman.Enabled  := False;
  tombol_simpandata_pinjaman.Enabled := False;
  tombol_caridata_pinjaman.Enabled   := False;
  tombol_batalcek_pinjaman.Enabled       := False;

  tombol_hapusdata_pinjaman.Caption  := 'Hapus';
  tombol_batalcek_pinjaman.Caption       := 'Batal';

  // Kunci semua field (default)
  SetFormReadonlyPinjaman(True);

  // =========================
  // MODE NORMAL
  // =========================
  if ModeView = mvNormal then
  begin
    tombol_tambahdata_pinjaman.Enabled := True;
    tombol_editdata_pinjaman.Enabled   := True;
    tombol_hapusdata_pinjaman.Enabled  := True;
    tombol_caridata_pinjaman.Enabled   := True;

    // =========================
    // PENGECUALIAN UX PENTING
    // =========================
    isi_kode_pinjaman.ReadOnly := False;

    Exit;
  end;

  // =========================
  // MODE TAMBAH
  // =========================
  if ModeView = mvTambah then
  begin
    SetFormReadonlyPinjaman(False);

    tombol_tambahdata_pinjaman.Enabled := True;
    tombol_simpandata_pinjaman.Enabled := True;
    tombol_hapusdata_pinjaman.Enabled  := True;
    tombol_hapusdata_pinjaman.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE EDIT
  // =========================
  if ModeView = mvEdit then
  begin
    SetFormReadonlyPinjaman(False);

    tombol_editdata_pinjaman.Enabled   := True;
    tombol_simpandata_pinjaman.Enabled := True;
    tombol_hapusdata_pinjaman.Enabled  := True;
    tombol_hapusdata_pinjaman.Caption  := 'Batal';

    Exit;
  end;

  // =========================
  // MODE CARI
  // =========================
  if ModeView = mvCari then
  begin
    tombol_tambahdata_pinjaman.Enabled := True;
    tombol_editdata_pinjaman.Enabled   := True;
    tombol_hapusdata_pinjaman.Enabled  := True;
    tombol_caridata_pinjaman.Enabled   := True;
    tombol_batalcek_pinjaman.Enabled       := True;
    tombol_batalcek_pinjaman.Caption       := 'Batal Cari';

    Exit;
  end;

  // =========================
  // MODE CEK / LIHAT
  // =========================
  if ModeView = mvLihat then
  begin
    tombol_tambahdata_pinjaman.Enabled := True;
    tombol_editdata_pinjaman.Enabled   := True;
    tombol_hapusdata_pinjaman.Enabled  := True;
    tombol_caridata_pinjaman.Enabled   := True;
    tombol_batalcek_pinjaman.Enabled       := True;
    tombol_batalcek_pinjaman.Caption       := 'Batal Cek';

    Exit;
  end;
end;

//=========Batas Eksekusi============


procedure TForm2.Page_Tabel_KoperasiChanging(Sender: TObject;
  var AllowChange: Boolean);
begin
  if ModeView <> mvNormal then
  begin
    AllowChange := False;
    ShowMessage(
      'Selesaikan proses data anda terlebih dahulu.'
    );
  end
  else
    AllowChange := True;
end;


//==============================================
// Fitur Relasi Tabel Data
//==============================================
//Petugas (Master)
procedure TForm2.LoadComboAnggota;
begin
  ComboBox_Percobaan_Relasi.Clear;

  ADO_Tabel_Anggota.Close;
  ADO_Tabel_Anggota.SQL.Text :=
    'SELECT id_anggota, nama_lengkap FROM anggota ORDER BY nama_lengkap';
  ADO_Tabel_Anggota.Open;

  while not ADO_Tabel_Anggota.Eof do
  begin
    ComboBox_Percobaan_Relasi.Items.AddObject(
      ADO_Tabel_Anggota.FieldByName('nama_lengkap').AsString,
      TObject(
        StrNew(PChar(
          ADO_Tabel_Anggota.FieldByName('id_anggota').AsString
        ))
      )
    );
    ADO_Tabel_Anggota.Next;
  end;
end;

procedure TForm2.SetComboAnggotaByID(const AID: string);
var
  i: Integer;
begin
  ComboBox_Percobaan_Relasi.ItemIndex := -1;
  if Trim(AID) = '' then Exit;

  for i := 0 to ComboBox_Percobaan_Relasi.Items.Count - 1 do
  begin
    if string(PChar(ComboBox_Percobaan_Relasi.Items.Objects[i])) = AID then
    begin
      ComboBox_Percobaan_Relasi.ItemIndex := i;
      Exit;
    end;
  end;
end;


function TForm2.GetSelectedIDAnggota: string;
begin
  Result := '';

  if ComboBox_Percobaan_Relasi.ItemIndex <> -1 then
    Result :=
      string(PChar(
        ComboBox_Percobaan_Relasi.Items.Objects[
          ComboBox_Percobaan_Relasi.ItemIndex
        ]
      ));
end;

//simpanan (Master ? Ambil data anggota)

procedure TForm2.LoadComboAnggotaSimpanan;
begin
  pilih_kode_anggota_simpanan.Clear;

  ADO_Tabel_Anggota.Close;
  ADO_Tabel_Anggota.SQL.Text :=
    'SELECT id_anggota, nama_lengkap FROM anggota ORDER BY nama_lengkap';
  ADO_Tabel_Anggota.Open;

  while not ADO_Tabel_Anggota.Eof do
  begin
    pilih_kode_anggota_simpanan.Items.AddObject(
      ADO_Tabel_Anggota.FieldByName('nama_lengkap').AsString,
      TObject(
        StrNew(
          PChar(ADO_Tabel_Anggota.FieldByName('id_anggota').AsString)
        )
      )
    );
    ADO_Tabel_Anggota.Next;
  end;
end;

procedure TForm2.SetComboAnggotaSimpananByID(const AID: string);
var
  i: Integer;
begin
  pilih_kode_anggota_simpanan.ItemIndex := -1;
  if Trim(AID) = '' then Exit;

  for i := 0 to pilih_kode_anggota_simpanan.Items.Count - 1 do
  begin
    if string(
         PChar(pilih_kode_anggota_simpanan.Items.Objects[i])
       ) = AID then
    begin
      pilih_kode_anggota_simpanan.ItemIndex := i;
      Exit;
    end;
  end;
end;

function TForm2.GetSelectedIDAnggotaSimpanan: string;
begin
  Result := '';

  if pilih_kode_anggota_simpanan.ItemIndex <> -1 then
    Result :=
      string(
        PChar(
          pilih_kode_anggota_simpanan.Items.Objects[
            pilih_kode_anggota_simpanan.ItemIndex
          ]
        )
      );
end;

//Angsuran
//==============================
// COMBO ANGGOTA - ANGSURAN
//==============================
procedure TForm2.LoadComboAnggotaAngsuran;
begin
  pilih_kode_anggota_angsuran.Clear;

  ADO_Tabel_Anggota.Close;
  ADO_Tabel_Anggota.SQL.Text :=
    'SELECT id_anggota, nama_lengkap FROM anggota ORDER BY nama_lengkap';
  ADO_Tabel_Anggota.Open;

  while not ADO_Tabel_Anggota.Eof do
  begin
    pilih_kode_anggota_angsuran.Items.AddObject(
      ADO_Tabel_Anggota.FieldByName('nama_lengkap').AsString,
      TObject(StrNew(PChar(
        ADO_Tabel_Anggota.FieldByName('id_anggota').AsString
      )))
    );
    ADO_Tabel_Anggota.Next;
  end;
end;

procedure TForm2.SetComboAnggotaAngsuranByID(const AID: string);
var
  i: Integer;
begin
  pilih_kode_anggota_angsuran.ItemIndex := -1;
  if Trim(AID) = '' then Exit;

  for i := 0 to pilih_kode_anggota_angsuran.Items.Count - 1 do
  begin
    if string(PChar(pilih_kode_anggota_angsuran.Items.Objects[i])) = AID then
    begin
      pilih_kode_anggota_angsuran.ItemIndex := i;
      Break;
    end;
  end;
end;

function TForm2.GetSelectedIDAnggotaAngsuran: string;
begin
  Result := '';

  if pilih_kode_anggota_angsuran.ItemIndex <> -1 then
    Result :=
      string(PChar(
        pilih_kode_anggota_angsuran.Items.Objects[
          pilih_kode_anggota_angsuran.ItemIndex
        ]
      ));
end;


function TForm2.GetIDDetailByAngsuranID(const AIDAngsuran: string): string;
begin
  Result := '';

  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT id_detail_angsuran ' +
    'FROM detail_angsuran ' +
    'WHERE id_angsuran = ' + SqlSafeStr(AIDAngsuran) + ' ' +
    'LIMIT 1';
  QTemp.Open;

  if not QTemp.Eof then
    Result := QTemp.FieldByName('id_detail_angsuran').AsString;
end;

function TForm2.AnggotaDipakaiAngsuranLain(const AIDAnggota, AIDAngsuranLama: string): Boolean;
begin
  Result := False;

  if Trim(AIDAnggota) = '' then Exit;

  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT id_angsuran FROM angsuran ' +
    'WHERE id_anggota = ' + SqlSafeStr(AIDAnggota) +
    ' AND id_angsuran <> ' + SqlSafeStr(AIDAngsuranLama);
  QTemp.Open;

  Result := not QTemp.Eof;
end;



//==============================
// COMBO ANGSURAN - DETAIL
//==============================
procedure TForm2.LoadComboAngsuranDetail;
begin
  pilih_kode_angsuran.Clear;

  ADO_Tabel_Angsuran.Close;
  ADO_Tabel_Angsuran.SQL.Text :=
    'SELECT id_angsuran FROM angsuran ORDER BY id_angsuran';
  ADO_Tabel_Angsuran.Open;

  while not ADO_Tabel_Angsuran.Eof do
  begin
    pilih_kode_angsuran.Items.AddObject(
      ADO_Tabel_Angsuran.FieldByName('id_angsuran').AsString,
      TObject(StrNew(PChar(
        ADO_Tabel_Angsuran.FieldByName('id_angsuran').AsString
      )))
    );
    ADO_Tabel_Angsuran.Next;
  end;
end;

procedure TForm2.SetComboAngsuranDetailByID(const AID: string);
var
  i: Integer;
begin
  pilih_kode_angsuran.ItemIndex := -1;
  if Trim(AID) = '' then Exit;

  for i := 0 to pilih_kode_angsuran.Items.Count - 1 do
  begin
    if string(PChar(pilih_kode_angsuran.Items.Objects[i])) = AID then
    begin
      pilih_kode_angsuran.ItemIndex := i;
      Break;
    end;
  end;
end;

function TForm2.GetSelectedIDAngsuranDetail: string;
begin
  Result := '';

  if pilih_kode_angsuran.ItemIndex <> -1 then
    Result :=
      string(PChar(
        pilih_kode_angsuran.Items.Objects[
          pilih_kode_angsuran.ItemIndex
        ]
      ));
end;

function TForm2.AngsuranPunyaDetail(const AIDAngsuran: string): Boolean;
begin
  //Result := False;

  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT id_detail_angsuran ' +
    'FROM detail_angsuran ' +
    'WHERE id_angsuran = ' + SqlSafeStr(AIDAngsuran);
  QTemp.Open;

  Result := not QTemp.Eof;
end;

function TForm2.GetIDDetailAngsuranByIDAngsuran(const AIDAngsuran: string): string;
begin
  Result := '';

  if AIDAngsuran = '' then Exit;

  QTemp.Close;
  QTemp.SQL.Clear;
  QTemp.SQL.Text :=
    'SELECT id_detail_angsuran ' +
    'FROM detail_angsuran ' +
    'WHERE id_angsuran = ' + SqlSafeStr(AIDAngsuran) + ' ' +
    'ORDER BY id_detail_angsuran DESC ' +
    'LIMIT 1';
  QTemp.Open;

  if not QTemp.Eof then
    Result := QTemp.FieldByName('id_detail_angsuran').AsString;
end;

procedure TForm2.IsiKodeDetailAngsuranKeCombo(const AIDAngsuran: string);
begin
  pilih_kode_kategori.Clear;

  if AIDAngsuran = '' then Exit;

  QTemp.Close;
  QTemp.SQL.Clear;
  QTemp.SQL.Text :=
    'SELECT id_detail_angsuran ' +
    'FROM detail_angsuran ' +
    'WHERE id_angsuran = ' + SqlSafeStr(AIDAngsuran);
  QTemp.Open;

  while not QTemp.Eof do
  begin
    pilih_kode_kategori.Items.Add(
      QTemp.FieldByName('id_detail_angsuran').AsString
    );
    QTemp.Next;
  end;
end;

{
procedure TForm2.SyncDetailAngsuranFromGrid;
var
  IDAngsuran, IDDetail: string;
begin
  IDAngsuran :=
    ADO_Tabel_Angsuran.FieldByName('id_angsuran').AsString;

  // isi combo berdasarkan id_angsuran
  IsiKodeDetailAngsuranKeCombo(IDAngsuran);

  // ambil satu id_detail_angsuran utk view
  IDDetail := GetIDDetailAngsuranByIDAngsuran(IDAngsuran);

  if IDDetail <> '' then
    pilih_kode_kategori.ItemIndex :=
      pilih_kode_kategori.Items.IndexOf(IDDetail)
  else
    pilih_kode_kategori.ItemIndex := -1;
end;
}



//DetailAngsuran
//==============================
// FIX PERBAIKAN 
//==============================
procedure TForm2.HelperLoadComboAngsuran;
begin
  pilih_kode_angsuran.Items.Clear;

  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT id_angsuran ' +
    'FROM angsuran ' +
    'ORDER BY id_angsuran';
  QTemp.Open;

  while not QTemp.Eof do
  begin
    pilih_kode_angsuran.Items.Add(
      QTemp.FieldByName('id_angsuran').AsString
    );
    QTemp.Next;
  end;

  // reset jujur (UI bersih)
  pilih_kode_angsuran.ItemIndex := -1;
  pilih_kode_angsuran.Text := '';
end;

procedure TForm2.HelperSetComboAngsuranByID(const AIDAngsuran: string);
var
  i: Integer;
begin
  pilih_kode_angsuran.ItemIndex := -1;
  pilih_kode_angsuran.Text := '';

  if Trim(AIDAngsuran) = '' then Exit;

  for i := 0 to pilih_kode_angsuran.Items.Count - 1 do
  begin
    if pilih_kode_angsuran.Items[i] = AIDAngsuran then
    begin
      pilih_kode_angsuran.ItemIndex := i;
      Exit;
    end;
  end;
end;

procedure TForm2.HelperLockComboAngsuran(const ALock: Boolean);
begin
  pilih_kode_angsuran.Enabled := not ALock;
end;

procedure TForm2.HelperLoadBesaranAngsuran(const AIDAngsuran: string);
begin
  pilih_besaran_angsuran.Items.Clear;
  pilih_besaran_angsuran.ItemIndex := -1;
  pilih_besaran_angsuran.Text := '';

  if Trim(AIDAngsuran) = '' then Exit;

  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT besaran_angsuran ' +
    'FROM angsuran ' +
    'WHERE id_angsuran = ' + SqlSafeStr(AIDAngsuran);
  QTemp.Open;

  while not QTemp.Eof do
  begin
    pilih_besaran_angsuran.Items.Add(
      QTemp.FieldByName('besaran_angsuran').AsString
    );
    QTemp.Next;
  end;

  // default pilih item pertama (UX waras)
  if pilih_besaran_angsuran.Items.Count > 0 then
    pilih_besaran_angsuran.ItemIndex := 0;
end;

function TForm2.HelperGetIDAngsuranAktif: string;
begin
  if mode = 'edit' then
    Result := IDAngsuranEdit
  else
    Result := Trim(pilih_kode_angsuran.Text);
end;


procedure TForm2.HelperInitEditDetailAngsuran;
{
var
  IDAngsuran: string;
}
begin
  if ADO_Tabel_Detail_Angsuran.IsEmpty then Exit;

  // =========================
  // SNAPSHOT DATA LAMA
  // =========================
  DataLamaDetailAngsuran.idAngsuran :=
    ADO_Tabel_Detail_Angsuran
      .FieldByName('id_angsuran').AsString;

  DataLamaDetailAngsuran.besarangsur :=
    ADO_Tabel_Detail_Angsuran
      .FieldByName('besaran_angsuran').AsString;

  DataLamaDetailAngsuran.ket :=
    ADO_Tabel_Detail_Angsuran
      .FieldByName('keterangan').AsString;

  DataLamaDetailAngsuran.tglAda :=
    not ADO_Tabel_Detail_Angsuran
      .FieldByName('tanggal_jatuh_tempo').IsNull;

  if DataLamaDetailAngsuran.tglAda then
    DataLamaDetailAngsuran.tgl :=
      ADO_Tabel_Detail_Angsuran
        .FieldByName('tanggal_jatuh_tempo').AsDateTime;

  // =========================
  // SIMPAN ID ANGSURAN EDIT
  // =========================
  IDAngsuranEdit := DataLamaDetailAngsuran.idAngsuran;

  // =========================
  // SET COMBO ANGSURAN
  // =========================
  HelperLoadComboAngsuran;
  HelperSetComboAngsuranByID(IDAngsuranEdit);
  HelperLockComboAngsuran(False); // boleh diganti True kalau mau dikunci

  // =========================
  // LOAD BESARAN SESUAI ANGSURAN
  // =========================
  HelperLoadBesaranAngsuran(IDAngsuranEdit);

  // set besaran sesuai data lama
  pilih_besaran_angsuran.Text :=
    DataLamaDetailAngsuran.besarangsur;

  // =========================
  // FIELD LAIN
  // =========================
  isi_keterangan_detailangsuran.Text :=
    DataLamaDetailAngsuran.ket;

  if DataLamaDetailAngsuran.tglAda then
  begin
    kalender_jatuhtempo.Format := 'dd/MM/yyyy';
    kalender_jatuhtempo.Date := DataLamaDetailAngsuran.tgl;
    kalender_jatuhtempo.Checked := True;
  end
  else
  begin
    kalender_jatuhtempo.Checked := False;
    kalender_jatuhtempo.Format := ' ';
  end;

  // =========================
  // MODE
  // =========================
  mode := 'edit';
  ModeView := mvEdit;
  UpdateUXStateDetailAngsuran;
end;





//==============================
// COMBO DETAIL ANGSURAN
//==============================
procedure TForm2.LoadComboDetailAngsuran;
begin
  pilih_kode_angsuran.Items.Clear;

  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT id_angsuran FROM angsuran ORDER BY id_angsuran';
  QTemp.Open;

  while not QTemp.Eof do
  begin
    pilih_kode_angsuran.Items.Add(
      QTemp.FieldByName('id_angsuran').AsString
    );
    QTemp.Next;
  end;
end;



procedure TForm2.SetComboDetailAngsuranByID(const AID: string);
var
  i: Integer;
begin
  pilih_kode_kategori.ItemIndex := -1;
  if Trim(AID) = '' then Exit;

  for i := 0 to pilih_kode_angsuran.Items.Count - 1 do
  begin
    if string(PChar(pilih_kode_angsuran.Items.Objects[i])) = AID then
    begin
      pilih_kode_angsuran.ItemIndex := i;
      Break;
    end;
  end;
end;

function TForm2.GetSelectedIDDetailAngsuran: Integer;
begin
  Result := 0;
  if pilih_kode_kategori.ItemIndex <> -1 then
    Result := StrToIntDef(
      string(PChar(
        pilih_kode_kategori.Items.Objects[
          pilih_kode_kategori.ItemIndex
        ]
      )),
      0
    );
end;

procedure TForm2.SyncAngsuranKeDetailFromGrid;
var
  IDAngsuran: string;
begin
  if ADO_Tabel_Detail_Angsuran.IsEmpty then Exit;

  IDAngsuran := '';
  if not ADO_Tabel_Detail_Angsuran
        .FieldByName('id_angsuran').IsNull then
    IDAngsuran :=
      ADO_Tabel_Detail_Angsuran
        .FieldByName('id_angsuran').AsString;

  // pastikan combo terisi
  LoadComboAngsuran;

  // reset jujur
  SetComboAngsuranByID('');

  // set sesuai DBGrid
  if Trim(IDAngsuran) <> '' then
    SetComboAngsuranByID(IDAngsuran);
end;

procedure TForm2.LockAngsuranDetailSaatEdit;
begin
  // simpan ID lama untuk pembanding
  DataLamaDetailAngsuran.idAngsuran :=
    GetSelectedIDAngsuranDetail;

  // kunci combo supaya tidak hilang
  pilih_kode_angsuran.Enabled := False;
end;




//KategoriPinjaman
procedure TForm2.LoadComboNamaKategoriPinjaman;
begin
  isi_kode_namapinjaman.Clear;

  ADO_Tabel_Pinjaman.Close;
  ADO_Tabel_Pinjaman.SQL.Text :=
    'SELECT DISTINCT nama_pinjaman ' +
    'FROM pinjaman ' +
    'WHERE nama_pinjaman IS NOT NULL ' +
    'ORDER BY nama_pinjaman';
  ADO_Tabel_Pinjaman.Open;

  while not ADO_Tabel_Pinjaman.Eof do
  begin
    isi_kode_namapinjaman.Items.Add(
      ADO_Tabel_Pinjaman.FieldByName('nama_pinjaman').AsString
    );
    ADO_Tabel_Pinjaman.Next;
  end;
end;

function TForm2.KategoriIDSudahAda(const AID: string; const AIDKecuali: string = ''): Boolean;
begin
  //Result := False;

  QTemp.Close;
  QTemp.SQL.Clear;
  QTemp.SQL.Text :=
    'SELECT 1 FROM kategori_pinjaman ' +
    'WHERE id_kategori_pinjaman = ' + SqlSafeStr(AID);

  // mode EDIT ? kecualikan ID lama
  if AIDKecuali <> '' then
    QTemp.SQL.Text := QTemp.SQL.Text +
      ' AND id_kategori_pinjaman <> ' + SqlSafeStr(AIDKecuali);

  QTemp.Open;
  Result := not QTemp.IsEmpty;
end;

function TForm2.NamaPinjamanSudahDipakai(const ANama: string; const AIDKecuali: string = ''): Boolean;
begin
  //Result := False;

  QTemp.Close;
  QTemp.SQL.Clear;
  QTemp.SQL.Text :=
    'SELECT 1 FROM kategori_pinjaman ' +
    'WHERE nama_kategori = ' + SqlSafeStr(ANama);

  // mode EDIT ? kecualikan ID lama
  if AIDKecuali <> '' then
    QTemp.SQL.Text := QTemp.SQL.Text +
      ' AND id_kategori_pinjaman <> ' + SqlSafeStr(AIDKecuali);

  QTemp.Open;
  Result := not QTemp.IsEmpty;
end;


//Pinjaman
procedure TForm2.SyncKategoriPinjamanSetelahHapus(const ANamaPinjaman: string);
begin
  // Abaikan kalau nama kosong (pengaman)
  if Trim(ANamaPinjaman) = '' then Exit;

  // ==========================
  // CEK: masih dipakai atau tidak
  // ==========================
  QTemp.Close;
  QTemp.SQL.Clear;
  QTemp.SQL.Text :=
    'SELECT 1 FROM pinjaman ' +
    'WHERE nama_pinjaman = ' + SqlSafeStr(ANamaPinjaman);
  QTemp.Open;

  // Kalau MASIH ADA ? jangan hapus kategori
  if not QTemp.IsEmpty then Exit;

  // ==========================
  // HAPUS KATEGORI (jika yatim)
  // ==========================
  QTemp.Close;
  QTemp.SQL.Clear;
  QTemp.SQL.Text :=
    'DELETE FROM kategori_pinjaman ' +
    'WHERE nama_kategori = ' + SqlSafeStr(ANamaPinjaman);
  QTemp.ExecSQL;
end;

procedure TForm2.LoadComboAngsuran;
begin
  pilih_kode_angsuran_pinjaman.Clear;

  ADO_Tabel_Angsuran.Close;
  ADO_Tabel_Angsuran.SQL.Text :=
    'SELECT id_angsuran FROM angsuran ORDER BY id_angsuran';
  ADO_Tabel_Angsuran.Open;

  while not ADO_Tabel_Angsuran.Eof do
  begin
    pilih_kode_angsuran_pinjaman.Items.Add(
      ADO_Tabel_Angsuran.FieldByName('id_angsuran').AsString
    );
    ADO_Tabel_Angsuran.Next;
  end;
end;

procedure TForm2.SetComboAngsuranByID(const AID: string);
var
  i: Integer;
  PID: PChar;
begin
  pilih_kode_angsuran.ItemIndex := -1;

  for i := 0 to pilih_kode_angsuran.Items.Count - 1 do
  begin
    PID := PChar(pilih_kode_angsuran.Items.Objects[i]);
    if Assigned(PID) and (string(PID) = AID) then
    begin
      pilih_kode_angsuran.ItemIndex := i;
      Exit;
    end;
  end;
end;

procedure TForm2.LoadComboAnggotaPinjaman;
begin
  pilih_kode_anggota_pinjaman.Clear;

  ADO_Tabel_Anggota.Close;
  ADO_Tabel_Anggota.SQL.Text :=
    'SELECT id_anggota, nama_lengkap FROM anggota ORDER BY nama_lengkap';
  ADO_Tabel_Anggota.Open;

  while not ADO_Tabel_Anggota.Eof do
  begin
    pilih_kode_anggota_pinjaman.Items.AddObject(
      ADO_Tabel_Anggota.FieldByName('nama_lengkap').AsString,
      TObject(
        StrNew(
          PChar(ADO_Tabel_Anggota.FieldByName('id_anggota').AsString)
        )
      )
    );
    ADO_Tabel_Anggota.Next;
  end;
end;


function TForm2.GetSelectedIDAnggotaPinjaman: string;
begin
  Result := '';

  if pilih_kode_anggota_pinjaman.ItemIndex <> -1 then
    Result :=
      string(
        PChar(
          pilih_kode_anggota_pinjaman.Items.Objects[
            pilih_kode_anggota_pinjaman.ItemIndex
          ]
        )
      );
end;



procedure TForm2.SetComboAnggotaPinjamanByID(const AID: string);
var
  i: Integer;
begin
  pilih_kode_anggota_pinjaman.ItemIndex := -1;
  if Trim(AID) = '' then Exit;

  for i := 0 to pilih_kode_anggota_pinjaman.Items.Count - 1 do
  begin
    if string(
         PChar(pilih_kode_anggota_pinjaman.Items.Objects[i])
       ) = AID then
    begin
      pilih_kode_anggota_pinjaman.ItemIndex := i;
      Exit;
    end;
  end;
end;


{
procedure TForm2.LoadComboAnggotaPinjaman;
begin
  pilih_kode_anggota_pinjaman.Clear;

  ADO_Tabel_Pinjaman.Close;
  ADO_Tabel_Pinjaman.SQL.Clear;
  ADO_Tabel_Pinjaman.SQL.Text :=
    'SELECT id_anggota FROM anggota ORDER BY id_anggota';
  ADO_Tabel_Pinjaman.Open;

  while not ADO_Tabel_Pinjaman.Eof do
  begin
    pilih_kode_anggota_pinjaman.Items.Add(
      ADO_Tabel_Pinjaman.FieldByName('id_anggota').AsString
    );
    ADO_Tabel_Pinjaman.Next;
  end;

  ADO_Tabel_Pinjaman.Close;
end;
}


procedure TForm2.LoadComboAngsuranPinjaman;
begin
  pilih_kode_angsuran_pinjaman.Clear;

  ADO_Tabel_Angsuran.Close;
  ADO_Tabel_Angsuran.SQL.Clear;
  ADO_Tabel_Angsuran.SQL.Text :=
    'SELECT id_angsuran FROM angsuran ORDER BY id_angsuran';
  ADO_Tabel_Angsuran.Open;

  while not ADO_Tabel_Angsuran.Eof do
  begin
    pilih_kode_angsuran_pinjaman.Items.Add(
      ADO_Tabel_Angsuran.FieldByName('id_angsuran').AsString
    );
    ADO_Tabel_Angsuran.Next;
  end;

  ADO_Tabel_Angsuran.Close;
end;






//=========Batas Eksekusi============

//==============================================
// Fitur Ubah Relasi
//==============================================
function TForm2.RelasiAnggotaBerubah(
  const IDLama, IDBaru: string
): Boolean;
begin
  // Normalisasi (hindari spasi & NULL palsu)
  Result := Trim(IDLama) <> Trim(IDBaru);
end;

function TForm2.RelasiPetugasSedangDipakai(
  const IDPetugas: string
): Boolean;
begin
  Result := False;
  {
  if Trim(IDPetugas) = '' then Exit;

  with QTemp do
  begin
    Close;
    SQL.Clear;
    SQL.Text :=
      'SELECT 1 FROM simpanan ' +
      'WHERE id_petugas = ' + SqlSafeStr(IDPetugas) +
      ' LIMIT 1';
    Open;

    Result := not IsEmpty;
    Close;
  end;
  }
end;


function TForm2.KlasifikasiPerubahanPetugas(
  IDBerubah, DataBerubah, RelasiBerubah: Boolean
): TJenisPerubahanPetugas;
begin
  if not IDBerubah and not DataBerubah and not RelasiBerubah then
  begin
    Result := jpPetugasTidakAda;
    Exit;
  end;

  if DataBerubah and not IDBerubah and not RelasiBerubah then
  begin
    Result := jpPetugasDataSaja;
    Exit;
  end;

  if IDBerubah and not DataBerubah and not RelasiBerubah then
  begin
    Result := jpPetugasIDSaja;
    Exit;
  end;

  if IDBerubah and DataBerubah and not RelasiBerubah then
  begin
    Result := jpPetugasIDDanData;
    Exit;
  end;

  if RelasiBerubah and not DataBerubah and not IDBerubah then
  begin
    Result := jpPetugasRelasiSaja;
    Exit;
  end;

  if RelasiBerubah and DataBerubah and not IDBerubah then
  begin
    Result := jpPetugasRelasiDanData;
    Exit;
  end;

  if IDBerubah and RelasiBerubah and not DataBerubah then
  begin
    Result := jpPetugasIDDanRelasi;
    Exit;
  end;

  Result := jpPetugasTidakAda;
end;

function TForm2.PesanHasilEditPetugas(
  Jenis: TJenisPerubahanPetugas
): string;
begin
  case Jenis of
    jpPetugasDataSaja:
      Result := 'Data petugas berhasil tersimpan';

    jpPetugasIDSaja:
      Result := 'ID petugas berhasil diperbarui';

    jpPetugasIDDanData:
      Result := 'ID dan data petugas berhasil diperbarui';

    jpPetugasRelasiSaja:
      Result := 'Relasi petugas berhasil diperbarui';

    jpPetugasRelasiDanData:
      Result := 'Relasi dan data petugas berhasil diperbarui';

    jpPetugasIDDanRelasi:
      Result := 'ID dan relasi petugas berhasil diperbarui';

  else
    Result := 'Tidak ada perubahan data';
  end;
end;


function TForm2.AnggotaSudahDipakaiPetugasLain(
  const IDAnggota, IDPetugasSekarang: string
): Boolean;
begin
  Result := False;

  if Trim(IDAnggota) = '' then Exit;

  with QTemp do
  begin
    Close;
    SQL.Clear;

    // MODE TAMBAH (belum punya id_petugas)
    if Trim(IDPetugasSekarang) = '' then
      SQL.Text :=
        'SELECT 1 FROM petugas_koperasi ' +
        'WHERE id_anggota = ' + SqlSafeStr(IDAnggota) +
        ' LIMIT 1'
    else
      // MODE EDIT
      SQL.Text :=
        'SELECT 1 FROM petugas_koperasi ' +
        'WHERE id_anggota = ' + SqlSafeStr(IDAnggota) +
        ' AND id_petugas <> ' + SqlSafeStr(IDPetugasSekarang) +
        ' LIMIT 1';

    Open;
    Result := not IsEmpty;
    Close;
  end;
end;

//simpanan
function TForm2.RelasiAnggotaSimpananBerubah(
  const IDLama, IDBaru: string
): Boolean;
begin
  Result := Trim(IDLama) <> Trim(IDBaru);
end;

function TForm2.AnggotaSudahDipakaiSimpananLain(
  const IDAnggota, IDSimpananSekarang: string
): Boolean;
begin
  Result := False;

  if Trim(IDAnggota) = '' then Exit;

  with QTemp do
  begin
    Close;
    SQL.Clear;

    // MODE TAMBAH
    if Trim(IDSimpananSekarang) = '' then
      SQL.Text :=
        'SELECT 1 FROM simpanan ' +
        'WHERE id_anggota = ' + SqlSafeStr(IDAnggota) +
        ' LIMIT 1'
    else
      // MODE EDIT
      SQL.Text :=
        'SELECT 1 FROM simpanan ' +
        'WHERE id_anggota = ' + SqlSafeStr(IDAnggota) +
        ' AND id_simpanan <> ' + SqlSafeStr(IDSimpananSekarang) +
        ' LIMIT 1';

    Open;
    Result := not IsEmpty;
    Close;
  end;
end;

function TForm2.KlasifikasiPerubahanSimpanan(
  IDBerubah, DataBerubah, RelasiBerubah: Boolean
): TJenisPerubahanSimpanan;
begin
  if not IDBerubah and not DataBerubah and not RelasiBerubah then
  begin
    Result := jpSimpananTidakAda;
    Exit;
  end;

  if DataBerubah and not IDBerubah and not RelasiBerubah then
  begin
    Result := jpSimpananDataSaja;
    Exit;
  end;

  if IDBerubah and not DataBerubah and not RelasiBerubah then
  begin
    Result := jpSimpananIDSaja;
    Exit;
  end;

  if IDBerubah and DataBerubah and not RelasiBerubah then
  begin
    Result := jpSimpananIDDanData;
    Exit;
  end;

  if RelasiBerubah and not DataBerubah and not IDBerubah then
  begin
    Result := jpSimpananRelasiSaja;
    Exit;
  end;

  if RelasiBerubah and DataBerubah and not IDBerubah then
  begin
    Result := jpSimpananRelasiDanData;
    Exit;
  end;

  if IDBerubah and RelasiBerubah and not DataBerubah then
  begin
    Result := jpSimpananIDDanRelasi;
    Exit;
  end;

  Result := jpSimpananTidakAda;
end;

function TForm2.PesanHasilEditSimpanan(
  Jenis: TJenisPerubahanSimpanan
): string;
begin
  case Jenis of
    jpSimpananDataSaja:
      Result := 'Data simpanan berhasil tersimpan';

    jpSimpananIDSaja:
      Result := 'ID simpanan berhasil diperbarui';

    jpSimpananIDDanData:
      Result := 'ID dan data simpanan berhasil diperbarui';

    jpSimpananRelasiSaja:
      Result := 'Relasi simpanan berhasil diperbarui';

    jpSimpananRelasiDanData:
      Result := 'Relasi dan data simpanan berhasil diperbarui';

    jpSimpananIDDanRelasi:
      Result := 'ID dan relasi simpanan berhasil diperbarui';

  else
    Result := 'Tidak ada perubahan data';
  end;
end;

//Angsuran
function TForm2.FormatIDDetailAngsuran(const AID: Integer): string;
begin
  Result := 'DA-' + FormatFloat('000', AID);
end;

procedure TForm2.SyncDetailAngsuranFromGrid;
var
  IDDetail: Integer;
begin
  pilih_kode_kategori.Text := ''; // reset dulu

  if ADO_Tabel_Angsuran.IsEmpty then Exit;

  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT id_detail_angsuran ' +
    'FROM detail_angsuran ' +
    'WHERE TRIM(id_angsuran) = ' +
    SqlSafeStr(
      Trim(
        ADO_Tabel_Angsuran
          .FieldByName('id_angsuran')
          .AsString
      )
    ) +
    ' ORDER BY id_detail_angsuran';

  QTemp.Open;

  if not QTemp.IsEmpty then
  begin
    IDDetail :=
      QTemp.FieldByName('id_detail_angsuran').AsInteger;

    // IN HERE
    pilih_kode_kategori.Text :=
      FormatIDDetailAngsuran(IDDetail);
  end;
end;




procedure TForm2.ComboDetailAngsuranEnter(Sender: TObject);
begin
  if mode = 'edit' then
  begin
    ShowMessage(
      'Kode Detail Angsuran tidak bisa diubah di sini.' + #13 +
      'Silakan ubah melalui menu Detail Angsuran.'
    );
    pilih_kode_kategori.Enabled := False;
  end;
end;

function TForm2.RelasiAnggotaAngsuranBerubah(
  const IDLama, IDBaru: string
): Boolean;
begin
  Result := Trim(IDLama) <> Trim(IDBaru);
end;
{
function TForm2.AngsuranDipakaiDetail(
  const IDAngsuran: string
): Boolean;
begin
  Result := False;

  if Trim(IDAngsuran) = '' then Exit;

  with QTemp do
  begin
    Close;
    SQL.Text :=
      'SELECT 1 FROM detail_angsuran ' +
      'WHERE id_angsuran = ' + SqlSafeStr(IDAngsuran) +
      ' LIMIT 1';
    Open;

    Result := not IsEmpty;
    Close;
  end;
end;
}
function TForm2.DetailAngsuranAda(const AIDDetail: Integer): Boolean;
var
  Q: TADOQuery;
begin
  Result := False;

  if AIDDetail <= 0 then Exit;

  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADO_Tabel_Detail_Angsuran.Connection;
    Q.SQL.Text :=
      'SELECT 1 FROM detail_angsuran ' +
      'WHERE id_detail_angsuran = ' + IntToStr(AIDDetail) +
      ' LIMIT 1';

    Q.Open;
    Result := not Q.Eof;
  finally
    Q.Free;
  end;
end;



function TForm2.KlasifikasiPerubahanAngsuran(
  IDBerubah, DataBerubah, RelasiBerubah: Boolean
): TJenisPerubahanAngsuran;
begin
  if not IDBerubah and not DataBerubah and not RelasiBerubah then
  begin
    Result := jpAngsuranTidakAda;
    Exit;
  end;

  if DataBerubah and not IDBerubah and not RelasiBerubah then
  begin
    Result := jpAngsuranDataSaja;
    Exit;
  end;

  if IDBerubah and not DataBerubah and not RelasiBerubah then
  begin
    Result := jpAngsuranIDSaja;
    Exit;
  end;

  if IDBerubah and DataBerubah and not RelasiBerubah then
  begin
    Result := jpAngsuranIDDanData;
    Exit;
  end;

  if RelasiBerubah and not DataBerubah and not IDBerubah then
  begin
    Result := jpAngsuranRelasiSaja;
    Exit;
  end;

  if RelasiBerubah and DataBerubah and not IDBerubah then
  begin
    Result := jpAngsuranRelasiDanData;
    Exit;
  end;

  if IDBerubah and RelasiBerubah and not DataBerubah then
  begin
    Result := jpAngsuranIDDanRelasi;
    Exit;
  end;

  Result := jpAngsuranTidakAda;
end;

function TForm2.PesanHasilEditAngsuran(
  Jenis: TJenisPerubahanAngsuran
): string;
begin
  case Jenis of
    jpAngsuranDataSaja:
      Result := 'Data angsuran berhasil tersimpan';

    jpAngsuranIDSaja:
      Result := 'ID angsuran berhasil diperbarui';

    jpAngsuranIDDanData:
      Result := 'ID dan data angsuran berhasil diperbarui';

    jpAngsuranRelasiSaja:
      Result := 'Relasi angsuran berhasil diperbarui';

    jpAngsuranRelasiDanData:
      Result := 'Relasi dan data angsuran berhasil diperbarui';

    jpAngsuranIDDanRelasi:
      Result := 'ID dan relasi angsuran berhasil diperbarui';

  else
    Result := 'Tidak ada perubahan data';
  end;
end;


//DetailAngsuran
function TForm2.RelasiDetailAngsuranBerubah(
  const IDLama, IDBaru: string
): Boolean;
begin
  Result := Trim(IDLama) <> Trim(IDBaru);
end;

function TForm2.KlasifikasiPerubahanDetailAngsuran(
  IDBerubah, DataBerubah, RelasiBerubah: Boolean
): TJenisPerubahanDetailAngsuran;
begin
  if not IDBerubah and not DataBerubah and not RelasiBerubah then
  begin
    Result := jpDetailAngsuranTidakAda;
    Exit;
  end;

  if DataBerubah and not IDBerubah and not RelasiBerubah then
  begin
    Result := jpDetailAngsuranDataSaja;
    Exit;
  end;

  if IDBerubah and not DataBerubah and not RelasiBerubah then
  begin
    Result := jpDetailAngsuranIDSaja;
    Exit;
  end;

  if IDBerubah and DataBerubah and not RelasiBerubah then
  begin
    Result := jpDetailAngsuranIDDanData;
    Exit;
  end;

  if RelasiBerubah and not DataBerubah and not IDBerubah then
  begin
    Result := jpDetailAngsuranRelasiSaja;
    Exit;
  end;

  if RelasiBerubah and DataBerubah and not IDBerubah then
  begin
    Result := jpDetailAngsuranRelasiDanData;
    Exit;
  end;

  if IDBerubah and RelasiBerubah and not DataBerubah then
  begin
    Result := jpDetailAngsuranIDDanRelasi;
    Exit;
  end;

  Result := jpDetailAngsuranTidakAda;
end;

function TForm2.PesanHasilEditDetailAngsuran(
  Jenis: TJenisPerubahanDetailAngsuran
): string;
begin
  case Jenis of
    jpDetailAngsuranDataSaja:
      Result := 'Data detail angsuran berhasil tersimpan';

    jpDetailAngsuranIDSaja:
      Result := 'ID detail angsuran berhasil diperbarui';

    jpDetailAngsuranIDDanData:
      Result := 'ID dan data detail angsuran berhasil diperbarui';

    jpDetailAngsuranRelasiSaja:
      Result := 'Relasi detail angsuran berhasil diperbarui';

    jpDetailAngsuranRelasiDanData:
      Result := 'Relasi dan data detail angsuran berhasil diperbarui';

    jpDetailAngsuranIDDanRelasi:
      Result := 'ID dan relasi detail angsuran berhasil diperbarui';

  else
    Result := 'Tidak ada perubahan data';
  end;
end;

procedure TForm2.HelperDetailAngsuran_SetComboByGrid(const AIDAngsuran: string; const AKunci: Boolean);
var
  i: Integer;
begin
  // 1. load list SELALU
  pilih_kode_angsuran.Items.Clear;

  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT id_angsuran FROM angsuran ORDER BY id_angsuran';
  QTemp.Open;

  while not QTemp.Eof do
  begin
    pilih_kode_angsuran.Items.Add(
      QTemp.FieldByName('id_angsuran').AsString
    );
    QTemp.Next;
  end;

  // 2. reset jujur
  pilih_kode_angsuran.ItemIndex := -1;
  pilih_kode_angsuran.Text := '';

  // 3. cari MANUAL (INI KUNCI UTAMA)
  if Trim(AIDAngsuran) <> '' then
  begin
    for i := 0 to pilih_kode_angsuran.Items.Count - 1 do
    begin
      if pilih_kode_angsuran.Items[i] = AIDAngsuran then
      begin
        pilih_kode_angsuran.ItemIndex := i;
        Break;
      end;
    end;
  end;

  // 4. kunci / buka sesuai mode
  pilih_kode_angsuran.Enabled := not AKunci;
end;


//KategoriPinjaman

function TForm2.KategoriDipakaiPinjaman(
  const AIDKategori: string
): Boolean;
begin
  //Result := False;

  with QTemp do
  begin
    Close;
    SQL.Text :=
      'SELECT 1 FROM pinjaman ' +
      'WHERE id_kategori_pinjaman = ' + SqlSafeStr(AIDKategori) +
      ' LIMIT 1';
    Open;
    Result := not IsEmpty;
    Close;
  end;
end;

function TForm2.KlasifikasiPerubahanKategori(
  IDBerubah, NamaBerubah: Boolean
): TJenisPerubahanKategori;
begin
  if not IDBerubah and not NamaBerubah then
    Result := jkTidakAda
  else if IDBerubah and not NamaBerubah then
    Result := jkIDSaja
  else if not IDBerubah and NamaBerubah then
    Result := jkNamaSaja
  else
    Result := jkIDDanNama;
end;

function TForm2.PesanHasilEditKategori(
  Jenis: TJenisPerubahanKategori
): string;
begin
  case Jenis of
    jkIDSaja:
      Result := 'ID kategori berhasil diperbarui';

    jkNamaSaja:
      Result := 'Nama kategori berhasil diperbarui';

    jkIDDanNama:
      Result := 'ID dan nama kategori berhasil diperbarui';
  else
    Result := 'Tidak ada perubahan data';
  end;
end;

//Pinjaman
function TForm2.CekRelasiAngsuranDipakai(
  const IDAngsuran, IDPinjamanLama: string
): Boolean;
var
  Q: TADOQuery;
begin
  Result := False;

  // boleh kosong (dummy)
  if Trim(IDAngsuran) = '' then
    Exit;

  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;

    if mode = 'edit' then
      Q.SQL.Text :=
        'SELECT COUNT(*) AS jml FROM pinjaman ' +
        'WHERE id_angsuran = ' + SqlSafeStr(IDAngsuran) +
        ' AND id_pinjaman <> ' + SqlSafeStr(IDPinjamanLama)
    else
      Q.SQL.Text :=
        'SELECT COUNT(*) AS jml FROM pinjaman ' +
        'WHERE id_angsuran = ' + SqlSafeStr(IDAngsuran);

    Q.Open;
    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;

function TForm2.CekRelasiAnggotaDipakai(
  const IDAnggota, IDPinjamanLama: string
): Boolean;
var
  Q: TADOQuery;
begin
  Result := False;

  if Trim(IDAnggota) = '' then
    Exit;

  Q := TADOQuery.Create(nil);
  try
    Q.Connection := ADOConnGlobal;

    if mode = 'edit' then
      Q.SQL.Text :=
        'SELECT COUNT(*) AS jml FROM pinjaman ' +
        'WHERE id_anggota = ' + SqlSafeStr(IDAnggota) +
        ' AND id_pinjaman <> ' + SqlSafeStr(IDPinjamanLama)
    else
      Q.SQL.Text :=
        'SELECT COUNT(*) AS jml FROM pinjaman ' +
        'WHERE id_anggota = ' + SqlSafeStr(IDAnggota);

    Q.Open;
    Result := Q.FieldByName('jml').AsInteger > 0;
  finally
    Q.Free;
  end;
end;


//==============================================
// PROSEDUR CRUD Tambah Data Tiap Tabel
//==============================================
//Anggota
procedure TForm2.tombol_tambah_data_anggotaClick(Sender: TObject);
begin
  mode := 'tambah';
  ModeView := mvTambah;
  
  ClearFieldsAnggota;

  UpdateUXStateAnggota;
  isi_kode_anggota.SetFocus;
end;

//Petugas
procedure TForm2.tombol_tambah_data_petugasClick(Sender: TObject);
begin
  mode := 'tambah';
  ModeView := mvTambah;

  ClearFieldsPetugasKoperasi;
  LoadComboAnggota;        

  UpdateUXStatePetugasKoperasi;
  isi_kode_petugas_koperasi.SetFocus;
end;

//Simpanan
procedure TForm2.tombol_tambah_data_simpananClick(Sender: TObject);
begin
  mode := 'tambah';
  ModeView := mvTambah;

  ClearFieldsSimpanan;
  LoadComboAnggotaSimpanan;

  UpdateUXStateSimpanan;
  isi_kode_simpanan.SetFocus;
end;

//Angsuran
procedure TForm2.tombol_tambahdata_angsuranClick(Sender: TObject);
begin
  mode := 'tambah';
  ModeView := mvTambah;

  ClearFieldsAngsuran;
  LoadComboAnggotaAngsuran;

  UpdateUXStateAngsuran;
  isi_kode_angsuran.SetFocus;
end;


//DetailAngsuran
procedure TForm2.tombol_tambahdata_detail_angsuranClick(Sender: TObject);
begin
  mode := 'tambah';
  ModeView := mvTambah;

  ClearFieldsDetailAngsuran;
  HelperLoadComboAngsuran;
  HelperLockComboAngsuran(False);

  UpdateUXStateDetailAngsuran;
  pilih_kode_angsuran.SetFocus;
end;

//KategoriPinjaman
procedure TForm2.tombol_tambahdata_kategori_pinjamanClick(Sender: TObject);
begin
  mode := 'tambah';
  ModeView := mvTambah;

  ClearFieldsKategoriPinjaman;
  LoadComboNamaKategoriPinjaman;

  UpdateUXStateKategoriPinjaman;
  isi_kode_kategori_pinjaman.SetFocus;
end;

//Pinjaman
procedure TForm2.tombol_tambahdata_pinjamanClick(Sender: TObject);
begin
  mode := 'tambah';
  ModeView := mvTambah;

  ClearFieldsPinjaman;
  LoadComboAnggotaPinjaman;
  LoadComboAngsuranPinjaman;

  UpdateUXStatePinjaman;
  isi_kode_pinjaman.SetFocus;
  TampilSemuaDetailPinjaman;
end;


//=========Batas Eksekusi============

//==============================================
// Fitur Edit Data Semua Tabel
//==============================================
//Anggota
procedure TForm2.tombol_edit_data_anggotaClick(Sender: TObject);
begin
  if Trim(isi_kode_anggota.Text) = '' then
  begin
    ShowMessage('Isi dulu kode anggota');
    Exit;
  end;

  ADO_Tabel_Anggota.Close;
  ADO_Tabel_Anggota.SQL.Text :=
    'SELECT * FROM anggota WHERE id_anggota = ' +
    SqlSafeStr(isi_kode_anggota.Text);
  ADO_Tabel_Anggota.Open;

  if ADO_Tabel_Anggota.RecordCount = 0 then
  begin
    ShowMessage('Data anggota dengan kode "' + isi_kode_anggota.Text + '" tidak ditemukan.');
    TampilSemuaAnggota;
    Exit;
  end;
  // ===============================
  // SIMPAN DATA LAMA (SNAPSHOT)
  // ===============================
  DataLamaAnggota.kode :=
    ADO_Tabel_Anggota.FieldByName('id_anggota').AsString;
  DataLamaAnggota.nama :=
    ADO_Tabel_Anggota.FieldByName('nama_lengkap').AsString;
  DataLamaAnggota.alamat :=
    ADO_Tabel_Anggota.FieldByName('alamat').AsString;
  DataLamaAnggota.tmp_lahir :=
    ADO_Tabel_Anggota.FieldByName('tempat_lahir').AsString;
  DataLamaAnggota.jk :=
    ADO_Tabel_Anggota.FieldByName('jenis_kelamin').AsString;
  DataLamaAnggota.status :=
    ADO_Tabel_Anggota.FieldByName('status').AsString;
  DataLamaAnggota.telp :=
    ADO_Tabel_Anggota.FieldByName('nomor_telepon').AsString;
  DataLamaAnggota.ket :=
    ADO_Tabel_Anggota.FieldByName('keterangan').AsString;

  DataLamaAnggota.tglAda :=
    not ADO_Tabel_Anggota.FieldByName('tanggal_lahir').IsNull;

  if DataLamaAnggota.tglAda then
    DataLamaAnggota.tgl :=
      ADO_Tabel_Anggota.FieldByName('tanggal_lahir').AsDateTime;

  // kunci ID lama
  KodeAnggotaLama := DataLamaAnggota.kode;

  // ===============================
  // ISI KE FORM
  // ===============================
  isi_kode_anggota.Text := DataLamaAnggota.kode;
  isi_nama_lengkap_anggota.Text := DataLamaAnggota.nama;
  isi_alamat_anggota.Text := DataLamaAnggota.alamat;
  isi_tempat_lahir_anggota.Text := DataLamaAnggota.tmp_lahir;

  if DataLamaAnggota.tglAda then
  begin
    kalender_tanggal_lahir_anggota.Format := 'dd/MM/yyyy';
    kalender_tanggal_lahir_anggota.Date := DataLamaAnggota.tgl;
    kalender_tanggal_lahir_anggota.Checked := True;
  end
  else
  begin
    kalender_tanggal_lahir_anggota.Checked := False;
    kalender_tanggal_lahir_anggota.Format := ' ';
  end;

  pilih_jeniskelamin_anggota.Text := DataLamaAnggota.jk;
  pilih_status_anggota.Text := DataLamaAnggota.status;
  isi_nomor_telepon_anggota.Text := DataLamaAnggota.telp;
  isi_keterangan_anggota.Text := DataLamaAnggota.ket;

//===============================
//MODE
//===============================
  mode := 'edit';
  ModeView := mvEdit;
  UpdateUXStateAnggota;   // <<< KUNCI UX
end;

//Petugas
procedure TForm2.tombol_edit_data_petugasClick(Sender: TObject);
var
  IDAnggota: string;
begin
  if Trim(isi_kode_petugas_koperasi.Text) = '' then
  begin
    ShowMessage('Isi kode petugas terlebih dahulu!');
    Exit;
  end;

  ADO_Tabel_PetugasKoperasi.Close;
  ADO_Tabel_PetugasKoperasi.SQL.Text :=
    'SELECT * FROM petugas_koperasi WHERE id_petugas = ' +
    SqlSafeStr(isi_kode_petugas_koperasi.Text);
  ADO_Tabel_PetugasKoperasi.Open;

  if ADO_Tabel_PetugasKoperasi.RecordCount = 0 then
  begin
    ShowMessage('Data petugas dengan kode "' +
      isi_kode_petugas_koperasi.Text + '" tidak ditemukan.');
    TampilSemuaPetugasKoperasi;
    Exit;
  end;

  // ===============================
  // SIMPAN DATA LAMA (SNAPSHOT)
  // ===============================
  DataLamaPetugas.kode :=
    ADO_Tabel_PetugasKoperasi.FieldByName('id_petugas').AsString;
  DataLamaPetugas.nama :=
    ADO_Tabel_PetugasKoperasi.FieldByName('nama_petugas').AsString;
  DataLamaPetugas.alamat :=
    ADO_Tabel_PetugasKoperasi.FieldByName('alamat').AsString;
  DataLamaPetugas.telp :=
    ADO_Tabel_PetugasKoperasi.FieldByName('nomor_telepon').AsString;
  DataLamaPetugas.tmp_lahir :=
    ADO_Tabel_PetugasKoperasi.FieldByName('tempat_lahir').AsString;
  DataLamaPetugas.ket :=
    ADO_Tabel_PetugasKoperasi.FieldByName('keterangan').AsString;

  DataLamaPetugas.tglAda :=
    not ADO_Tabel_PetugasKoperasi.FieldByName('tanggal_lahir').IsNull;

  if DataLamaPetugas.tglAda then
    DataLamaPetugas.tgl :=
      ADO_Tabel_PetugasKoperasi.FieldByName('tanggal_lahir').AsDateTime;

  // SIMPAN ID ANGGOTA (RELASI)
  if not ADO_Tabel_PetugasKoperasi.FieldByName('id_anggota').IsNull then
    IDAnggota :=
      ADO_Tabel_PetugasKoperasi.FieldByName('id_anggota').AsString
  else
    IDAnggota := '';

  KodePetugasLama := DataLamaPetugas.kode;

  // ===============================
  // ISI KE FORM
  // ===============================
  isi_kode_petugas_koperasi.Text := DataLamaPetugas.kode;
  isi_nama_petugas.Text := DataLamaPetugas.nama;
  isi_alamat_petugas.Text := DataLamaPetugas.alamat;
  isi_tempat_lahir_petugas.Text := DataLamaPetugas.tmp_lahir;

  if DataLamaPetugas.tglAda then
  begin
    kalender_tanggal_lahir_petugas.Format := 'dd/MM/yyyy';
    kalender_tanggal_lahir_petugas.Date := DataLamaPetugas.tgl;
    kalender_tanggal_lahir_petugas.Checked := True;
  end
  else
  begin
    kalender_tanggal_lahir_petugas.Checked := False;
    kalender_tanggal_lahir_petugas.Format := ' ';
  end;

  isi_nomor_telepon_petugas.Text := DataLamaPetugas.telp;
  keterangan_petugas.Text := DataLamaPetugas.ket;

  // ===============================
  // <<< RELASI ANGGOTA
  // ===============================
  LoadComboAnggota;              // auto update data anggota
  SetComboAnggotaByID(IDAnggota); // set sesuai FK

  // ===============================
  // MODE
  // ===============================
  mode := 'edit';
  ModeView := mvEdit;
  UpdateUXStatePetugasKoperasi;
end;

//Simpanan
procedure TForm2.tombol_edit_data_simpananClick(Sender: TObject);
var
  IDAnggota: string;
begin
  if Trim(isi_kode_simpanan.Text) = '' then
  begin
    ShowMessage('Isi kode simpanan terlebih dahulu!');
    Exit;
  end;

  ADO_Tabel_Simpanan.Close;
  ADO_Tabel_Simpanan.SQL.Text :=
    'SELECT * FROM simpanan WHERE id_simpanan = ' +
    SqlSafeStr(isi_kode_simpanan.Text);
  ADO_Tabel_Simpanan.Open;

  if ADO_Tabel_Simpanan.RecordCount = 0 then
  begin
    ShowMessage('Data simpanan dengan kode "' +
      isi_kode_simpanan.Text + '" tidak ditemukan.');
    TampilSemuaSimpanan;
    Exit;
  end;

  // ===============================
  // SNAPSHOT DATA LAMA
  // ===============================
  DataLamaSimpanan.kode :=
    ADO_Tabel_Simpanan.FieldByName('id_simpanan').AsString;

  DataLamaSimpanan.nama :=
    ADO_Tabel_Simpanan.FieldByName('nama_simpanan').AsString;

  DataLamaSimpanan.besarsimpan :=
    ADO_Tabel_Simpanan.FieldByName('besar_simpanan').AsString;

  DataLamaSimpanan.ket :=
    ADO_Tabel_Simpanan.FieldByName('keterangan').AsString;

  DataLamaSimpanan.tglAda :=
    not ADO_Tabel_Simpanan.FieldByName('tanggal_simpanan').IsNull;

  if DataLamaSimpanan.tglAda then
    DataLamaSimpanan.tgl :=
      ADO_Tabel_Simpanan.FieldByName('tanggal_simpanan').AsDateTime;

  // ===============================
  // SIMPAN ID RELASI ANGGOTA
  // ===============================
  if not ADO_Tabel_Simpanan.FieldByName('id_anggota').IsNull then
    IDAnggota :=
      ADO_Tabel_Simpanan.FieldByName('id_anggota').AsString
  else
    IDAnggota := '';

  KodeSimpananLama := DataLamaSimpanan.kode;

  // ===============================
  // ISI KE FORM
  // ===============================
  isi_kode_simpanan.Text := DataLamaSimpanan.kode;
  isi_nama_simpanan.Text := DataLamaSimpanan.nama;
  isi_besaran_simpanan.Text := DataLamaSimpanan.besarsimpan;
  isi_keterangan_simpanan.Text := DataLamaSimpanan.ket;

  if DataLamaSimpanan.tglAda then
  begin
    kalender_tanggal_simpanan.Format := 'dd/MM/yyyy';
    kalender_tanggal_simpanan.Date := DataLamaSimpanan.tgl;
    kalender_tanggal_simpanan.Checked := True;
  end
  else
  begin
    kalender_tanggal_simpanan.Checked := False;
    kalender_tanggal_simpanan.Format := ' ';
  end;

  // ===============================
  // RELASI ANGGOTA
  // ===============================
  LoadComboAnggotaSimpanan;
  SetComboAnggotaSimpananByID(IDAnggota);

  // ===============================
  // MODE
  // ===============================
  mode := 'edit';
  ModeView := mvEdit;
  UpdateUXStateSimpanan;
end;

//Angsuran
procedure TForm2.tombol_editdata_angsuranClick(Sender: TObject);
begin
  if Trim(isi_kode_angsuran.Text) = '' then
  begin
    ShowMessage('Pilih data angsuran dari tabel terlebih dahulu!');
    Exit;
  end;

  // =========================
  // SNAPSHOT DATA LAMA (FIELD UTAMA)
  // =========================
  DataLamaAngsuran.kode :=
    isi_kode_angsuran.Text;

  DataLamaAngsuran.urutanangsur :=
    isi_urutan_angsuran.Text;

  DataLamaAngsuran.besarangsur :=
    isi_besaran_angsuran.Text;

  DataLamaAngsuran.ket :=
    isi_keterangan_angsuran.Text;

  DataLamaAngsuran.tglAda :=
    kalender_tanggal_pembayaran.Checked;

  if DataLamaAngsuran.tglAda then
    DataLamaAngsuran.tgl :=
      kalender_tanggal_pembayaran.Date;

  // =========================
  // SNAPSHOT RELASI YANG BOLEH
  // =========================
  DataLamaAngsuran.idAnggota :=
    GetSelectedIDAnggota;

  // =========================
  // CATAT RELASI DETAIL (READ ONLY)
  // BUKAN DATA EDIT
  // =========================
  IDDetail := GetSelectedIDDetailAngsuran;
  // hanya untuk tampilan / info
  // TIDAK ikut DataBaruAngsuran

  // =========================
  // KUNCI ID LAMA (TIDAK BOLEH BERUBAH)
  // =========================
  KodeAngsuranLama :=
    DataLamaAngsuran.kode;

  // =========================
  // SIAPKAN DATA BARU (AWAL)
  // =========================
  DataBaruAngsuran.kode         := DataLamaAngsuran.kode;
  DataBaruAngsuran.urutanangsur := DataLamaAngsuran.urutanangsur;
  DataBaruAngsuran.besarangsur  := DataLamaAngsuran.besarangsur;
  DataBaruAngsuran.ket          := DataLamaAngsuran.ket;
  DataBaruAngsuran.idAnggota    := DataLamaAngsuran.idAnggota;
  DataBaruAngsuran.tglAda       := DataLamaAngsuran.tglAda;
  DataBaruAngsuran.tgl          := DataLamaAngsuran.tgl;

  // =========================
  // MODE EDIT
  // =========================
  mode := 'edit';
  ModeView := mvEdit;
  // pastikan relasi detail tetap tampil
  SyncDetailAngsuranFromGrid;

  // =========================
  // KUNCI RELASI DETAIL
  // =========================
  pilih_kode_kategori.Enabled := False;

  UpdateUXStateAngsuran;
end;

procedure TForm2.tombol_editdata_detail_angsuranClick(Sender: TObject);
var
  IDDetail: Integer;
begin
  // =========================
  // VALIDASI DASAR
  // =========================
  if ADO_Tabel_Detail_Angsuran.IsEmpty then
  begin
    ShowMessage('Tidak ada data detail angsuran yang dipilih!');
    Exit;
  end;

  IDDetail :=
    ADO_Tabel_Detail_Angsuran
      .FieldByName('id_detail_angsuran').AsInteger;

  if IDDetail <= 0 then
  begin
    ShowMessage('ID detail angsuran tidak valid!');
    Exit;
  end;

  // =========================
  // SIMPAN ID DETAIL (KUNCI EDIT)
  // =========================
  KodeDetailAngsuranLama := IDDetail;

  // =========================
  // INIT MODE EDIT (SATU PINTU)
  // =========================
  HelperInitEditDetailAngsuran;
end;

//KategoriPinjaman
procedure TForm2.tombol_editdata_kategori_pinjamanClick(Sender: TObject);
var
  IDAktif: string;
begin
  // ===============================
  // VALIDASI: HARUS ADA ID AKTIF
  // SUMBER KEBENARAN = FIELD, BUKAN DBGRID
  // ===============================
  IDAktif := Trim(isi_kode_kategori_pinjaman.Text);

  if IDAktif = '' then
  begin
    ShowMessage('Pilih data kategori terlebih dahulu!');
    Exit;
  end;

  // ===============================
  // JIKA SUDAH MODE EDIT ? STOP
  // ===============================
  if ModeView = mvEdit then
    Exit;

  // ===============================
  // SINKRONKAN DATA LAMA (AMAN)
  // ===============================
  IDKategoriLama   := IDAktif;
  NamaKategoriLama := Trim(isi_kode_namapinjaman.Text);

  // ===============================
  // MASUK MODE EDIT
  // ===============================
  mode     := 'edit';
  ModeView := mvEdit;

  // ===============================
  // LOAD RELASI COMBO
  // ===============================
  LoadComboNamaKategoriPinjaman;

  // Kunci nama lama ke ComboBox
  isi_kode_namapinjaman.ItemIndex :=
    isi_kode_namapinjaman.Items.IndexOf(NamaKategoriLama);

  if isi_kode_namapinjaman.ItemIndex = -1 then
    isi_kode_namapinjaman.Text := NamaKategoriLama;

  // Fokus ke ID (tradisional, rapi)
  isi_kode_kategori_pinjaman.SetFocus;

  UpdateUXStateKategoriPinjaman;
end;


{
procedure TForm2.tombol_editdata_kategori_pinjamanClick(Sender: TObject);
var
  IDLama, IDBaru: string;
  NamaLama, NamaBaru: string;
  IDBerubah, NamaBerubah: Boolean;
  Jenis: TJenisPerubahanKategori;
begin
  // ===============================
  // VALIDASI DASAR
  // ===============================
  if Trim(IDKategoriLama) = '' then
  begin
    ShowMessage('Pilih data kategori terlebih dahulu!');
    Exit;
  end;
  // ===================================
  // MASUK MODE EDIT DULU
  // ===================================
  if ModeView <> mvEdit then
  begin
    LoadComboNamaKategoriPinjaman
    isi_kode_namapinjaman.ItemIndex :=
    isi_kode_namapinjaman.Items.IndexOf(NamaKategoriLama);

    if isi_kode_namapinjaman.ItemIndex = -1 then
    isi_kode_namapinjaman.Text := NamaKategoriLama;
    ModeView := mvEdit;
    mode := 'edit';
    UpdateUXStateKategoriPinjaman;
    Exit;
  end;

  IDLama   := IDKategoriLama;
  IDBaru   := Trim(isi_kode_kategori_pinjaman.Text);
  NamaBaru := Trim(isi_kode_namapinjaman.Text);

  // ===============================
  // DATA LAMA
  // ===============================
  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT nama_kategori FROM kategori_pinjaman ' +
    'WHERE id_kategori_pinjaman = ' + SqlSafeStr(IDLama);
  QTemp.Open;

  if QTemp.IsEmpty then
  begin
    ShowMessage('Data kategori tidak ditemukan!');
    Exit;
  end;

  NamaLama := QTemp.FieldByName('nama_kategori').AsString;

  // ===============================
  // DETEKSI PERUBAHAN
  // ===============================
  IDBerubah   := IDLama <> IDBaru;
  NamaBerubah := NamaLama <> NamaBaru;

  // ? TIDAK ADA PERUBAHAN ? SELESAI
  if not IDBerubah and not NamaBerubah then
  begin
    ShowMessage('Tidak ada perubahan data');
    Exit;
  end;

  // ===============================
  // VALIDASI DUPLIKASI (HANYA JIKA BERUBAH!)
  // ===============================
  if IDBerubah then
    if KategoriIDSudahAda(IDBaru, IDLama) then
    begin
      ShowMessage('ID kategori sudah digunakan!');
      Exit;
    end;

  if NamaBerubah then
    if NamaPinjamanSudahDipakai(NamaBaru, IDLama) then
    begin
      ShowMessage('Nama pinjaman sudah digunakan kategori lain!');
      Exit;
    end;

  // ===============================
  // UPDATE
  // ===============================
  QTemp.Close;
  QTemp.SQL.Text :=
    'UPDATE kategori_pinjaman SET ' +
    'id_kategori_pinjaman = ' + SqlSafeStr(IDBaru) + ', ' +
    'nama_kategori = ' + SqlSafeStr(NamaBaru) +
    ' WHERE id_kategori_pinjaman = ' + SqlSafeStr(IDLama);
  QTemp.ExecSQL;

  // ===============================
  // HASIL
  // ===============================
  Jenis := KlasifikasiPerubahanKategori(IDBerubah, NamaBerubah);
  ShowMessage(PesanHasilEditKategori(Jenis));


  IDKategoriLama := '';
  mode := '';
  ModeView := mvLihat;
  UpdateUXStateKategoriPinjaman;
end;
}



procedure TForm2.tombol_editdata_pinjamanClick(Sender: TObject);
//var
  //IDAnggota  : string;
  //IDAngsuran : string;
begin
  if Trim(isi_kode_pinjaman.Text) = '' then
  begin
    ShowMessage('Isi kode pinjaman terlebih dahulu!');
    Exit;
  end;
  TampilSemuaDetailPinjaman;

  // ===============================
  // AMBIL DATA DARI DB
  // ===============================
  ADO_Tabel_Pinjaman.Close;
  ADO_Tabel_Pinjaman.SQL.Text :=
    'SELECT * FROM pinjaman WHERE id_pinjaman = ' +
    SqlSafeStr(isi_kode_pinjaman.Text);
  ADO_Tabel_Pinjaman.Open;

  if ADO_Tabel_Pinjaman.RecordCount = 0 then
  begin
    ShowMessage('Data pinjaman tidak ditemukan.');
    TampilSemuaDetailPinjaman;
    Exit;
  end;

  // ===============================
  // SNAPSHOT DATA LAMA
  // ===============================
  DataLamaPinjaman.id :=
    ADO_Tabel_Pinjaman.FieldByName('id_pinjaman').AsString;

  DataLamaPinjaman.nama :=
    ADO_Tabel_Pinjaman.FieldByName('nama_pinjaman').AsString;

  DataLamaPinjaman.besarpinjam :=
    ADO_Tabel_Pinjaman.FieldByName('besaran_pinjaman').AsString;

  DataLamaPinjaman.ket :=
    ADO_Tabel_Pinjaman.FieldByName('keterangan').AsString;

  // ---- RELASI LAMA
  if not ADO_Tabel_Pinjaman.FieldByName('id_anggota').IsNull then
    DataLamaPinjaman.idAnggota :=
      ADO_Tabel_Pinjaman.FieldByName('id_anggota').AsString
  else
    DataLamaPinjaman.idAnggota := '';

  if not ADO_Tabel_Pinjaman.FieldByName('id_angsuran').IsNull then
    DataLamaPinjaman.idAngsuran :=
      ADO_Tabel_Pinjaman.FieldByName('id_angsuran').AsString
  else
    DataLamaPinjaman.idAngsuran := '';

  // ---- TANGGAL
  DataLamaPinjaman.tglPengajuanAda :=
    not ADO_Tabel_Pinjaman.FieldByName('tanggal_pengajuan').IsNull;
  if DataLamaPinjaman.tglPengajuanAda then
    DataLamaPinjaman.tglPengajuan :=
      ADO_Tabel_Pinjaman.FieldByName('tanggal_pengajuan').AsDateTime;

  DataLamaPinjaman.tglPenyerahanAda :=
    not ADO_Tabel_Pinjaman.FieldByName('tanggal_penyetujuan').IsNull;
  if DataLamaPinjaman.tglPenyerahanAda then
    DataLamaPinjaman.tglPenyerahan :=
      ADO_Tabel_Pinjaman.FieldByName('tanggal_penyetujuan').AsDateTime;

  DataLamaPinjaman.tglHitungAda :=
    not ADO_Tabel_Pinjaman.FieldByName('tanggal_peminjaman').IsNull;
  if DataLamaPinjaman.tglHitungAda then
    DataLamaPinjaman.tglHitung :=
      ADO_Tabel_Pinjaman.FieldByName('tanggal_peminjaman').AsDateTime;

  DataLamaPinjaman.tglPelunasanAda :=
    not ADO_Tabel_Pinjaman.FieldByName('tanggal_pelunasan').IsNull;
  if DataLamaPinjaman.tglPelunasanAda then
    DataLamaPinjaman.tglPelunasan :=
      ADO_Tabel_Pinjaman.FieldByName('tanggal_pelunasan').AsDateTime;

  // ===============================
  // ISI FORM
  // ===============================
  isi_kode_pinjaman.Text := DataLamaPinjaman.id;
  isi_nama_pinjaman.Text := DataLamaPinjaman.nama;
  isi_besaran_pinjaman.Text := DataLamaPinjaman.besarpinjam;
  isi_keterangan_pinjaman.Text := DataLamaPinjaman.ket;

  kalender_tanggal_pengajuan.Checked := DataLamaPinjaman.tglPengajuanAda;
  if DataLamaPinjaman.tglPengajuanAda then
    kalender_tanggal_pengajuan.Date := DataLamaPinjaman.tglPengajuan;

  kaleneder_tanggal_penyerahan_pinjaman.Checked :=
    DataLamaPinjaman.tglPenyerahanAda;
  if DataLamaPinjaman.tglPenyerahanAda then
    kaleneder_tanggal_penyerahan_pinjaman.Date :=
      DataLamaPinjaman.tglPenyerahan;

  kalender_tanggal_pinjaman_dihitung.Checked :=
    DataLamaPinjaman.tglHitungAda;
  if DataLamaPinjaman.tglHitungAda then
    kalender_tanggal_pinjaman_dihitung.Date :=
      DataLamaPinjaman.tglHitung;

  kalender_tanggal_pelunasan.Checked :=
    DataLamaPinjaman.tglPelunasanAda;
  if DataLamaPinjaman.tglPelunasanAda then
    kalender_tanggal_pelunasan.Date :=
      DataLamaPinjaman.tglPelunasan;

  // ===============================
  // LOAD + SET RELASI
  // ===============================
  LoadComboAnggotaPinjaman;
  SetComboAnggotaPinjamanByID(DataLamaPinjaman.idAnggota);


  LoadComboAngsuranPinjaman;
  pilih_kode_angsuran_pinjaman.ItemIndex :=
    pilih_kode_angsuran_pinjaman.Items.IndexOf(DataLamaPinjaman.idAngsuran);

  // ===============================
  // MODE EDIT
  // ===============================
  mode := 'edit';
  ModeView := mvEdit;
  UpdateUXStatePinjaman;
end;

//==========================================
// Fitur Simpan Perubahan Data
//==========================================
//Anggota
procedure TForm2.tombol_simpan_data_anggotaClick(Sender: TObject);
var
  kodeBaru: string;
  IDBerubah, DataBerubah: Boolean;
begin
  if CekInputKosongAnggota then Exit;

  kodeBaru := isi_kode_anggota.Text;

  // ======================
  // MODE TAMBAH
  // ======================
  if mode = 'tambah' then
  begin
    if CekDuplikasiKodeAnggota(kodeBaru) then
    begin
      ShowMessage('Kode anggota sudah digunakan!');
      isi_kode_anggota.SetFocus;
      Exit;
    end;

    ADO_Tabel_Anggota.Close;
    ADO_Tabel_Anggota.SQL.Clear;
    ADO_Tabel_Anggota.SQL.Text :=
      'INSERT INTO anggota VALUES (' +
      SqlSafeStr(kodeBaru) + ', ' +
      SqlSafeStr(isi_nama_lengkap_anggota.Text) + ', ' +
      SqlSafeStr(isi_alamat_anggota.Text) + ', ' +
      SqlSafeStr(isi_tempat_lahir_anggota.Text) + ', ';

    if kalender_tanggal_lahir_anggota.Checked then
      ADO_Tabel_Anggota.SQL.Text :=
        ADO_Tabel_Anggota.SQL.Text +
        SqlSafeStr(FormatTanggal(kalender_tanggal_lahir_anggota.Date)) + ', '
    else
      ADO_Tabel_Anggota.SQL.Text :=
        ADO_Tabel_Anggota.SQL.Text + 'NULL, ';

    ADO_Tabel_Anggota.SQL.Text :=
      ADO_Tabel_Anggota.SQL.Text +
      SqlSafeStr(pilih_jeniskelamin_anggota.Text) + ', ' +
      SqlSafeStr(pilih_status_anggota.Text) + ', ' +
      SqlSafeStr(isi_nomor_telepon_anggota.Text) + ', ' +
      SqlSafeStr(isi_keterangan_anggota.Text) + ')';

    try
      ADO_Tabel_Anggota.ExecSQL;
      ShowMessage('Data anggota berhasil ditambahkan');
    except
      on E: Exception do
      begin
        ShowMessage('Gagal menyimpan data:'#13 + E.Message);
        Exit;
      end;
    end;
  end

  // ======================
  // MODE EDIT
  // ======================
  else if mode = 'edit' then
  begin
    IDBerubah   := kodeBaru <> KodeAnggotaLama;
    DataBerubah := AdaPerubahanAnggota;

    if (not IDBerubah) and (not DataBerubah) then
    begin
      ShowMessage('Tidak ada data yang diubah');
      Exit;
    end;
	
	if (KodeBaru <> KodeAnggotaLama) and AnggotaMasihDipakai(KodeAnggotaLama) then
    begin
       ShowMessage('ID Anggota tidak bisa diubah karena masih digunakan!');
    Exit;
    end;


    // Validasi khusus jika ID berubah
    if IDBerubah then
      if not FiturEditKodeAnggota(KodeAnggotaLama, kodeBaru) then Exit;

    ADO_Tabel_Anggota.Close;
    ADO_Tabel_Anggota.SQL.Clear;

    // ======================
    // UPDATE TANPA UBAH PK
    // ======================
    if not IDBerubah then
    begin
      ADO_Tabel_Anggota.SQL.Text :=
        'UPDATE anggota SET ' +
        'nama_lengkap=' + SqlSafeStr(isi_nama_lengkap_anggota.Text) + ', ' +
        'alamat=' + SqlSafeStr(isi_alamat_anggota.Text) + ', ' +
        'tempat_lahir=' + SqlSafeStr(isi_tempat_lahir_anggota.Text) + ', ';

      if kalender_tanggal_lahir_anggota.Checked then
        ADO_Tabel_Anggota.SQL.Text :=
          ADO_Tabel_Anggota.SQL.Text +
          'tanggal_lahir=' +
          SqlSafeStr(FormatTanggal(kalender_tanggal_lahir_anggota.Date)) + ', '
      else
        ADO_Tabel_Anggota.SQL.Text :=
          ADO_Tabel_Anggota.SQL.Text + 'tanggal_lahir=NULL, ';

      ADO_Tabel_Anggota.SQL.Text :=
        ADO_Tabel_Anggota.SQL.Text +
        'jenis_kelamin=' + SqlSafeStr(pilih_jeniskelamin_anggota.Text) + ', ' +
        'status=' + SqlSafeStr(pilih_status_anggota.Text) + ', ' +
        'nomor_telepon=' + SqlSafeStr(isi_nomor_telepon_anggota.Text) + ', ' +
        'keterangan=' + SqlSafeStr(isi_keterangan_anggota.Text) +
        ' WHERE id_anggota=' + SqlSafeStr(KodeAnggotaLama);
    end

    // ======================
    // UPDATE DENGAN UBAH PK
    // ======================
    else
    begin
      ADO_Tabel_Anggota.SQL.Text :=
        'UPDATE anggota SET ' +
        'id_anggota=' + SqlSafeStr(kodeBaru) + ', ' +
        'nama_lengkap=' + SqlSafeStr(isi_nama_lengkap_anggota.Text) + ', ' +
        'alamat=' + SqlSafeStr(isi_alamat_anggota.Text) + ', ' +
        'tempat_lahir=' + SqlSafeStr(isi_tempat_lahir_anggota.Text) + ', ';

      if kalender_tanggal_lahir_anggota.Checked then
        ADO_Tabel_Anggota.SQL.Text :=
          ADO_Tabel_Anggota.SQL.Text +
          'tanggal_lahir=' +
          SqlSafeStr(FormatTanggal(kalender_tanggal_lahir_anggota.Date)) + ', '
      else
        ADO_Tabel_Anggota.SQL.Text :=
          ADO_Tabel_Anggota.SQL.Text + 'tanggal_lahir=NULL, ';

      ADO_Tabel_Anggota.SQL.Text :=
        ADO_Tabel_Anggota.SQL.Text +
        'jenis_kelamin=' + SqlSafeStr(pilih_jeniskelamin_anggota.Text) + ', ' +
        'status=' + SqlSafeStr(pilih_status_anggota.Text) + ', ' +
        'nomor_telepon=' + SqlSafeStr(isi_nomor_telepon_anggota.Text) + ', ' +
        'keterangan=' + SqlSafeStr(isi_keterangan_anggota.Text) +
        ' WHERE id_anggota=' + SqlSafeStr(KodeAnggotaLama);
    end;

    try
      ADO_Tabel_Anggota.ExecSQL;

      if IDBerubah and DataBerubah then
        ShowMessage('ID dan data anggota berhasil diperbarui')
      else if IDBerubah then
        ShowMessage('ID anggota berhasil diperbarui')
      else
        ShowMessage('Data anggota berhasil diperbarui');
    except
      on E: Exception do
      begin
        ShowMessage('Gagal memperbarui data:'#13 + E.Message);
        Exit;
      end;
    end;
  end;

  // ======================
  // FINALISASI
  // ======================
  RefreshGridAnggota;
  ClearFieldsAnggota;
  mode := '';
  ModeView := mvNormal;
  UpdateUXStateAnggota;
end;


//Petugas
procedure TForm2.tombol_simpan_data_petugasClick(Sender: TObject);
var
  kodeBaru       : string;
  IDAnggota      : string;
  IDBerubah      : Boolean;
  DataBerubah    : Boolean;
  RelasiBerubah  : Boolean;
  JenisPerubahan : TJenisPerubahanPetugas;
begin
  // ======================
  // VALIDASI INPUT UMUM
  // ======================
  if CekInputKosongPetugasKoperasi then Exit;

  kodeBaru  := Trim(isi_kode_petugas_koperasi.Text);
  IDAnggota := GetSelectedIDAnggota; // RELASI BARU (ComboBox)

  // =====================================================
  // MODE TAMBAH
  // =====================================================
  if mode = 'tambah' then
  begin
    // ---- CEK DUPLIKASI ID PETUGAS ----
    if CekDuplikasiKodePetugasKoperasi(kodeBaru) then
    begin
      ShowMessage('Kode petugas sudah digunakan!');
      isi_kode_petugas_koperasi.SetFocus;
      Exit;
    end;

    // ---- CEK RELASI ANGGOTA (ANTI DOBEL) ----
    if AnggotaSudahDipakaiPetugasLain(IDAnggota, '') then
    begin
      ShowMessage(
        'Data anggota tersebut sudah digunakan oleh petugas lain!'
      );
      Exit;
    end;

    // ---- INSERT DATA ----
    ADO_Tabel_PetugasKoperasi.Close;
    ADO_Tabel_PetugasKoperasi.SQL.Clear;
    ADO_Tabel_PetugasKoperasi.SQL.Text :=
      'INSERT INTO petugas_koperasi ' +
      '(id_petugas, nama_petugas, alamat, nomor_telepon, tempat_lahir, ' +
      'tanggal_lahir, keterangan, id_anggota) VALUES (' +
      SqlSafeStr(kodeBaru) + ', ' +
      SqlSafeStr(isi_nama_petugas.Text) + ', ' +
      SqlSafeStr(isi_alamat_petugas.Text) + ', ' +
      SqlSafeStr(isi_nomor_telepon_petugas.Text) + ', ' +
      SqlSafeStr(isi_tempat_lahir_petugas.Text) + ', ';

    if kalender_tanggal_lahir_petugas.Checked then
      ADO_Tabel_PetugasKoperasi.SQL.Text :=
        ADO_Tabel_PetugasKoperasi.SQL.Text +
        SqlSafeStr(
          FormatTanggal(kalender_tanggal_lahir_petugas.Date)
        ) + ', '
    else
      ADO_Tabel_PetugasKoperasi.SQL.Text :=
        ADO_Tabel_PetugasKoperasi.SQL.Text + 'NULL, ';

    ADO_Tabel_PetugasKoperasi.SQL.Text :=
      ADO_Tabel_PetugasKoperasi.SQL.Text +
      SqlSafeStr(keterangan_petugas.Text) + ', ';

    if IDAnggota <> '' then
      ADO_Tabel_PetugasKoperasi.SQL.Text :=
        ADO_Tabel_PetugasKoperasi.SQL.Text +
        SqlSafeStr(IDAnggota) + ')'
    else
      ADO_Tabel_PetugasKoperasi.SQL.Text :=
        ADO_Tabel_PetugasKoperasi.SQL.Text + 'NULL)';

    try
      ADO_Tabel_PetugasKoperasi.ExecSQL;
      ShowMessage('Data petugas berhasil ditambahkan');
    except
      on E: Exception do
      begin
        ShowMessage('Gagal menyimpan data:'#13 + E.Message);
        Exit;
      end;
    end;
  end

  // =====================================================
  // MODE EDIT
  // =====================================================
else if mode = 'edit' then
begin
  // ---- DETEKSI PERUBAHAN ----
  IDBerubah     := kodeBaru <> KodePetugasLama;
  DataBerubah   := AdaPerubahanPetugasKoperasi;
  RelasiBerubah :=
    RelasiAnggotaBerubah(IDAnggotaLama, IDAnggota);

  //  BENAR-BENAR TIDAK ADA PERUBAHAN
  if (not DataBerubah) and (not RelasiBerubah) then
  begin
    ShowMessage('Tidak ada data petugas yang diubah');
    Exit;
  end;

  // ---- VALIDASI RELASI (ANTI 1 ANGGOTA 2 PETUGAS) ----
  if RelasiBerubah then
  begin
    if AnggotaSudahDipakaiPetugasLain(
         IDAnggota,
         KodePetugasLama
       ) then
    begin
      ShowMessage(
        'Data anggota tersebut sudah digunakan oleh petugas lain!'
      );
      Exit;
    end;
  end;

  // ---- VALIDASI KHUSUS ID ----
  if IDBerubah then
  begin
    if RelasiPetugasSedangDipakai(KodePetugasLama) then
    begin
      ShowMessage(
        'ID petugas tidak dapat diubah karena sudah dipakai data lain'
      );
      Exit;
    end;

    if not FiturEditKodePetugasKoperasi(
         KodePetugasLama, kodeBaru
       ) then Exit;
  end;
  
  JenisPerubahan :=
  KlasifikasiPerubahanPetugas(
    IDBerubah,
    DataBerubah,
    RelasiBerubah
  );

  // ---- UPDATE DATA ----
  ADO_Tabel_PetugasKoperasi.Close;
  ADO_Tabel_PetugasKoperasi.SQL.Clear;
  ADO_Tabel_PetugasKoperasi.SQL.Text :=
    'UPDATE petugas_koperasi SET ' +
    'id_petugas=' + SqlSafeStr(kodeBaru) + ', ' +
    'nama_petugas=' + SqlSafeStr(isi_nama_petugas.Text) + ', ' +
    'alamat=' + SqlSafeStr(isi_alamat_petugas.Text) + ', ' +
    'nomor_telepon=' + SqlSafeStr(isi_nomor_telepon_petugas.Text) + ', ' +
    'tempat_lahir=' + SqlSafeStr(isi_tempat_lahir_petugas.Text) + ', ';

  if kalender_tanggal_lahir_petugas.Checked then
    ADO_Tabel_PetugasKoperasi.SQL.Text :=
      ADO_Tabel_PetugasKoperasi.SQL.Text +
      'tanggal_lahir=' +
      SqlSafeStr(
        FormatTanggal(kalender_tanggal_lahir_petugas.Date)
      ) + ', '
  else
    ADO_Tabel_PetugasKoperasi.SQL.Text :=
      ADO_Tabel_PetugasKoperasi.SQL.Text +
      'tanggal_lahir=NULL, ';

  ADO_Tabel_PetugasKoperasi.SQL.Text :=
    ADO_Tabel_PetugasKoperasi.SQL.Text +
    'keterangan=' + SqlSafeStr(keterangan_petugas.Text) + ', ';

  if IDAnggota <> '' then
    ADO_Tabel_PetugasKoperasi.SQL.Text :=
      ADO_Tabel_PetugasKoperasi.SQL.Text +
      'id_anggota=' + SqlSafeStr(IDAnggota)
  else
    ADO_Tabel_PetugasKoperasi.SQL.Text :=
      ADO_Tabel_PetugasKoperasi.SQL.Text +
      'id_anggota=NULL';

  ADO_Tabel_PetugasKoperasi.SQL.Text :=
    ADO_Tabel_PetugasKoperasi.SQL.Text +
    ' WHERE id_petugas=' + SqlSafeStr(KodePetugasLama);

  try
    ADO_Tabel_PetugasKoperasi.ExecSQL;
    ShowMessage(PesanHasilEditPetugas(JenisPerubahan));
  except
    on E: Exception do
    begin
      ShowMessage('Gagal memperbarui data:'#13 + E.Message);
      Exit;
    end;
  end;
end;


  // =====================================================
  // FINALISASI
  // =====================================================
  RefreshGridPetugasKoperasi;
  RefreshGridAnggota;
  ClearFieldsPetugasKoperasi;
  mode := '';
  ModeView := mvNormal;
  UpdateUXStatePetugasKoperasi;
end;

//Simpanan
procedure TForm2.tombol_simpan_data_simpananClick(Sender: TObject);
var
  kodeBaru       : string;
  IDAnggota      : string;
  IDBerubah      : Boolean;
  DataBerubah    : Boolean;
  RelasiBerubah  : Boolean;
  JenisPerubahan : TJenisPerubahanSimpanan;
begin
  // ======================
  // VALIDASI INPUT
  // ======================
  if CekInputKosongSimpananKoperasi then Exit;

  kodeBaru  := Trim(isi_kode_simpanan.Text);
  IDAnggota := GetSelectedIDAnggotaSimpanan;

  // =====================================================
  // MODE TAMBAH
  // =====================================================
  if mode = 'tambah' then
  begin
    if CekDuplikasiKodeSimpanan(kodeBaru) then
    begin
      ShowMessage('Kode simpanan sudah digunakan!');
      isi_kode_simpanan.SetFocus;
      Exit;
    end;

    if (IDAnggota <> '') and
       AnggotaSudahDipakaiSimpananLain(IDAnggota,'') then
    begin
      ShowMessage('Anggota tersebut sudah dimiliki simpanan lain!');
      Exit;
    end;

    ADO_Tabel_Simpanan.Close;
    ADO_Tabel_Simpanan.SQL.Clear;
    ADO_Tabel_Simpanan.SQL.Text :=
      'INSERT INTO simpanan ' +
      '(id_simpanan, nama_simpanan, id_anggota, tanggal_simpanan, ' +
      'besar_simpanan, keterangan) VALUES (' +
      SqlSafeStr(kodeBaru) + ', ' +
      SqlSafeStr(isi_nama_simpanan.Text) + ', ';

    if IDAnggota <> '' then
      ADO_Tabel_Simpanan.SQL.Text :=
        ADO_Tabel_Simpanan.SQL.Text + SqlSafeStr(IDAnggota) + ', '
    else
      ADO_Tabel_Simpanan.SQL.Text :=
        ADO_Tabel_Simpanan.SQL.Text + 'NULL, ';

    if kalender_tanggal_simpanan.Checked then
      ADO_Tabel_Simpanan.SQL.Text :=
        ADO_Tabel_Simpanan.SQL.Text +
        SqlSafeStr(FormatTanggal(kalender_tanggal_simpanan.Date)) + ', '
    else
      ADO_Tabel_Simpanan.SQL.Text :=
        ADO_Tabel_Simpanan.SQL.Text + 'NULL, ';

    ADO_Tabel_Simpanan.SQL.Text :=
      ADO_Tabel_Simpanan.SQL.Text +
      SqlSafeStr(isi_besaran_simpanan.Text) + ', ' +
      SqlSafeStr(isi_keterangan_simpanan.Text) + ')';

    try
      ADO_Tabel_Simpanan.ExecSQL;
      ShowMessage('Data simpanan berhasil ditambahkan');
    except
      on E: Exception do
      begin
        ShowMessage('Gagal menyimpan:'#13 + E.Message);
        Exit;
      end;
    end;
  end

  // =====================================================
  // MODE EDIT
  // =====================================================
else if mode = 'edit' then
begin
  // ===============================
  // DETEKSI PERUBAHAN
  // ===============================
  IDBerubah     := kodeBaru <> KodeSimpananLama;
  DataBerubah   := AdaPerubahanSimpananKoperasi; // TANPA cek PK
  RelasiBerubah := RelasiAnggotaSimpananBerubah(
                     IDAnggotaLama, IDAnggota
                   );

  // ===============================
  // TIDAK ADA PERUBAHAN SAMA SEKALI
  // ===============================
  if (not IDBerubah) and
     (not DataBerubah) and
     (not RelasiBerubah) then
  begin
    ShowMessage('Tidak ada data yang diubah');
    Exit;
  end;

  // ===============================
  // VALIDASI PERUBAHAN ID
  // ===============================
  if IDBerubah then
    if not FiturEditKodeSimpanan(
         KodeSimpananLama, kodeBaru
       ) then Exit;

  // ===============================
  // VALIDASI RELASI ANGGOTA
  // ===============================
  if RelasiBerubah then
    if (IDAnggota <> '') and
       AnggotaSudahDipakaiSimpananLain(
         IDAnggota,
         KodeSimpananLama
       ) then
    begin
      ShowMessage(
        'Data Anggota tersebut sudah dimiliki simpanan lain!'
      );
      Exit;
    end;

  // ===============================
  // KLASIFIKASI (UNTUK PESAN SAJA)
  // ===============================
  JenisPerubahan :=
    KlasifikasiPerubahanSimpanan(
      IDBerubah,
      DataBerubah,
      RelasiBerubah
    );

  // ===============================
  // UPDATE DATA
  // ===============================
  ADO_Tabel_Simpanan.Close;
  ADO_Tabel_Simpanan.SQL.Clear;
  ADO_Tabel_Simpanan.SQL.Text :=
    'UPDATE simpanan SET ' +
    'id_simpanan=' + SqlSafeStr(kodeBaru) + ', ' +
    'nama_simpanan=' + SqlSafeStr(isi_nama_simpanan.Text) + ', ';

  if IDAnggota <> '' then
    ADO_Tabel_Simpanan.SQL.Text :=
      ADO_Tabel_Simpanan.SQL.Text +
      'id_anggota=' + SqlSafeStr(IDAnggota) + ', '
  else
    ADO_Tabel_Simpanan.SQL.Text :=
      ADO_Tabel_Simpanan.SQL.Text +
      'id_anggota=NULL, ';

  if kalender_tanggal_simpanan.Checked then
    ADO_Tabel_Simpanan.SQL.Text :=
      ADO_Tabel_Simpanan.SQL.Text +
      'tanggal_simpanan=' +
      SqlSafeStr(FormatTanggal(kalender_tanggal_simpanan.Date)) + ', '
  else
    ADO_Tabel_Simpanan.SQL.Text :=
      ADO_Tabel_Simpanan.SQL.Text +
      'tanggal_simpanan=NULL, ';

  ADO_Tabel_Simpanan.SQL.Text :=
    ADO_Tabel_Simpanan.SQL.Text +
    'besar_simpanan=' +
    SqlSafeStr(isi_besaran_simpanan.Text) + ', ' +
    'keterangan=' +
    SqlSafeStr(isi_keterangan_simpanan.Text) +
    ' WHERE id_simpanan=' +
    SqlSafeStr(KodeSimpananLama);

  try
    ADO_Tabel_Simpanan.ExecSQL;
    ShowMessage(PesanHasilEditSimpanan(JenisPerubahan));
  except
    on E: Exception do
    begin
      ShowMessage('Gagal update:'#13 + E.Message);
      Exit;
    end;
  end;
end;


  // =====================================================
  // FINALISASI
  // =====================================================
  RefreshGridSimpanan;
  RefreshGridAnggota;
  ClearFieldsSimpanan;
  mode := '';
  ModeView := mvNormal;
  UpdateUXStateSimpanan;
end;


//Angsuran
procedure TForm2.tombol_simpandata_angsuranClick(Sender: TObject);
var
  kodeBaru     : string;
  IDAnggota    : string;
  DataBerubah  : Boolean;
  IDBerubah    : Boolean;
begin
  // ======================
  // VALIDASI DASAR
  // ======================
  if CekInputKosongAngsuran then Exit;

  kodeBaru  := Trim(isi_kode_angsuran.Text);
  IDAnggota := GetSelectedIDAnggotaAngsuran;

  // ======================================================
  // MODE TAMBAH
  // ======================================================
  if mode = 'tambah' then
  begin
    // Cek ID duplikat
    ADO_Tabel_Angsuran.Close;
    ADO_Tabel_Angsuran.SQL.Text :=
      'SELECT id_angsuran FROM angsuran WHERE id_angsuran=' +
      SqlSafeStr(kodeBaru);
    ADO_Tabel_Angsuran.Open;

    if not ADO_Tabel_Angsuran.Eof then
    begin
      ShowMessage('Kode angsuran sudah digunakan!');
      Exit;
    end;

    // Cek relasi anggota ganda
    if AnggotaDipakaiAngsuranLain(IDAnggota, '') then
    begin
      ShowMessage('Anggota sudah memiliki angsuran lain!');
	  TampilSemuaAngsuran;
      Exit;
    end;

    // INSERT
    ADO_Tabel_Angsuran.Close;
    ADO_Tabel_Angsuran.SQL.Clear;
    ADO_Tabel_Angsuran.SQL.Text :=
      'INSERT INTO angsuran (' +
      'id_angsuran, id_anggota, tanggal_pembayaran, ' +
      'angsuran_ke, besaran_angsuran, keterangan) VALUES (' +
      SqlSafeStr(kodeBaru) + ', ';

    if IDAnggota <> '' then
      ADO_Tabel_Angsuran.SQL.Text :=
        ADO_Tabel_Angsuran.SQL.Text + SqlSafeStr(IDAnggota) + ', '
    else
      ADO_Tabel_Angsuran.SQL.Text :=
        ADO_Tabel_Angsuran.SQL.Text + 'NULL, ';

    if kalender_tanggal_pembayaran.Checked then
      ADO_Tabel_Angsuran.SQL.Text :=
        ADO_Tabel_Angsuran.SQL.Text +
        SqlSafeStr(FormatTanggal(kalender_tanggal_pembayaran.Date)) + ', '
    else
      ADO_Tabel_Angsuran.SQL.Text :=
        ADO_Tabel_Angsuran.SQL.Text + 'NULL, ';

    ADO_Tabel_Angsuran.SQL.Text :=
      ADO_Tabel_Angsuran.SQL.Text +
      SqlSafeStr(isi_urutan_angsuran.Text) + ', ' +
      SqlSafeStr(isi_besaran_angsuran.Text) + ', ' +
      SqlSafeStr(isi_keterangan_angsuran.Text) + ')';

    ADO_Tabel_Angsuran.ExecSQL;
    ShowMessage('Data angsuran berhasil disimpan');
  end

  // ======================================================
  // MODE EDIT
  // ======================================================
  else if mode = 'edit' then
  begin
    IDBerubah := kodeBaru <> KodeAngsuranLama;

    // ----------------------
    // LARANG UBAH ID JIKA ADA RELASI
    // ----------------------
    if (KodeBaru <> KodeAngsuranLama) and
      AngsuranDipakaiDetail(KodeAngsuranLama) then
       begin
        ShowMessage('ID angsuran tidak bisa diubah karena masih memiliki detail angsuran!');
      Exit;
     end;

    if (KodeBaru <> KodeAngsuranLama) and
      CekRelasiAngsuranKePinjaman(KodeAngsuranLama) then
       begin
        ShowMessage('ID angsuran tidak bisa diubah karena masih digunakan oleh data pinjaman!');
      Exit;
     end;


    if IDBerubah then
    begin
       ADO_Tabel_Angsuran.Close;
       ADO_Tabel_Angsuran.SQL.Text :=
       'SELECT id_angsuran FROM angsuran WHERE id_angsuran=' +
       SqlSafeStr(kodeBaru);
       ADO_Tabel_Angsuran.Open;

    if not ADO_Tabel_Angsuran.Eof then
      begin
         ShowMessage('Kode angsuran sudah digunakan!');
      Exit;
      end;
    end;


    // ----------------------
    // CEK RELASI ANGGOTA GANDA
    // ----------------------
    if AnggotaDipakaiAngsuranLain(IDAnggota, KodeAngsuranLama) then
    begin
      ShowMessage('Anggota sudah digunakan oleh angsuran lain!');
      Exit;
    end;

    // ----------------------
    // CEK PERUBAHAN DATA
    // ----------------------
    DataBerubah :=
      IDBerubah or
      (isi_urutan_angsuran.Text <> DataLamaAngsuran.urutanangsur) or
      (isi_besaran_angsuran.Text <> DataLamaAngsuran.besarangsur) or
      (isi_keterangan_angsuran.Text <> DataLamaAngsuran.ket) or
      (IDAnggota <> DataLamaAngsuran.idAnggota) or
      (kalender_tanggal_pembayaran.Checked <> DataLamaAngsuran.tglAda);

    if not DataBerubah then
    begin
      ShowMessage('Tidak ada perubahan data.');
      Exit;
    end;

    // ----------------------
    // UPDATE DATA
    // ----------------------
    ADO_Tabel_Angsuran.Close;
    ADO_Tabel_Angsuran.SQL.Clear;
    ADO_Tabel_Angsuran.SQL.Text :=
      'UPDATE angsuran SET ' +
      'id_angsuran=' + SqlSafeStr(kodeBaru) + ', ' +
      'id_anggota=';

    if IDAnggota <> '' then
      ADO_Tabel_Angsuran.SQL.Text :=
        ADO_Tabel_Angsuran.SQL.Text + SqlSafeStr(IDAnggota)
    else
      ADO_Tabel_Angsuran.SQL.Text :=
        ADO_Tabel_Angsuran.SQL.Text + 'NULL';

    if kalender_tanggal_pembayaran.Checked then
      ADO_Tabel_Angsuran.SQL.Text :=
        ADO_Tabel_Angsuran.SQL.Text +
        ', tanggal_pembayaran=' +
        SqlSafeStr(FormatTanggal(kalender_tanggal_pembayaran.Date))
    else
      ADO_Tabel_Angsuran.SQL.Text :=
        ADO_Tabel_Angsuran.SQL.Text +
        ', tanggal_pembayaran=NULL';

    ADO_Tabel_Angsuran.SQL.Text :=
      ADO_Tabel_Angsuran.SQL.Text +
      ', angsuran_ke=' + SqlSafeStr(isi_urutan_angsuran.Text) +
      ', besaran_angsuran=' + SqlSafeStr(isi_besaran_angsuran.Text) +
      ', keterangan=' + SqlSafeStr(isi_keterangan_angsuran.Text) +
      ' WHERE id_angsuran=' + SqlSafeStr(KodeAngsuranLama);

    ADO_Tabel_Angsuran.ExecSQL;
    ShowMessage('Data angsuran berhasil diperbarui');
  end;

  // ======================================================
  // FINALISASI
  // ======================================================
  RefreshGridAngsuran;
  RefreshGridAnggota;
  RefreshGridDetailAngsuran;
  ClearFieldsAngsuran;
  mode := '';
  ModeView := mvNormal;
  UpdateUXStateAngsuran;
end;

procedure TForm2.tombol_simpandata_detail_angsuranClick(Sender: TObject);
var
  IDAngsuran : string;
  IDDetail   : Integer;
  QCheck     : TADOQuery;
begin
  // =====================================================
  // SUMBER KEBENARAN ID ANGSURAN (SATU PINTU)
  // =====================================================
  if CekInputKosongDetailAngsuran then Exit;
  IDAngsuran := HelperGetIDAngsuranAktif;

  // =====================================================
  // MODE TAMBAH
  // =====================================================
  if mode = 'tambah' then
  begin
    // Cegah duplikat (id_angsuran + besaran)
    QCheck := TADOQuery.Create(nil);
    try
      QCheck.Connection := ADOConnGlobal;
      QCheck.SQL.Text :=
        'SELECT 1 FROM detail_angsuran ' +
        'WHERE id_angsuran=' + SqlSafeStr(IDAngsuran) +
        ' AND besaran_angsuran=' + SqlSafeStr(pilih_besaran_angsuran.Text);
      QCheck.Open;

      if not QCheck.IsEmpty then
      begin
        ShowMessage('Detail angsuran untuk angsuran ini sudah ada!');
        Exit;
      end;
    finally
      QCheck.Free;
    end;

    // INSERT
    ADO_Tabel_Detail_Angsuran.Close;
    ADO_Tabel_Detail_Angsuran.SQL.Clear;
    ADO_Tabel_Detail_Angsuran.SQL.Text :=
      'INSERT INTO detail_angsuran ' +
      '(id_angsuran, tanggal_jatuh_tempo, besaran_angsuran, keterangan) VALUES (' +
      SqlSafeStr(IDAngsuran) + ', ';

    if kalender_jatuhtempo.Checked then
      ADO_Tabel_Detail_Angsuran.SQL.Text :=
        ADO_Tabel_Detail_Angsuran.SQL.Text +
        SqlSafeStr(FormatTanggal(kalender_jatuhtempo.Date)) + ', '
    else
      ADO_Tabel_Detail_Angsuran.SQL.Text :=
        ADO_Tabel_Detail_Angsuran.SQL.Text + 'NULL, ';

    ADO_Tabel_Detail_Angsuran.SQL.Text :=
      ADO_Tabel_Detail_Angsuran.SQL.Text +
      SqlSafeStr(pilih_besaran_angsuran.Text) + ', ' +
      SqlSafeStr(isi_keterangan_detailangsuran.Text) + ')';

    ADO_Tabel_Detail_Angsuran.ExecSQL;
    ShowMessage('Detail angsuran berhasil disimpan');
  end

  // =====================================================
  // MODE EDIT
  // =====================================================
  else if mode = 'edit' then
  begin
    // ID DETAIL = IDENTITAS BARIS (WAJIB ADA)
    IDDetail := KodeDetailAngsuranLama;
    if IDDetail <= 0 then
    begin
      ShowMessage('ID detail angsuran tidak valid!');
      Exit;
    end;

    // Cegah duplikat kecuali dirinya sendiri
    if DetailAngsuranDuplikat(
         IDAngsuran,
         pilih_besaran_angsuran.Text,
         IntToStr(IDDetail)
       ) then
    begin
      ShowMessage(
        'Kode angsuran dan besaran angsuran sudah digunakan!'
      );
      Exit;
    end;

    // UPDATE (PK DI WHERE, RELASI BOLEH BERUBAH)
    ADO_Tabel_Detail_Angsuran.Close;
    ADO_Tabel_Detail_Angsuran.SQL.Clear;
    ADO_Tabel_Detail_Angsuran.SQL.Text :=
      'UPDATE detail_angsuran SET ' +
      'id_angsuran=' + SqlSafeStr(IDAngsuran) + ', ' +
      'tanggal_jatuh_tempo=';

    if kalender_jatuhtempo.Checked then
      ADO_Tabel_Detail_Angsuran.SQL.Text :=
        ADO_Tabel_Detail_Angsuran.SQL.Text +
        SqlSafeStr(FormatTanggal(kalender_jatuhtempo.Date))
    else
      ADO_Tabel_Detail_Angsuran.SQL.Text :=
        ADO_Tabel_Detail_Angsuran.SQL.Text + 'NULL';

    ADO_Tabel_Detail_Angsuran.SQL.Text :=
      ADO_Tabel_Detail_Angsuran.SQL.Text +
      ', besaran_angsuran=' + SqlSafeStr(pilih_besaran_angsuran.Text) +
      ', keterangan=' + SqlSafeStr(isi_keterangan_detailangsuran.Text) +
      ' WHERE id_detail_angsuran=' + IntToStr(IDDetail);

    ADO_Tabel_Detail_Angsuran.ExecSQL;
    ShowMessage('Detail angsuran berhasil diperbarui');
  end;

  // =====================================================
  // FINALISASI
  // =====================================================
  RefreshGridDetailAngsuran;
  RefreshGridAngsuran;
  ClearFieldsDetailAngsuran;
  mode := '';
  ModeView := mvNormal;
  UpdateUXStateDetailAngsuran;
end;



//KategoriPinjaman
procedure TForm2.tombol_simpandata_kategori_pinjamanClick(Sender: TObject);
var
  IDBaru       : string;
  NamaBaru     : string;
  IDBerubah    : Boolean;
  NamaBerubah  : Boolean;
begin
  // =====================
  // VALIDASI UMUM
  // =====================
  if CekInputKosongKategoriPinjaman then Exit;

  IDBaru   := Trim(isi_kode_kategori_pinjaman.Text);
  NamaBaru := Trim(isi_kode_namapinjaman.Text);

  if NamaBaru = '' then
  begin
    ShowMessage('Nama pinjaman harus dipilih!');
    isi_kode_namapinjaman.SetFocus;
    Exit;
  end;

  // =====================
  // MODE TAMBAH
  // =====================
  if mode = 'tambah' then
  begin
    if KategoriIDSudahAda(IDBaru) then
    begin
      ShowMessage('ID kategori sudah digunakan!');
      Exit;
    end;

    if NamaPinjamanSudahDipakai(NamaBaru) then
    begin
      ShowMessage('Nama pinjaman tersebut sudah terdaftar pada kategori lain!');
      Exit;
    end;

    ADO_Tabel_Kategori_Pinjaman.Close;
    ADO_Tabel_Kategori_Pinjaman.SQL.Clear;
    ADO_Tabel_Kategori_Pinjaman.SQL.Text :=
      'INSERT INTO kategori_pinjaman ' +
      '(id_kategori_pinjaman, nama_kategori) VALUES (' +
      SqlSafeStr(IDBaru) + ', ' +
      SqlSafeStr(NamaBaru) + ')';
    ADO_Tabel_Kategori_Pinjaman.ExecSQL;

    ShowMessage('Kategori pinjaman berhasil ditambahkan');
  end

  // =====================
  // MODE EDIT
  // =====================
  else if mode = 'edit' then
  begin
    if Trim(IDKategoriLama) = '' then
    begin
      ShowMessage('Data kategori tidak valid!');
      Exit;
    end;

    IDBerubah   := IDBaru <> IDKategoriLama;
    NamaBerubah := NamaBaru <> NamaKategoriLama;

    // ? tidak ada perubahan
    if not IDBerubah and not NamaBerubah then
    begin
      ShowMessage('Tidak ada perubahan data');
      Exit;
    end;

    // validasi ID jika berubah
    if IDBerubah then
      if KategoriIDSudahAda(IDBaru, IDKategoriLama) then
      begin
        ShowMessage('ID kategori sudah digunakan!');
        Exit;
      end;

    // validasi nama jika berubah
    if NamaBerubah then
      if NamaPinjamanSudahDipakai(NamaBaru, IDKategoriLama) then
      begin
        ShowMessage('Nama pinjaman sudah digunakan kategori lain!');
        Exit;
      end;

    // UPDATE
    ADO_Tabel_Kategori_Pinjaman.Close;
    ADO_Tabel_Kategori_Pinjaman.SQL.Clear;
    ADO_Tabel_Kategori_Pinjaman.SQL.Text :=
      'UPDATE kategori_pinjaman SET ' +
      'id_kategori_pinjaman = ' + SqlSafeStr(IDBaru) + ', ' +
      'nama_kategori = ' + SqlSafeStr(NamaBaru) +
      ' WHERE id_kategori_pinjaman = ' +
      SqlSafeStr(IDKategoriLama);
    ADO_Tabel_Kategori_Pinjaman.ExecSQL;

    ShowMessage('Data kategori pinjaman berhasil diperbarui');
  end;

  // =====================
  // FINALISASI
  // =====================
  RefreshGridKategoriPinjaman;
  RefreshGridPinjaman;
  ClearFieldsKategoriPinjaman;

  IDKategoriLama   := '';
  NamaKategoriLama := '';
  mode := '';
  ModeView := mvNormal;

  UpdateUXStateKategoriPinjaman;
end;


{
procedure TForm2.tombol_simpandata_kategori_pinjamanClick(Sender: TObject);
var
  IDBaru       : string;
  NamaBaru     : string;
  IDKategoriLama : string;
  NamaKategoriLama : string;
  IDBerubah    : Boolean;
  NamaBerubah  : Boolean;
  Jenis        : TJenisPerubahanKategori;
begin
  // ======================
  // VALIDASI INPUT UMUM
  // ======================
  if CekInputKosongKategoriPinjaman then Exit;

  IDBaru   := Trim(isi_kode_kategori_pinjaman.Text);
  NamaBaru := Trim(isi_kode_namapinjaman.Text);

  // =====================================================
  // MODE TAMBAH
  // =====================================================
  if mode = 'tambah' then
  begin
    // ---- CEK DUPLIKASI ID ----
    if KategoriIDSudahAda(IDBaru) then
    begin
      ShowMessage('ID kategori pinjaman sudah digunakan!');
      isi_kode_kategori_pinjaman.SetFocus;
      Exit;
    end;

    // ---- CEK DUPLIKASI NAMA (RELASI KE PINJAMAN) ----
    if KategoriDipakaiPinjaman(IDBaru) then
    begin
      ShowMessage(
        'Kategori pinjaman tersebut sudah digunakan oleh data pinjaman!'
      );
      Exit;
    end;

    // ---- INSERT DATA ----
    ADO_Tabel_Kategori_Pinjaman.Close;
    ADO_Tabel_Kategori_Pinjaman.SQL.Clear;
    ADO_Tabel_Kategori_Pinjaman.SQL.Text :=
      'INSERT INTO kategori_pinjaman ' +
      '(id_kategori_pinjaman, nama_pinjaman) VALUES (' +
      SqlSafeStr(IDBaru) + ', ' +
      SqlSafeStr(NamaBaru) + ')';

    try
      ADO_Tabel_Kategori_Pinjaman.ExecSQL;
      ShowMessage('Data kategori pinjaman berhasil ditambahkan');
    except
      on E: Exception do
      begin
        ShowMessage('Gagal menyimpan data:'#13 + E.Message);
        Exit;
      end;
    end;
  end

  // =====================================================
  // MODE EDIT
  // =====================================================
  else if mode = 'edit' then
  begin
    IDBerubah   := IDBaru <> IDKategoriLama;
    NamaBerubah := NamaBaru <> NamaKategoriLama;

    Jenis :=
      KlasifikasiPerubahanKategori(
        IDBerubah,
        NamaBerubah
      );

    if Jenis = jkTidakAda then
    begin
      ShowMessage('Tidak ada perubahan data kategori');
      Exit;
    end;

    // ---- VALIDASI ID ----
    if IDBerubah then
    begin
      if KategoriIDSudahAda(IDBaru) then
      begin
        ShowMessage('ID kategori pinjaman sudah digunakan!');
        Exit;
      end;

      if KategoriDipakaiPinjaman(IDKategoriLama) then
      begin
        ShowMessage(
          'ID kategori tidak dapat diubah karena sudah dipakai pinjaman!'
        );
        Exit;
      end;
    end;

    // ---- VALIDASI NAMA ----
    if NamaBerubah then
    begin
      if KategoriDipakaiPinjaman(IDKategoriLama) then
      begin
        ShowMessage(
          'Nama kategori tidak dapat diubah karena sudah dipakai pinjaman!'
        );
        Exit;
      end;
    end;

    // ---- UPDATE DATA ----
    ADO_Tabel_Kategori_Pinjaman.Close;
    ADO_Tabel_Kategori_Pinjaman.SQL.Clear;
    ADO_Tabel_Kategori_Pinjaman.SQL.Text :=
      'UPDATE kategori_pinjaman SET ' +
      'id_kategori_pinjaman=' + SqlSafeStr(IDBaru) + ', ' +
      'nama_pinjaman=' + SqlSafeStr(NamaBaru) +
      ' WHERE id_kategori_pinjaman=' +
      SqlSafeStr(IDKategoriLama);

    try
      ADO_Tabel_Kategori_Pinjaman.ExecSQL;
      ShowMessage(PesanHasilEditKategori(Jenis));
    except
      on E: Exception do
      begin
        ShowMessage('Gagal memperbarui data:'#13 + E.Message);
        Exit;
      end;
    end;
  end;

  // =====================================================
  // FINALISASI
  // =====================================================
  RefreshGridKategoriPinjaman;
  RefreshGridPinjaman;
  ClearFieldsKategoriPinjaman;
  mode := '';
  ModeView := mvNormal;
  UpdateUXStateKategoriPinjaman;
end;
}

procedure TForm2.tombol_simpandata_pinjamanClick(Sender: TObject);
var
  kodeBaru   : string;
  IDAnggota  : string;
  IDAngsuran : string;
  IDBerubah  : Boolean;
begin
  // ======================
  // VALIDASI DASAR
  // ======================
  if CekInputPinjamanKoperasi then Exit;

  kodeBaru   := Trim(isi_kode_pinjaman.Text);
  IDAnggota  := GetSelectedIDAnggotaPinjaman;
  IDAngsuran := Trim(pilih_kode_angsuran_pinjaman.Text); // asumsi helper sudah ada

  // =====================================================
  // MODE TAMBAH
  // =====================================================
  if mode = 'tambah' then
  begin
    // ---- CEK DUPLIKASI ID PINJAMAN ----
    if CekDuplikasiIDPinjaman(kodeBaru, '') then
    begin
      ShowMessage('Kode pinjaman sudah digunakan!');
      Exit;
    end;

    // ---- CEK RELASI ----
    if CekRelasiAnggotaDipakai(IDAnggota, '') then
    begin
      ShowMessage('Anggota sudah memiliki pinjaman lain!');
      Exit;
    end;

    if CekRelasiAngsuranDipakai(IDAngsuran, '') then
    begin
      ShowMessage('Angsuran sudah digunakan pinjaman lain!');
      Exit;
    end;

    // ---- INSERT ----
    ADO_Tabel_Pinjaman.Close;
    ADO_Tabel_Pinjaman.SQL.Clear;
    ADO_Tabel_Pinjaman.SQL.Text :=
      'INSERT INTO pinjaman (' +
      'id_pinjaman, id_anggota, id_angsuran, nama_pinjaman, besaran_pinjaman, ' +
      'tanggal_pengajuan, tanggal_penyetujuan, tanggal_peminjaman, tanggal_pelunasan, keterangan) VALUES (' +
      SqlSafeStr(kodeBaru) + ', ';

    // --- ID ANGGOTA ---
    if IDAnggota <> '' then
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(IDAnggota) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    // --- ID ANGSURAN ---
    if IDAngsuran <> '' then
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(IDAngsuran) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text +
      SqlSafeStr(isi_nama_pinjaman.Text) + ', ' +
      SqlSafeStr(isi_besaran_pinjaman.Text) + ', ';

    // --- TANGGAL ---
    if kalender_tanggal_pengajuan.Checked then
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(FormatTanggal(kalender_tanggal_pengajuan.Date)) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    if kaleneder_tanggal_penyerahan_pinjaman.Checked then
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(FormatTanggal(kaleneder_tanggal_penyerahan_pinjaman.Date)) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    if kalender_tanggal_pinjaman_dihitung.Checked then
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(FormatTanggal(kalender_tanggal_pinjaman_dihitung.Date)) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    if kalender_tanggal_pelunasan.Checked then
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(FormatTanggal(kalender_tanggal_pelunasan.Date)) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text +
      SqlSafeStr(isi_keterangan_pinjaman.Text) + ')';

    ADO_Tabel_Pinjaman.ExecSQL;
    ShowMessage('Data pinjaman berhasil ditambahkan');
  end

  // =====================================================
  // MODE EDIT
  // =====================================================
else if mode = 'edit' then
begin
  IDBerubah := kodeBaru <> DataLamaPinjaman.id;

  if IDBerubah then
    if CekDuplikasiIDPinjaman(kodeBaru, DataLamaPinjaman.id) then
    begin
      ShowMessage('Kode pinjaman baru sudah digunakan!');
      Exit;
    end;

  // ---- CEK RELASI ----
  if CekRelasiAnggotaDipakai(IDAnggota, DataLamaPinjaman.id) then
  begin
    ShowMessage('Anggota sudah terhubung dengan pinjaman lain!');
    Exit;
  end;

  if CekRelasiAngsuranDipakai(IDAngsuran, DataLamaPinjaman.id) then
  begin
    ShowMessage('Angsuran sudah terhubung dengan pinjaman lain!');
    Exit;
  end;

  // ---- UPDATE ----
  ADO_Tabel_Pinjaman.Close;
  ADO_Tabel_Pinjaman.SQL.Clear;
  ADO_Tabel_Pinjaman.SQL.Text :=
    'UPDATE pinjaman SET ' +
    'id_pinjaman=' + SqlSafeStr(kodeBaru) + ', ';

  // --- RELASI ---
  if IDAnggota <> '' then
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text + 'id_anggota=' + SqlSafeStr(IDAnggota) + ', '
  else
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text + 'id_anggota=NULL, ';

  if IDAngsuran <> '' then
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text + 'id_angsuran=' + SqlSafeStr(IDAngsuran) + ', '
  else
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text + 'id_angsuran=NULL, ';

  // --- DATA UTAMA ---
  ADO_Tabel_Pinjaman.SQL.Text :=
    ADO_Tabel_Pinjaman.SQL.Text +
    'nama_pinjaman=' + SqlSafeStr(isi_nama_pinjaman.Text) + ', ' +
    'besaran_pinjaman=' + SqlSafeStr(isi_besaran_pinjaman.Text) + ', ';

  // --- TANGGAL ---
  if kalender_tanggal_pengajuan.Checked then
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text +
      'tanggal_pengajuan=' +
      SqlSafeStr(FormatTanggal(kalender_tanggal_pengajuan.Date)) + ', '
  else
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text + 'tanggal_pengajuan=NULL, ';

  if kaleneder_tanggal_penyerahan_pinjaman.Checked then
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text +
      'tanggal_penyetujuan=' +
      SqlSafeStr(FormatTanggal(kaleneder_tanggal_penyerahan_pinjaman.Date)) + ', '
  else
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text + 'tanggal_penyetujuan=NULL, ';

  if kalender_tanggal_pinjaman_dihitung.Checked then
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text +
      'tanggal_peminjaman=' +
      SqlSafeStr(FormatTanggal(kalender_tanggal_pinjaman_dihitung.Date)) + ', '
  else
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text + 'tanggal_peminjaman=NULL, ';

  if kalender_tanggal_pelunasan.Checked then
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text +
      'tanggal_pelunasan=' +
      SqlSafeStr(FormatTanggal(kalender_tanggal_pelunasan.Date)) + ', '
  else
    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text + 'tanggal_pelunasan=NULL, ';

  // --- KETERANGAN ---
  ADO_Tabel_Pinjaman.SQL.Text :=
    ADO_Tabel_Pinjaman.SQL.Text +
    'keterangan=' + SqlSafeStr(isi_keterangan_pinjaman.Text) +
    ' WHERE id_pinjaman=' + SqlSafeStr(DataLamaPinjaman.id);

  ADO_Tabel_Pinjaman.ExecSQL;
  ShowMessage('Data pinjaman berhasil diperbarui');
end;

  // =====================================================
  // FINAL
  // =====================================================
  RefreshGridPinjaman;
  RefreshGridAnggota;
  RefreshGridAngsuran;
  RefreshGridKategoriPinjaman;
  ClearFieldsPinjaman;
  mode := '';
  ModeView := mvNormal;
  UpdateUXStatePinjaman;
end;

{
//Pinjaman
procedure TForm2.tombol_simpandata_pinjamanClick(Sender: TObject);
var
  kodeBaru   : string;
  IDAnggota  : string;
  IDAngsuran : string;
  IDBerubah  : Boolean;
begin
  // ======================
  // VALIDASI DASAR
  // ======================
  if CekInputPinjamanKoperasi then Exit;

  kodeBaru   := Trim(isi_kode_pinjaman.Text);
  IDAnggota  := Trim(pilih_kode_anggota_pinjaman.Text);
  IDAngsuran := Trim(pilih_kode_angsuran_pinjaman.Text);

  // =====================================================
  // MODE TAMBAH
  // =====================================================
  if mode = 'tambah' then
  begin
    // ---- CEK DUPLIKASI ID PINJAMAN ----
    if CekDuplikasiIDPinjaman(kodeBaru, '') then
    begin
        ShowMessage('Kode pinjaman sudah digunakan!');
      Exit;
    end;

    // ---- CEK RELASI ----
    if CekRelasiAnggotaDipakai(IDAnggota, '') then
    begin
      ShowMessage('Anggota sudah memiliki pinjaman lain!');
      Exit;
    end;

    if CekRelasiAngsuranDipakai(IDAngsuran, '') then
    begin
      ShowMessage('Angsuran sudah digunakan pinjaman lain!');
      Exit;
    end;

    // ---- INSERT ----
    ADO_Tabel_Pinjaman.Close;
    ADO_Tabel_Pinjaman.SQL.Clear;
    ADO_Tabel_Pinjaman.SQL.Text :=
      'INSERT INTO pinjaman (' +
      'id_pinjaman, id_anggota, id_angsuran, nama_pinjaman, besaran_pinjaman, ' +
      'tanggal_pengajuan, tanggal_penyetujuan, tanggal_peminjaman, tanggal_pelunasan, keterangan) VALUES (' +
      SqlSafeStr(kodeBaru) + ', ';

    // --- ID ANGGOTA ---
    if IDAnggota <> '' then
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(IDAnggota) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    // --- ID ANGSURAN ---
    if IDAngsuran <> '' then
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(IDAngsuran) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text +
      SqlSafeStr(isi_nama_pinjaman.Text) + ', ' +
      SqlSafeStr(isi_besaran_pinjaman.Text) + ', ';

    // --- TANGGAL ---
    if kalender_tanggal_pengajuan.Checked then
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(FormatTanggal(kalender_tanggal_pengajuan.Date)) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    if kaleneder_tanggal_penyerahan_pinjaman.Checked then
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(FormatTanggal(kaleneder_tanggal_penyerahan_pinjaman.Date)) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    if kalender_tanggal_pinjaman_dihitung.Checked then
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(FormatTanggal(kalender_tanggal_pinjaman_dihitung.Date)) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    if kalender_tanggal_pelunasan.Checked then
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + SqlSafeStr(FormatTanggal(kalender_tanggal_pelunasan.Date)) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text := ADO_Tabel_Pinjaman.SQL.Text + 'NULL, ';

    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text +
      SqlSafeStr(isi_keterangan_pinjaman.Text) + ')';

    ADO_Tabel_Pinjaman.ExecSQL;
    ShowMessage('Data pinjaman berhasil ditambahkan');
  end

  // =====================================================
  // MODE EDIT
  // =====================================================
  else if mode = 'edit' then
  begin
    IDBerubah := kodeBaru <> DataLamaPinjaman.id;

    if IDBerubah then
      if CekDuplikasiIDPinjaman(kodeBaru, DataLamaPinjaman.id) then
    begin
      ShowMessage('Kode pinjaman baru sudah digunakan!');
      Exit;
    end;


    // ---- CEK RELASI ----
    if CekRelasiAnggotaDipakai(IDAnggota, DataLamaPinjaman.id) then
    begin
      ShowMessage('Anggota sudah terhubung dengan pinjaman lain!');
      Exit;
    end;

    if CekRelasiAngsuranDipakai(IDAngsuran, DataLamaPinjaman.id) then
    begin
      ShowMessage('Angsuran sudah terhubung dengan pinjaman lain!');
      Exit;
    end;

    // ---- UPDATE ----
    ADO_Tabel_Pinjaman.Close;
    ADO_Tabel_Pinjaman.SQL.Clear;
    ADO_Tabel_Pinjaman.SQL.Text :=
      'UPDATE pinjaman SET ' +
      'id_pinjaman=' + SqlSafeStr(kodeBaru) + ', ';

    // --- ID ANGGOTA ---
    if IDAnggota <> '' then
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + 'id_anggota=' + SqlSafeStr(IDAnggota) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + 'id_anggota=NULL, ';

    // --- ID ANGSURAN ---
    if IDAngsuran <> '' then
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + 'id_angsuran=' + SqlSafeStr(IDAngsuran) + ', '
    else
      ADO_Tabel_Pinjaman.SQL.Text :=
        ADO_Tabel_Pinjaman.SQL.Text + 'id_angsuran=NULL, ';

    ADO_Tabel_Pinjaman.SQL.Text :=
      ADO_Tabel_Pinjaman.SQL.Text +
      'nama_pinjaman=' + SqlSafeStr(isi_nama_pinjaman.Text) + ', ' +
      'besaran_pinjaman=' + SqlSafeStr(isi_besaran_pinjaman.Text) + ', ' +
      'keterangan=' + SqlSafeStr(isi_keterangan_pinjaman.Text) +
      ' WHERE id_pinjaman=' + SqlSafeStr(DataLamaPinjaman.id);

    ADO_Tabel_Pinjaman.ExecSQL;
    ShowMessage('Data pinjaman berhasil diperbarui');
  end;

  // =====================================================
  // FINAL
  // =====================================================
  RefreshGridPinjaman;
  RefreshGridAnggota;
  RefreshGridAngsuran;
  RefreshGridKategoriPinjaman;
  ClearFieldsPinjaman;
  mode := '';
  ModeView := MvNormal;
  UpdateUXStatePinjaman;
end;
}




//=========Batas Eksekusi============

//===============================
// Fitur Cari
//===============================
//Anggota
procedure TForm2.tombol_cari_data_anggotaClick(Sender: TObject);
begin
  if Trim(isi_kode_anggota.Text) = '' then
  begin
    ShowMessage('Masukkan kode anggota');
    Exit;
  end;

  TampilCariAnggota(isi_kode_anggota.Text);

  if ADO_Tabel_Anggota.RecordCount = 0 then
  begin
    ShowMessage('Data anggota dengan kode "' + isi_kode_anggota.Text + '" tidak ditemukan.');
    ModeView := mvNormal;
	TampilSemuaAnggota;
  end
  else
  begin
    ModeView := mvCari;
  end;

  mode := '';
  UpdateUXStateAnggota;   // SATU-SATUNYA PENGATUR UX
end;

//Petugas
procedure TForm2.tombol_cari_data_petugasClick(Sender: TObject);
begin
  if Trim(isi_kode_petugas_koperasi.Text) = '' then
  begin
    ShowMessage('Masukkan kode petugas');
    Exit;
  end;

  TampilCariPetugasKoperasi(isi_kode_petugas_koperasi.Text);

  if ADO_Tabel_PetugasKoperasi.RecordCount = 0 then
  begin
    ShowMessage('Data petugas dengan kode "' + isi_kode_petugas_koperasi.Text + '" tidak ditemukan.');
    ModeView := mvNormal;
    TampilSemuaPetugasKoperasi;
	TampilSemuaAnggota;
  end
  else
  begin
    ModeView := mvCari;
  end;

  mode := '';
  UpdateUXStatePetugasKoperasi;   // SATU-SATUNYA PENGATUR UX
end;

//Simpanan
procedure TForm2.tombol_cari_data_simpananClick(Sender: TObject);
begin
  if Trim(isi_kode_simpanan.Text) = '' then
  begin
    ShowMessage('Masukkan kode simpanan');
    Exit;
  end;

  TampilCariSimpanan(isi_kode_simpanan.Text);

  if ADO_Tabel_Simpanan.RecordCount = 0 then
  begin
    ShowMessage('Data simpanan dengan kode "' +
      isi_kode_simpanan.Text + '" tidak ditemukan.');
    ModeView := mvNormal;
	TampilSemuaAngsuran;
	TampilSemuaAnggota;
  end
  else
  begin
    ModeView := mvCari;
  end;

  mode := '';
  UpdateUXStateSimpanan;
end;

//Angsuran
procedure TForm2.tombol_caridata_angsuranClick(Sender: TObject);
begin
  if Trim(isi_kode_angsuran.Text) = '' then
  begin
    CekInputKosongAngsuran;
    Exit;
  end;

  TampilCariAngsuran(isi_kode_angsuran.Text);

  if ADO_Tabel_Angsuran.RecordCount = 0 then
  begin
    ShowMessage('Data angsuran dengan kode "' +
      isi_kode_angsuran.Text + '" tidak ditemukan.');
    ModeView := mvNormal;
	TampilSemuaAngsuran;
	TampilSemuaAnggota;
	TampilSemuaDetailAngsuran;
  end
  else
  begin
    ModeView := mvCari;
  end;

  mode := '';
  UpdateUXStateAngsuran;
end;

//DetailAngsuran
procedure TForm2.tombol_caridata_detail_angsuranClick(Sender: TObject);
var
  IDAngsuran: string;
begin
  IDAngsuran := Trim(pilih_kode_angsuran.Text);

  if IDAngsuran = '' then
  begin
    ShowMessage('Pilih kode angsuran terlebih dahulu!');
    Exit;
  end;

  // =========================
  // TAMPILKAN DATA DETAIL
  // =========================
  ADO_Tabel_Detail_Angsuran.Close;
  ADO_Tabel_Detail_Angsuran.SQL.Text :=
    'SELECT * FROM detail_angsuran ' +
    'WHERE id_angsuran=' + SqlSafeStr(IDAngsuran);
  ADO_Tabel_Detail_Angsuran.Open;

  if ADO_Tabel_Detail_Angsuran.RecordCount = 0 then
  begin
    ShowMessage(
      'Detail angsuran untuk kode "' +
      IDAngsuran + '" tidak ditemukan.'
    );
    ModeView := mvNormal;
    TampilSemuaAngsuran;
  end
  else
  begin
    ModeView := mvCari;
  end;

  mode := '';
  UpdateUXStateDetailAngsuran;
end;

//KategoriPinjaman
procedure TForm2.tombol_caridata_kategori_pinjamanClick(Sender: TObject);
begin
  if Trim(isi_kode_kategori_pinjaman.Text) = '' then
  begin
    ShowMessage('Masukkan kode kategori pinjaman');
    Exit;
  end;

  TampilCariDetailKategoriPinjaman(
    isi_kode_kategori_pinjaman.Text
  );

  if ADO_Tabel_Kategori_Pinjaman.RecordCount = 0 then
  begin
    ShowMessage(
      'Data kategori pinjaman dengan kode "' +
      isi_kode_kategori_pinjaman.Text +
      '" tidak ditemukan.'
    );

    ModeView := mvNormal;
    TampilSemuaDetailKategoriPinjaman;
  end
  else
  begin
    ModeView := mvCari;
  end;

  mode := '';
  UpdateUXStateKategoriPinjaman; // SATU-SATUNYA PENGATUR UX
end;

//Pinjaman
procedure TForm2.tombol_caridata_pinjamanClick(Sender: TObject);
begin
  if Trim(isi_kode_pinjaman.Text) = '' then
  begin
    CekInputPinjamanKoperasi;
    Exit;
  end;

  ADO_Tabel_Pinjaman.Close;
  ADO_Tabel_Pinjaman.SQL.Clear;
  ADO_Tabel_Pinjaman.SQL.Text :=
    'SELECT * FROM pinjaman ' +
    'WHERE id_pinjaman=' + SqlSafeStr(Trim(isi_kode_pinjaman.Text));
  ADO_Tabel_Pinjaman.Open;

  if ADO_Tabel_Pinjaman.RecordCount = 0 then
  begin
    ShowMessage(
      'Data pinjaman dengan kode "' +
      isi_kode_pinjaman.Text +
      '" tidak ditemukan.'
    );
    ModeView := mvNormal;
	TampilSemuaDetailPinjaman;
	TampilSemuaAnggota;
	TampilSemuaAngsuran;
	
  end
  else
  begin
    ModeView := mvCari;
  end;

  mode := '';
  UpdateUXStatePinjaman;   // SATU-SATUNYA PENGATUR UX
end;


//=========Batas Eksekusi============

procedure TForm2.tombol_hapus_data_anggotaClick(Sender: TObject);
begin
  // ==============================
  // MODE BATAL (Tambah / Edit)
  // ==============================
  if (mode = 'edit') or (mode = 'tambah') then
  begin
    ClearFieldsAnggota;
	TampilSemuaAnggota;

    mode := '';
    ModeView := mvNormal;

    UpdateUXStateAnggota;
    Exit;
  end;

  // ==============================
  // VALIDASI
  // ==============================
  if Trim(isi_kode_anggota.Text) = '' then
  begin
    ShowMessage('Masukkan kode anggota');
    Exit;
  end;

  // ==============================
  // VALIDASI DATA ADA
  // ==============================
  if not CekAnggotaAda(isi_kode_anggota.Text) then
  begin
     ShowMessage('Data anggota dengan kode "' + isi_kode_anggota.Text + '" tidak ditemukan.');
     Exit;
  end;

  // ==============================
  // KONFIRMASI
  // ==============================
  if MessageDlg('Hapus data ini?', mtConfirmation, [mbYes, mbNo], 0) <> mrYes then
    Exit;

  // ==============================
  // CEK RELASI
  // ==============================
  if AnggotaMasihDipakai(isi_kode_anggota.Text) then
  begin
    ShowMessage('Data tidak bisa dihapus karena masih digunakan!');
    Exit;
  end;

  // ==============================
  // EKSEKUSI HAPUS
  // ==============================
  ADO_Tabel_Anggota.Close;
  ADO_Tabel_Anggota.SQL.Text :=
    'DELETE FROM anggota WHERE id_anggota = ' + SqlSafeStr(isi_kode_anggota.Text);
  ADO_Tabel_Anggota.ExecSQL;

  ShowMessage('Data berhasil dihapus');

  ClearFieldsAnggota;
  RefreshGridAnggota;

  ModeView := mvNormal;
  UpdateUXStateAnggota;
end;

//Petugas
procedure TForm2.tombol_hapus_data_petugasClick(Sender: TObject);
begin
  // ==============================
  // MODE BATAL (Tambah / Edit)
  // ==============================
  if (mode = 'edit') or (mode = 'tambah') then
  begin
    TampilSemuaPetugasKoperasi;
	TampilSemuaAnggota;

    mode := '';
    ModeView := mvNormal;

    UpdateUXStatePetugasKoperasi;
    Exit;
  end;

  // ==============================
  // VALIDASI
  // ==============================
  if Trim(isi_kode_petugas_koperasi.Text) = '' then
  begin
    ShowMessage('Masukkan kode petugas terlebih dahulu!');
    Exit;
  end;

  // ==============================
  // VALIDASI DATA ADA
  // ==============================
  if not CekPetugasKoperasiAda(isi_kode_petugas_koperasi.Text) then
  begin
     ShowMessage('Data petugas dengan kode "' + isi_kode_petugas_koperasi.Text + '" tidak ditemukan.');
     Exit;
  end;

  // ==============================
  // KONFIRMASI
  // ==============================
  if MessageDlg('Hapus data ini?', mtConfirmation, [mbYes, mbNo], 0) <> mrYes then
    Exit;

  // ==============================
  // CEK RELASI
  // ==============================
  {
  if CekRelasiPetugasKoperasi(isi_kode_petugas_koperasi.Text) then
  begin
    ShowMessage('Data tidak bisa dihapus karena masih digunakan!');
    Exit;
  end;
  }

  // ==============================
  // EKSEKUSI HAPUS
  // ==============================
  ADO_Tabel_PetugasKoperasi.Close;
  ADO_Tabel_PetugasKoperasi.SQL.Text :=
    'DELETE FROM petugas_koperasi WHERE id_petugas = ' + SqlSafeStr(isi_kode_petugas_koperasi.Text);
  ADO_Tabel_PetugasKoperasi.ExecSQL;

  ShowMessage('Data berhasil dihapus');

  ClearFieldsPetugasKoperasi;
  RefreshGridPetugasKoperasi;
  RefreshGridAnggota;

  ModeView := mvNormal;
  UpdateUXStatePetugasKoperasi;
end;

//Simpanan
procedure TForm2.tombol_hapus_data_simpananClick(Sender: TObject);
begin
  // ==============================
  // MODE BATAL (Tambah / Edit)
  // ==============================
  if (mode = 'edit') or (mode = 'tambah') then
  begin
    ClearFieldsSimpanan;
	TampilSemuaAnggota;
	TampilSemuaSimpanan;

    mode := '';
    ModeView := mvNormal;
    UpdateUXStateSimpanan;
    Exit;
  end;

  // ==============================
  // VALIDASI
  // ==============================
  if Trim(isi_kode_simpanan.Text) = '' then
  begin
    ShowMessage('Masukkan kode simpanan terlebih dahulu!');
    Exit;
  end;

  // ==============================
  // VALIDASI DATA ADA
  // ==============================
  if not CekSimpanan(isi_kode_simpanan.Text) then
  begin
    ShowMessage('Data simpanan dengan kode "' +
      isi_kode_simpanan.Text + '" tidak ditemukan.');
    Exit;
  end;

  // ==============================
  // KONFIRMASI
  // ==============================
  if MessageDlg('Hapus data ini?',
     mtConfirmation,[mbYes,mbNo],0) <> mrYes then Exit;

  // ==============================
  // EKSEKUSI HAPUS
  // ==============================
  ADO_Tabel_Simpanan.Close;
  ADO_Tabel_Simpanan.SQL.Text :=
    'DELETE FROM simpanan WHERE id_simpanan=' +
    SqlSafeStr(isi_kode_simpanan.Text);
  ADO_Tabel_Simpanan.ExecSQL;

  ShowMessage('Data berhasil dihapus');

  ClearFieldsSimpanan;
  RefreshGridSimpanan;
  RefreshGridAnggota;

  ModeView := mvNormal;
  UpdateUXStateSimpanan;
end;

//Angsuran
procedure TForm2.tombol_hapusdata_angsuranClick(Sender: TObject);
begin
  // ==============================
  // MODE BATAL (Tambah / Edit)
  // ==============================
  if (mode = 'edit') or (mode = 'tambah') then
  begin
    ClearFieldsAngsuran;
    TampilSemuaAngsuran;
	TampilSemuaDetailAngsuran;
	TampilSemuaAnggota;

    mode := '';
    ModeView := mvNormal;
    UpdateUXStateAngsuran;
    Exit;
  end;

  // ==============================
  // VALIDASI INPUT
  // ==============================
  if Trim(isi_kode_angsuran.Text) = '' then
  begin
    ShowMessage('Masukkan kode angsuran terlebih dahulu!');
    Exit;
  end;

  // ==============================
  // VALIDASI DATA ADA
  // ==============================
  if not CekAngsuran(isi_kode_angsuran.Text) then
  begin
    ShowMessage(
      'Data angsuran dengan kode "' +
      isi_kode_angsuran.Text +
      '" tidak ditemukan.'
    );
    Exit;
  end;
  // ==============================
  // CEK RELASI DULU
  // ==============================
  if CekAngsuranDipakaiDetail(isi_kode_angsuran.Text) then
    begin
       ShowMessage('Data angsuran tidak bisa dihapus karena masih memiliki detail angsuran!');
    Exit;
   end;


  if CekRelasiAngsuranKePinjaman(isi_kode_angsuran.Text) then
     begin
       ShowMessage('Data angsuran tidak bisa dihapus karena masih digunakan pada data pinjaman!');
     Exit;
  end;


  // ==============================
  // KONFIRMASI
  // ==============================
  if MessageDlg(
       'Hapus data angsuran ini?',
       mtConfirmation,
       [mbYes, mbNo],
       0
     ) <> mrYes then Exit;

  // ==============================
  // EKSEKUSI HAPUS
  // ==============================
  ADO_Tabel_Angsuran.Close;
  ADO_Tabel_Angsuran.SQL.Text :=
    'DELETE FROM angsuran WHERE id_angsuran=' +
    SqlSafeStr(isi_kode_angsuran.Text);
  ADO_Tabel_Angsuran.ExecSQL;

  ShowMessage('Data angsuran berhasil dihapus');

  ClearFieldsAngsuran;
  RefreshGridAngsuran;
  RefreshGridAnggota;
  RefreshGridDetailAngsuran;

  ModeView := mvNormal;
  UpdateUXStateAngsuran;
end;

procedure TForm2.tombol_hapusdata_detail_angsuranClick(Sender: TObject);
var
  IDDetail: Integer;
begin
  // ==============================
  // MODE BATAL (Tambah / Edit)
  // ==============================
  if (mode = 'edit') or (mode = 'tambah') then
  begin
    ClearFieldsDetailAngsuran;
    RefreshGridDetailAngsuran;

    mode := '';
    ModeView := mvNormal;
    UpdateUXStateDetailAngsuran;
    Exit;
  end;

  // ==============================
  // AMBIL ID DETAIL (YANG DIKUNCI)
  // ==============================
  IDDetail := KodeDetailAngsuranLama;

  if IDDetail <= 0 then
  begin
    ShowMessage('Pilih data detail angsuran terlebih dahulu!');
    Exit;
  end;

  // ==============================
  // VALIDASI DATA ADA
  // ==============================
  if not DetailAngsuranAda(IDDetail) then
  begin
    ShowMessage('Data detail angsuran tidak ditemukan!');
    RefreshGridDetailAngsuran;
    Exit;
  end;

  // ==============================
  // CEGAH HAPUS JIKA MASIH DIPAKAI
  // ==============================
  	//Cek Relasi

  {
  if DetailAngsuranDipakai(IDDetail) then
  begin
    ShowMessage(
      'Detail angsuran ini masih digunakan dan tidak dapat dihapus!'
    );
    Exit;
  end;
  }

  // ==============================
  // KONFIRMASI
  // ==============================
  if MessageDlg(
       'Hapus data detail angsuran ini?',
       mtConfirmation,
       [mbYes, mbNo],
       0
     ) <> mrYes then Exit;

  // ==============================
  // EKSEKUSI DELETE
  // ==============================
  ADO_Tabel_Detail_Angsuran.Close;
  ADO_Tabel_Detail_Angsuran.SQL.Text :=
    'DELETE FROM detail_angsuran ' +
    'WHERE id_detail_angsuran=' + IntToStr(IDDetail);

  try
    ADO_Tabel_Detail_Angsuran.ExecSQL;
    ShowMessage('Data detail angsuran berhasil dihapus');
  except
    on E: Exception do
    begin
      ShowMessage('Gagal menghapus data:'#13 + E.Message);
      Exit;
    end;
  end;

  // ==============================
  // FINALISASI
  // ==============================
  KodeDetailAngsuranLama := 0;
  ClearFieldsDetailAngsuran;
  RefreshGridDetailAngsuran;
  RefreshGridAngsuran;
  
  ModeView := mvNormal;
  UpdateUXStateDetailAngsuran;
end;

//Kategori Pinjaman
procedure TForm2.tombol_hapusdata_kategori_pinjamanClick(Sender: TObject);
begin
  // ==============================
  // MODE BATAL (Tambah / Edit)
  // ==============================
  if (mode = 'edit') or (mode = 'tambah') then
  begin
    ClearFieldsKategoriPinjaman;
    TampilSemuaDetailKategoriPinjaman;
	TampilSemuaDetailPinjaman;

    mode := '';
    ModeView := mvNormal;

    UpdateUXStateKategoriPinjaman;
    Exit;
  end;

  // ==============================
  // VALIDASI INPUT
  // ==============================
  if Trim(isi_kode_kategori_pinjaman.Text) = '' then
  begin
    ShowMessage('Masukkan ID kategori pinjaman terlebih dahulu!');
    Exit;
  end;

  // ==============================
  // VALIDASI DATA ADA (ANTI HANTU)
  // ==============================
  if not CekDetailKategoriPinjaman(isi_kode_kategori_pinjaman.Text) then
  begin
    ShowMessage(
      'Data kategori pinjaman dengan ID "' +
      isi_kode_kategori_pinjaman.Text +
      '" tidak ditemukan.'
    );
    Exit;
  end;

  // ==============================
  // KONFIRMASI
  // ==============================
  if MessageDlg(
       'Hapus data kategori pinjaman ini?',
       mtConfirmation,
       [mbYes, mbNo],
       0
     ) <> mrYes then
    Exit;

  // ==============================
  // EKSEKUSI HAPUS
  // ==============================
  ADO_Tabel_Kategori_Pinjaman.Close;
  ADO_Tabel_Kategori_Pinjaman.SQL.Clear;
  ADO_Tabel_Kategori_Pinjaman.SQL.Text :=
    'DELETE FROM kategori_pinjaman ' +
    'WHERE id_kategori_pinjaman = ' +
    SqlSafeStr(isi_kode_kategori_pinjaman.Text);

  try
    ADO_Tabel_Kategori_Pinjaman.ExecSQL;
    ShowMessage('Data kategori pinjaman berhasil dihapus');
  except
    on E: Exception do
    begin
      ShowMessage('Gagal menghapus data:'#13 + E.Message);
      Exit;
    end;
  end;

  // ==============================
  // FINALISASI
  // ==============================
  ClearFieldsKategoriPinjaman;
  RefreshGridKategoriPinjaman;
  RefreshGridPinjaman;

  ModeView := mvNormal;
  UpdateUXStateKategoriPinjaman;
end;

//Pinjaman
procedure TForm2.tombol_hapusdata_pinjamanClick(Sender: TObject);
var
  NamaPinjamanLama: string;
begin
  // ==============================
  // MODE BATAL (Tambah / Edit)
  // ==============================
  if (mode = 'edit') or (mode = 'tambah') then
  begin
    ClearFieldsPinjaman;
	TampilSemuaDetailPinjaman;
	TampilSemuaDetailKategoriPinjaman;
	TampilSemuaAnggota;
	TampilSemuaAngsuran;

    mode := '';
    ModeView := mvNormal;
    UpdateUXStatePinjaman;
    Exit;
  end;

  // ==============================
  // VALIDASI INPUT
  // ==============================
  if Trim(isi_kode_pinjaman.Text) = '' then
  begin
    ShowMessage('Masukkan kode pinjaman terlebih dahulu!');
    isi_kode_pinjaman.SetFocus;
    Exit;
  end;

  // ==============================
  // VALIDASI DATA ADA (ANTI HAPUS HANTU)
  // ==============================
  ADO_Tabel_Pinjaman.Close;
  ADO_Tabel_Pinjaman.SQL.Clear;
  ADO_Tabel_Pinjaman.SQL.Text :=
    'SELECT id_pinjaman, nama_pinjaman FROM pinjaman ' +
    'WHERE id_pinjaman=' + SqlSafeStr(isi_kode_pinjaman.Text);
  ADO_Tabel_Pinjaman.Open;

  if ADO_Tabel_Pinjaman.RecordCount = 0 then
  begin
    ShowMessage(
      'Data pinjaman dengan kode "' +
      isi_kode_pinjaman.Text +
      '" tidak ditemukan.'
    );
    Exit;
  end;

  // ==============================
  // SIMPAN NAMA (UNTUK SINKRON KATEGORI)
  // ==============================
  NamaPinjamanLama :=
    ADO_Tabel_Pinjaman.FieldByName('nama_pinjaman').AsString;

  // ==============================
  // KONFIRMASI
  // ==============================
  if MessageDlg(
       'Hapus data pinjaman ini?',
       mtConfirmation,
       [mbYes, mbNo],
       0
     ) <> mrYes then
    Exit;

  // ==============================
  // CEK RELASI (DITAHAN DULU)
  // ==============================
  {
  if CekRelasiPinjaman(isi_kode_pinjaman.Text) then
  begin
    ShowMessage('Data tidak bisa dihapus karena masih digunakan!');
    Exit;
  end;
  }

  // ==============================
  // EKSEKUSI HAPUS
  // ==============================
  ADO_Tabel_Pinjaman.Close;
  ADO_Tabel_Pinjaman.SQL.Clear;
  ADO_Tabel_Pinjaman.SQL.Text :=
    'DELETE FROM pinjaman ' +
    'WHERE id_pinjaman=' + SqlSafeStr(isi_kode_pinjaman.Text);

  try
    ADO_Tabel_Pinjaman.ExecSQL;

    // ==============================
    // SINKRON KATEGORI (AMAN & TENANG)
    // ==============================
    SyncKategoriPinjamanSetelahHapus(NamaPinjamanLama);

    ShowMessage('Data pinjaman berhasil dihapus');
  except
    on E: Exception do
    begin
      ShowMessage('Gagal menghapus data:'#13 + E.Message);
      Exit;
    end;
  end;

  // ==============================
  // FINALISASI
  // ==============================
  ClearFieldsPinjaman;
  RefreshGridPinjaman;
  RefreshGridKategoriPinjaman;
  RefreshGridAnggota;
  RefreshGridAngsuran;

  mode := '';
  ModeView := mvNormal;
  UpdateUXStatePinjaman;
end;


//=========Batas Eksekusi============

//===================================
//Tombol Batal Cek Data
//===================================
//Anggota
procedure TForm2.tombol_kembali_utamaClick(Sender: TObject);
begin
  mode := '';
  ClearFieldsAnggota;
  TampilSemuaAnggota;
  ModeView := mvNormal;
  UpdateUXStateAnggota;
end;
//Petugas
procedure TForm2.tombol_batalcek_petugasClick(Sender: TObject);
begin
  mode := '';
  ClearFieldsPetugasKoperasi;
  TampilSemuaPetugasKoperasi;
  TampilSemuaAnggota;
  ModeView := mvNormal;
  UpdateUXStatePetugasKoperasi;
end;
//SImpanan
procedure TForm2.tombol_batal_cekdata_simpananClick(Sender: TObject);
begin
  mode := '';
  ClearFieldsSimpanan;
  TampilSemuaSimpanan;
  TampilSemuaAnggota;
  ModeView := mvNormal;
  UpdateUXStateSimpanan;
end;
//Angsuran
procedure TForm2.tombol_batal_cekdataClick(Sender: TObject);
begin
  mode := '';
  ClearFieldsAngsuran;
  TampilSemuaAngsuran;
  TampilSemuaAnggota;
  TampilSemuaDetailAngsuran;
  ModeView := mvNormal;
  UpdateUXStateAngsuran;
end;

//DetailAngsuran
procedure TForm2.tombol_batalcek_detail_angsuranClick(Sender: TObject);
begin
  mode := '';
  ClearFieldsDetailAngsuran;
  TampilSemuaDetailAngsuran;
  TampilSemuaAngsuran;
  ModeView := mvNormal;
  UpdateUXStateDetailAngsuran;
end;

//KategoriPinjaman
procedure TForm2.tombol_batalcek_kategori_pinjamanClick(Sender: TObject);
begin
  mode := '';
  ClearFieldsKategoriPinjaman;
  TampilSemuaDetailKategoriPinjaman;
  TampilSemuaDetailPinjaman;
  ModeView := mvNormal;
  UpdateUXStateKategoriPinjaman;
end;

//Pinjaman
procedure TForm2.tombol_batalcek_pinjamanClick(Sender: TObject);
begin
  mode := '';
  ClearFieldsPinjaman;
  TampilSemuaDetailPinjaman;
  TampilSemuaAnggota;
  TampilSemuaAngsuran;
  ModeView := mvNormal;
  UpdateUXStatePinjaman;
end;

//=========Batas Eksekusi============

//===================================
//Fitur Klik 2x DBGrid Cek Data 
//===================================
//Anggota
procedure TForm2.DBGrid_AnggotaCellClick(Column: TColumn);
begin
  if ADO_Tabel_Anggota.RecordCount = 0 then Exit;

  isi_kode_anggota.Text :=
    ADO_Tabel_Anggota.FieldByName('id_anggota').AsString;
  isi_nama_lengkap_anggota.Text :=
    ADO_Tabel_Anggota.FieldByName('nama_lengkap').AsString;
  isi_alamat_anggota.Text :=
    ADO_Tabel_Anggota.FieldByName('alamat').AsString;
  isi_tempat_lahir_anggota.Text :=
    ADO_Tabel_Anggota.FieldByName('tempat_lahir').AsString;

  if not ADO_Tabel_Anggota.FieldByName('tanggal_lahir').IsNull then
  begin
    kalender_tanggal_lahir_anggota.Checked := True;
    kalender_tanggal_lahir_anggota.Format := 'dd/MM/yyyy';
    kalender_tanggal_lahir_anggota.Date :=
      ADO_Tabel_Anggota.FieldByName('tanggal_lahir').AsDateTime;
  end
  else
  begin
    kalender_tanggal_lahir_anggota.Checked := False;
    kalender_tanggal_lahir_anggota.Format := ' ';
  end;

  pilih_jeniskelamin_anggota.Text :=
    ADO_Tabel_Anggota.FieldByName('jenis_kelamin').AsString;
  pilih_status_anggota.Text :=
    ADO_Tabel_Anggota.FieldByName('status').AsString;
  isi_nomor_telepon_anggota.Text :=
    ADO_Tabel_Anggota.FieldByName('nomor_telepon').AsString;
  isi_keterangan_anggota.Text :=
    ADO_Tabel_Anggota.FieldByName('keterangan').AsString;

  mode := '';
  ModeView := mvLihat;
  UpdateUXStateAnggota;
end;

//Petugas
procedure TForm2.DBGrid_PetugasKoperasiCellClick(Column: TColumn);
var
  IDAnggota: string;
begin
  if ADO_Tabel_PetugasKoperasi.RecordCount = 0 then Exit;

  isi_kode_petugas_koperasi.Text :=
    ADO_Tabel_PetugasKoperasi.FieldByName('id_petugas').AsString;
  isi_nama_petugas.Text :=
    ADO_Tabel_PetugasKoperasi.FieldByName('nama_petugas').AsString;
  isi_alamat_petugas.Text :=
    ADO_Tabel_PetugasKoperasi.FieldByName('alamat').AsString;
  isi_tempat_lahir_petugas.Text :=
    ADO_Tabel_PetugasKoperasi.FieldByName('tempat_lahir').AsString;

  if not ADO_Tabel_PetugasKoperasi.FieldByName('tanggal_lahir').IsNull then
  begin
    kalender_tanggal_lahir_petugas.Checked := True;
    kalender_tanggal_lahir_petugas.Format := 'dd/MM/yyyy';
    kalender_tanggal_lahir_petugas.Date :=
      ADO_Tabel_PetugasKoperasi.FieldByName('tanggal_lahir').AsDateTime;
  end
  else
  begin
    kalender_tanggal_lahir_petugas.Checked := False;
    kalender_tanggal_lahir_petugas.Format := ' ';
  end;

  isi_nomor_telepon_petugas.Text :=
    ADO_Tabel_PetugasKoperasi.FieldByName('nomor_telepon').AsString;
  keterangan_petugas.Text :=
    ADO_Tabel_PetugasKoperasi.FieldByName('keterangan').AsString;

  // =========================
  // >>> RELASI COMBOBOX <<<
  // =========================
  IDAnggota := '';
  if not ADO_Tabel_PetugasKoperasi.FieldByName('id_anggota').IsNull then
    IDAnggota :=
      ADO_Tabel_PetugasKoperasi.FieldByName('id_anggota').AsString;

  SetComboAnggotaByID(IDAnggota);

  mode := '';
  ModeView := mvLihat;
  UpdateUXStatePetugasKoperasi;
end;

//Simpanan
procedure TForm2.DBGrid_SimpananCellClick(Column: TColumn);
var
  IDAnggota: string;
begin
  if ADO_Tabel_Simpanan.RecordCount = 0 then Exit;

  isi_kode_simpanan.Text :=
    ADO_Tabel_Simpanan.FieldByName('id_simpanan').AsString;

  isi_nama_simpanan.Text :=
    ADO_Tabel_Simpanan.FieldByName('nama_simpanan').AsString;

  isi_besaran_simpanan.Text :=
    ADO_Tabel_Simpanan.FieldByName('besar_simpanan').AsString;

  isi_keterangan_simpanan.Text :=
    ADO_Tabel_Simpanan.FieldByName('keterangan').AsString;

  // =========================
  // TANGGAL
  // =========================
  if not ADO_Tabel_Simpanan.FieldByName('tanggal_simpanan').IsNull then
  begin
    kalender_tanggal_simpanan.Checked := True;
    kalender_tanggal_simpanan.Format := 'dd/MM/yyyy';
    kalender_tanggal_simpanan.Date :=
      ADO_Tabel_Simpanan.FieldByName('tanggal_simpanan').AsDateTime;
  end
  else
  begin
    kalender_tanggal_simpanan.Checked := False;
    kalender_tanggal_simpanan.Format := ' ';
  end;

  // =========================
  // RELASI COMBOBOX ANGGOTA
  // =========================
  IDAnggota := '';
  if not ADO_Tabel_Simpanan.FieldByName('id_anggota').IsNull then
    IDAnggota :=
      ADO_Tabel_Simpanan.FieldByName('id_anggota').AsString;

  LoadComboAnggotaSimpanan;
  SetComboAnggotaSimpananByID(IDAnggota);

  mode := '';
  ModeView := mvLihat;
  UpdateUXStateSimpanan;
end;

//Angsuran
procedure TForm2.DBGrid_AngsuranCellClick(Column: TColumn);
var
  IDAnggota        : string;
begin
  if ADO_Tabel_Angsuran.RecordCount = 0 then Exit;

  // =========================
  // FIELD UTAMA
  // =========================
  isi_kode_angsuran.Text :=
    ADO_Tabel_Angsuran.FieldByName('id_angsuran').AsString;

  isi_urutan_angsuran.Text :=
    ADO_Tabel_Angsuran.FieldByName('angsuran_ke').AsString;

  isi_besaran_angsuran.Text :=
    ADO_Tabel_Angsuran.FieldByName('besaran_angsuran').AsString;

  isi_keterangan_angsuran.Text :=
    ADO_Tabel_Angsuran.FieldByName('keterangan').AsString;

  // =========================
  // TANGGAL PEMBAYARAN
  // =========================
  if not ADO_Tabel_Angsuran
        .FieldByName('tanggal_pembayaran').IsNull then
  begin
    kalender_tanggal_pembayaran.Checked := True;
    kalender_tanggal_pembayaran.Format := 'dd/MM/yyyy';
    kalender_tanggal_pembayaran.Date :=
      ADO_Tabel_Angsuran
        .FieldByName('tanggal_pembayaran').AsDateTime;
  end
  else
  begin
    kalender_tanggal_pembayaran.Checked := False;
    kalender_tanggal_pembayaran.Format := ' ';
  end;

  // =========================
  // RELASI DETAIL ANGSURAN
  // (PAKAI HELPER DA-XXX)
  // =========================
  SyncDetailAngsuranFromGrid;

  // =========================
  // RELASI ANGGOTA
  // =========================
  IDAnggota := '';
  if not ADO_Tabel_Angsuran
        .FieldByName('id_anggota').IsNull then
    IDAnggota :=
      ADO_Tabel_Angsuran
        .FieldByName('id_anggota').AsString;

  LoadComboAnggotaAngsuran;
  SetComboAnggotaAngsuranByID(IDAnggota);

  // =========================
  // SNAPSHOT DATA LAMA
  // =========================
  DataLamaAngsuran.kode         := isi_kode_angsuran.Text;
  DataLamaAngsuran.urutanangsur := isi_urutan_angsuran.Text;
  DataLamaAngsuran.besarangsur  := isi_besaran_angsuran.Text;
  DataLamaAngsuran.ket          := isi_keterangan_angsuran.Text;
  DataLamaAngsuran.idAnggota    := IDAnggota;

  DataLamaAngsuran.tglAda :=
    kalender_tanggal_pembayaran.Checked;

  if DataLamaAngsuran.tglAda then
    DataLamaAngsuran.tgl :=
      kalender_tanggal_pembayaran.Date;

  // =========================
  // KUNCI ID LAMA
  // =========================
  KodeAngsuranLama := DataLamaAngsuran.kode;

  // =========================
  // MODE VIEW
  // =========================
  mode := '';
  ModeView := mvLihat;
  UpdateUXStateAngsuran;
end;


//DetailAngsuran
procedure TForm2.DBGrid_Detail_AngsuranCellClick(Column: TColumn);
var
  IDAngsuran: string;
begin
  if ADO_Tabel_Detail_Angsuran.IsEmpty then Exit;

  // =========================
  // KUNCI ID DETAIL (INI KUNCI NYAWA)
  // =========================
  KodeDetailAngsuranLama :=
    ADO_Tabel_Detail_Angsuran
      .FieldByName('id_detail_angsuran')
      .AsInteger;

  // =========================
  // AMBIL ID ANGSURAN
  // =========================
  IDAngsuran := '';
  if not ADO_Tabel_Detail_Angsuran
        .FieldByName('id_angsuran').IsNull then
    IDAngsuran :=
      ADO_Tabel_Detail_Angsuran
        .FieldByName('id_angsuran').AsString;

  // =========================
  // HELPER COMBO (VIEW MODE)
  // =========================
     HelperLoadComboAngsuran;
     HelperSetComboAngsuranByID(
     ADO_Tabel_Detail_Angsuran.FieldByName('id_angsuran').AsString
    );
     HelperLoadBesaranAngsuran(
     ADO_Tabel_Detail_Angsuran.FieldByName('id_angsuran').AsString
    );

  // =========================
  // TANGGAL JATUH TEMPO
  // =========================
  if not ADO_Tabel_Detail_Angsuran
        .FieldByName('tanggal_jatuh_tempo').IsNull then
  begin
    kalender_jatuhtempo.Checked := True;
    kalender_jatuhtempo.Format := 'dd/MM/yyyy';
    kalender_jatuhtempo.Date :=
      ADO_Tabel_Detail_Angsuran
        .FieldByName('tanggal_jatuh_tempo').AsDateTime;
  end
  else
  begin
    kalender_jatuhtempo.Checked := False;
    kalender_jatuhtempo.Format := ' ';
  end;

  // =========================
  // BESARAN & KETERANGAN
  // =========================
  pilih_besaran_angsuran.Text :=
    ADO_Tabel_Detail_Angsuran
      .FieldByName('besaran_angsuran').AsString;

  isi_keterangan_detailangsuran.Text :=
    ADO_Tabel_Detail_Angsuran
      .FieldByName('keterangan').AsString;

  // =========================
  // MODE VIEW
  // =========================
  mode := '';
  ModeView := mvLihat;
  UpdateUXStateDetailAngsuran;
end;


//KategoriPinjaman
// KategoriPinjaman
procedure TForm2.DBGrid_Kategori_PinjamanCellClick(Column: TColumn);
begin
  if ADO_Tabel_Kategori_Pinjaman.IsEmpty then Exit;

  // =========================
  // SNAPSHOT DATA LAMA (KUNCI)
  // =========================
  IDKategoriLama :=
    ADO_Tabel_Kategori_Pinjaman
      .FieldByName('id_kategori_pinjaman')
      .AsString;

  NamaKategoriLama :=
    ADO_Tabel_Kategori_Pinjaman
      .FieldByName('nama_kategori')
      .AsString;

  // =========================
  // ISI FIELD (DISPLAY SAJA)
  // =========================
  isi_kode_kategori_pinjaman.Text := IDKategoriLama;

  // ComboBox: tampilkan TEXT saja
  isi_kode_namapinjaman.Text := NamaKategoriLama;

  mode := '';
  ModeView := mvLihat;
  UpdateUXStateKategoriPinjaman;
end;


//Pinjaman
procedure TForm2.DBGrid_PinjamanCellClick(Column: TColumn);
var
  IDAnggota  : string;
  IDAngsuran : string;
begin
  if ADO_Tabel_Pinjaman.RecordCount = 0 then Exit;

  isi_kode_pinjaman.Text :=
    ADO_Tabel_Pinjaman.FieldByName('id_pinjaman').AsString;

  isi_nama_pinjaman.Text :=
    ADO_Tabel_Pinjaman.FieldByName('nama_pinjaman').AsString;

  isi_besaran_pinjaman.Text :=
    ADO_Tabel_Pinjaman.FieldByName('besaran_pinjaman').AsString;

  isi_keterangan_pinjaman.Text :=
    ADO_Tabel_Pinjaman.FieldByName('keterangan').AsString;

  // ---- TANGGAL ----
  SetDatePicker(kalender_tanggal_pengajuan,
    ADO_Tabel_Pinjaman.FieldByName('tanggal_pengajuan'));

  SetDatePicker(kaleneder_tanggal_penyerahan_pinjaman,
    ADO_Tabel_Pinjaman.FieldByName('tanggal_penyetujuan'));

  SetDatePicker(kalender_tanggal_pinjaman_dihitung,
    ADO_Tabel_Pinjaman.FieldByName('tanggal_peminjaman'));

  SetDatePicker(kalender_tanggal_pelunasan,
    ADO_Tabel_Pinjaman.FieldByName('tanggal_pelunasan'));

  // =========================
  // RELASI ANGGOTA
  // =========================
  IDAnggota := '';
  if not ADO_Tabel_Pinjaman.FieldByName('id_anggota').IsNull then
    IDAnggota :=
      ADO_Tabel_Pinjaman.FieldByName('id_anggota').AsString;

  LoadComboAnggotaPinjaman;
  SetComboAnggotaPinjamanByID(IDAnggota);

  // =========================
  // RELASI ANGSURAN
  // =========================
  IDAngsuran := '';
  if not ADO_Tabel_Pinjaman.FieldByName('id_angsuran').IsNull then
    IDAngsuran :=
      ADO_Tabel_Pinjaman.FieldByName('id_angsuran').AsString;

  LoadComboAngsuranPinjaman;
  pilih_kode_angsuran_pinjaman.Text := IDAngsuran;

  mode := '';
  ModeView := mvLihat;
  UpdateUXStatePinjaman;
end;


//=========Batas Eksekusi============

//===================================
//RefreshGrid
//===================================
procedure TForm2.FormShow(Sender: TObject);
begin
 // Master
  LoadComboAnggota;
  LoadComboAngsuran;
  LoadComboAnggotaSimpanan;
  LoadComboAnggotaAngsuran;
  HelperLoadComboAngsuran;
  HelperLockComboAngsuran(False);
  LoadComboAnggotaPinjaman;
  LoadComboAngsuranPinjaman;
  LoadComboNamaKategoriPinjaman;
 // 1. Inisialisasi MODE & UX
  ModeView := mvNormal;
  mode := '';
  UpdateUXStateAnggota;
  UpdateUXStatePetugasKoperasi;
  UpdateUXStateSimpanan;
  UpdateUXStateAngsuran;
  UpdateUXStateDetailAngsuran;
  UpdateUXStateKategoriPinjaman;
  UpdateUXStatePinjaman;

  // 2. DATA
  RefreshGridAnggota;
  RefreshGridPetugasKoperasi;
  RefreshGridSimpanan;
  RefreshGridAngsuran;
  RefreshGridDetailAngsuran;
  RefreshGridKategoriPinjaman;
  RefreshGridPinjaman;
end;

//=========Batas Eksekusi============

procedure TForm2.N1Click(Sender: TObject);
begin
  if MessageDlg('Kembali ke halaman login?',
    mtConfirmation, [mbYes, mbNo], 0) = mrYes then
  begin
    // Kalau TIDAK ingat login, bersihkan field
    if not Form1.ingat_login.Checked then
    begin
      Form1.isi_username.Clear;
      Form1.isi_password.Clear;
    end;

    Form1.Show;
    Form2.Hide;
  end;
end;

procedure TForm2.CloseApp1Click(Sender: TObject);
begin
if (MessageDlg('Ingin menutup aplikasi ini?',mtConfirmation,[mbOK, mbCancel],0)=mrOK) then
//HapusLogin;
Application.Terminate;
end;


//Pendukung ComboBox Relasi
procedure TForm2.pilih_kode_kategoriEnter(Sender: TObject);
begin
  if mode = 'edit' then
  begin
    ShowMessage(
      'Detail angsuran tidak dapat diubah di sini.' + #13 +
      'Silakan ubah melalui menu Detail Angsuran.'
    );
    pilih_kode_kategori.Enabled := False;
  end;
end;

//Plugin pilih_kode_angsuran
procedure TForm2.pilih_kode_angsuranChange(Sender: TObject);
var
  ID: string;
begin
  if mode = '' then Exit;

  // =========================
  // SUMBER KEBENARAN = COMBO
  // =========================
  ID := Trim(pilih_kode_angsuran.Text);
  if ID = '' then Exit;

  // =========================
  // UPDATE ID EDIT (PENTING!)
  // =========================
  if mode = 'edit' then
    IDAngsuranEdit := ID;

  // =========================
  // RESET BESARAN
  // =========================
  pilih_besaran_angsuran.Enabled := True;
  pilih_besaran_angsuran.Items.Clear;
  pilih_besaran_angsuran.Text := '';
  pilih_besaran_angsuran.ItemIndex := -1;

  // =========================
  // LOAD BESARAN SESUAI ID BARU
  // =========================
  HelperLoadBesaranAngsuran(ID);

  if pilih_besaran_angsuran.Items.Count > 0 then
  begin
    pilih_besaran_angsuran.ItemIndex := 0;
    pilih_besaran_angsuran.Text :=
      pilih_besaran_angsuran.Items[0];
    pilih_besaran_angsuran.Enabled := False;
  end;
end;




//DBGrid ReadOnly
procedure TForm2.DBGrid_PinjamanKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  Key := 0;
  DBGrid_Pinjaman.ReadOnly := True;
  DBGrid_Pinjaman.Options := DBGrid_Pinjaman.Options - [dgEditing, dgAlwaysShowEditor];
end;

procedure TForm2.DBGrid_Kategori_PinjamanKeyDown(Sender: TObject;
  var Key: Word; Shift: TShiftState);
begin
  Key := 0;
  DBGrid_Kategori_Pinjaman.ReadOnly := True;
  DBGrid_Kategori_Pinjaman.Options := DBGrid_Kategori_Pinjaman.Options - [dgEditing, dgAlwaysShowEditor];
end;

procedure TForm2.DBGrid_Detail_AngsuranKeyDown(Sender: TObject;
  var Key: Word; Shift: TShiftState);
begin
  Key := 0;
  DBGrid_Detail_Angsuran.ReadOnly := True;
  DBGrid_Detail_Angsuran.Options := DBGrid_Detail_Angsuran.Options - [dgEditing, dgAlwaysShowEditor];
end;

procedure TForm2.DBGrid_AngsuranKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  Key := 0;
  DBGrid_Angsuran.ReadOnly := True;
  DBGrid_Angsuran.Options := DBGrid_Angsuran.Options - [dgEditing, dgAlwaysShowEditor];
end;

procedure TForm2.DBGrid_SimpananKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  Key := 0;
  DBGrid_Simpanan.ReadOnly := True;
  DBGrid_Simpanan.Options := DBGrid_Simpanan.Options - [dgEditing, dgAlwaysShowEditor];
end;

procedure TForm2.DBGrid_PetugasKoperasiKeyDown(Sender: TObject;
  var Key: Word; Shift: TShiftState);
begin
  Key := 0;
  DBGrid_PetugasKoperasi.ReadOnly := True;
  DBGrid_PetugasKoperasi.Options := DBGrid_PetugasKoperasi.Options - [dgEditing, dgAlwaysShowEditor];
end;

procedure TForm2.DBGrid_AnggotaKeyDown(Sender: TObject; var Key: Word;
  Shift: TShiftState);
begin
  Key := 0;
  DBGrid_Anggota.ReadOnly := True;
  DBGrid_Anggota.Options := DBGrid_Anggota.Options - [dgEditing, dgAlwaysShowEditor];
end;

procedure TForm2.QRDBText15Print(sender: TObject; var Value: String);
begin
  Value := 'DA-' + FormatFloat('000', StrToIntDef(Value, 0));
end;

//Print Data
procedure TForm2.tombol_print_anggotaClick(Sender: TObject);
begin
PrintData_Anggota.Preview;
end;

procedure TForm2.tombol_print_data_petugasClick(Sender: TObject);
begin
PrintData_Petugas.Preview;
end;

procedure TForm2.tombol_print_data_simpananClick(Sender: TObject);
begin
PrintData_Simpanan.Preview;
end;

procedure TForm2.tombol_printdata_angsuranClick(Sender: TObject);
begin
PrintData_Angsuran.Preview;
end;

procedure TForm2.tombol_printdata_detail_angsuranClick(Sender: TObject);
begin
PrintData_DetailAngsuran.Preview;
end;

procedure TForm2.tombol_printdata_kategori_pinjamanClick(Sender: TObject);
begin
PrintData_KategoriPinjaman.Preview;
end;

procedure TForm2.tombol_printdata_pinjamanClick(Sender: TObject);
begin
PrintData_Pinjaman.Preview;
end;

procedure TForm2.QRDBText37Print(sender: TObject; var Value: String);
begin
  // Kalau ID kosong
  if Trim(Value) = '' then
  begin
    Value := '-';
    Exit;
  end;

  // Lookup nama anggota berdasarkan ID
  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT nama_lengkap ' +
    'FROM anggota ' +
    'WHERE id_anggota = ' + SqlSafeStr(Value);
  QTemp.Open;

  if not QTemp.IsEmpty then
    Value := QTemp.FieldByName('nama_lengkap').AsString
  else
    Value := '(Kosong)';

  QTemp.Close;
end;

procedure TForm2.QRDBText10Print(sender: TObject; var Value: String);
begin
  // Kalau ID kosong
  if Trim(Value) = '' then
  begin
    Value := '-';
    Exit;
  end;

  // Lookup nama anggota berdasarkan ID
  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT nama_lengkap ' +
    'FROM anggota ' +
    'WHERE id_anggota = ' + SqlSafeStr(Value);
  QTemp.Open;

  if not QTemp.IsEmpty then
    Value := QTemp.FieldByName('nama_lengkap').AsString
  else
    Value := '(Kosong)';

  QTemp.Close;
end;

procedure TForm2.QRDBText31Print(sender: TObject; var Value: String);
begin
  // Kalau ID kosong
  if Trim(Value) = '' then
  begin
    Value := '-';
    Exit;
  end;

  // Lookup nama anggota berdasarkan ID
  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT nama_lengkap ' +
    'FROM anggota ' +
    'WHERE id_anggota = ' + SqlSafeStr(Value);
  QTemp.Open;

  if not QTemp.IsEmpty then
    Value := QTemp.FieldByName('nama_lengkap').AsString
  else
    Value := '(Kosong)';

  QTemp.Close;
end;

procedure TForm2.QRDBText16Print(sender: TObject; var Value: String);
begin
  // Kalau ID kosong
  if Trim(Value) = '' then
  begin
    Value := '-';
    Exit;
  end;

  // Lookup nama anggota berdasarkan ID
  QTemp.Close;
  QTemp.SQL.Text :=
    'SELECT nama_lengkap ' +
    'FROM anggota ' +
    'WHERE id_anggota = ' + SqlSafeStr(Value);
  QTemp.Open;

  if not QTemp.IsEmpty then
    Value := QTemp.FieldByName('nama_lengkap').AsString
  else
    Value := '(Kosong)';

  QTemp.Close;
end;

end.
