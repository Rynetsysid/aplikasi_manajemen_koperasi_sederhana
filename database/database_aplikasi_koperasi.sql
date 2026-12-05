-- MariaDB dump 10.19  Distrib 10.4.32-MariaDB, for Win64 (AMD64)
--
-- Host: localhost    Database: database_aplikasi_koperasi
-- ------------------------------------------------------
-- Server version	10.4.32-MariaDB

/*!40101 SET @OLD_CHARACTER_SET_CLIENT=@@CHARACTER_SET_CLIENT */;
/*!40101 SET @OLD_CHARACTER_SET_RESULTS=@@CHARACTER_SET_RESULTS */;
/*!40101 SET @OLD_COLLATION_CONNECTION=@@COLLATION_CONNECTION */;
/*!40101 SET NAMES utf8mb4 */;
/*!40103 SET @OLD_TIME_ZONE=@@TIME_ZONE */;
/*!40103 SET TIME_ZONE='+00:00' */;
/*!40014 SET @OLD_UNIQUE_CHECKS=@@UNIQUE_CHECKS, UNIQUE_CHECKS=0 */;
/*!40014 SET @OLD_FOREIGN_KEY_CHECKS=@@FOREIGN_KEY_CHECKS, FOREIGN_KEY_CHECKS=0 */;
/*!40101 SET @OLD_SQL_MODE=@@SQL_MODE, SQL_MODE='NO_AUTO_VALUE_ON_ZERO' */;
/*!40111 SET @OLD_SQL_NOTES=@@SQL_NOTES, SQL_NOTES=0 */;

--
-- Current Database: `database_aplikasi_koperasi`
--

CREATE DATABASE /*!32312 IF NOT EXISTS*/ `database_aplikasi_koperasi` /*!40100 DEFAULT CHARACTER SET utf8mb4 COLLATE utf8mb4_general_ci */;

USE `database_aplikasi_koperasi`;

--
-- Table structure for table `anggota`
--

DROP TABLE IF EXISTS `anggota`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `anggota` (
  `id_anggota` char(10) NOT NULL,
  `nama_lengkap` varchar(20) NOT NULL,
  `alamat` varchar(20) DEFAULT NULL,
  `tempat_lahir` varchar(15) DEFAULT NULL,
  `tanggal_lahir` date DEFAULT NULL,
  `jenis_kelamin` char(10) DEFAULT NULL,
  `status` varchar(10) DEFAULT NULL,
  `nomor_telepon` varchar(13) DEFAULT NULL,
  `keterangan` varchar(20) DEFAULT NULL,
  PRIMARY KEY (`id_anggota`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `anggota`
--

LOCK TABLES `anggota` WRITE;
/*!40000 ALTER TABLE `anggota` DISABLE KEYS */;
INSERT INTO `anggota` VALUES ('KPD-01','Asep Jaswari','Desa Cisereh','Bandung','1985-10-10','Laki-Laki','Aktif','081987332344','Petani Jagung'),('KPD-02','Siti Manawa','Desa Cikeusal','Serang','1980-10-16','Perempuan','Pasif','087823439434','Ibu Rumah Tangga'),('KPD-03','Aisyah Nuri','Kota Serang','Aceh','2005-07-05','Perempuan','Non-Aktif','083843244564','Mahasiswa');
/*!40000 ALTER TABLE `anggota` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `angsuran`
--

DROP TABLE IF EXISTS `angsuran`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `angsuran` (
  `id_angsuran` char(10) NOT NULL,
  `id_anggota` char(10) DEFAULT NULL,
  `tanggal_pembayaran` date DEFAULT NULL,
  `angsuran_ke` varchar(10) DEFAULT NULL,
  `besaran_angsuran` char(15) NOT NULL,
  `keterangan` varchar(20) DEFAULT NULL,
  PRIMARY KEY (`id_angsuran`),
  KEY `fk_angsuran_anggota` (`id_anggota`),
  CONSTRAINT `fk_angsuran_anggota` FOREIGN KEY (`id_anggota`) REFERENCES `anggota` (`id_anggota`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `angsuran`
--

LOCK TABLES `angsuran` WRITE;
/*!40000 ALTER TABLE `angsuran` DISABLE KEYS */;
INSERT INTO `angsuran` VALUES ('AN-01','KPD-01','2025-09-08','1','100.000',''),('AN-02','KPD-02','2025-10-16','2','50.000',''),('AN-03','KPD-03','2025-08-15','10','30.000','');
/*!40000 ALTER TABLE `angsuran` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `detail_angsuran`
--

DROP TABLE IF EXISTS `detail_angsuran`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `detail_angsuran` (
  `id_detail_angsuran` int(11) NOT NULL AUTO_INCREMENT,
  `id_angsuran` char(10) NOT NULL,
  `tanggal_jatuh_tempo` date DEFAULT NULL,
  `besaran_angsuran` varchar(15) NOT NULL,
  `keterangan` varchar(20) DEFAULT NULL,
  PRIMARY KEY (`id_detail_angsuran`),
  KEY `fk_detail_angsuran` (`id_angsuran`),
  CONSTRAINT `fk_detail_angsuran` FOREIGN KEY (`id_angsuran`) REFERENCES `angsuran` (`id_angsuran`)
) ENGINE=InnoDB AUTO_INCREMENT=4 DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `detail_angsuran`
--

LOCK TABLES `detail_angsuran` WRITE;
/*!40000 ALTER TABLE `detail_angsuran` DISABLE KEYS */;
INSERT INTO `detail_angsuran` VALUES (1,'AN-01','2025-10-17','100.000',''),(2,'AN-02','2025-11-14','50.000',''),(3,'AN-03','2025-11-27','30.000','');
/*!40000 ALTER TABLE `detail_angsuran` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `kategori_pinjaman`
--

DROP TABLE IF EXISTS `kategori_pinjaman`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `kategori_pinjaman` (
  `id_kategori_pinjaman` char(10) NOT NULL,
  `nama_kategori` varchar(25) DEFAULT NULL,
  PRIMARY KEY (`id_kategori_pinjaman`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `kategori_pinjaman`
--

LOCK TABLES `kategori_pinjaman` WRITE;
/*!40000 ALTER TABLE `kategori_pinjaman` DISABLE KEYS */;
INSERT INTO `kategori_pinjaman` VALUES ('DKP-01','Pinjaman Aisyah'),('DKP-02','Pinjaman Asep'),('DKP-03','Pinjaman Siti');
/*!40000 ALTER TABLE `kategori_pinjaman` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `petugas_koperasi`
--

DROP TABLE IF EXISTS `petugas_koperasi`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `petugas_koperasi` (
  `id_petugas` char(10) NOT NULL,
  `id_anggota` char(10) DEFAULT NULL,
  `nama_petugas` varchar(25) NOT NULL,
  `alamat` varchar(25) DEFAULT NULL,
  `nomor_telepon` varchar(13) DEFAULT NULL,
  `tempat_lahir` varchar(15) DEFAULT NULL,
  `tanggal_lahir` date DEFAULT NULL,
  `keterangan` varchar(20) DEFAULT NULL,
  PRIMARY KEY (`id_petugas`),
  KEY `fk_petugas_anggota` (`id_anggota`),
  CONSTRAINT `fk_petugas_anggota` FOREIGN KEY (`id_anggota`) REFERENCES `anggota` (`id_anggota`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `petugas_koperasi`
--

LOCK TABLES `petugas_koperasi` WRITE;
/*!40000 ALTER TABLE `petugas_koperasi` DISABLE KEYS */;
INSERT INTO `petugas_koperasi` VALUES ('KPP-01','KPD-03','Riyan','Desa Sentul','083813129280','Serang','2006-02-13','Staff'),('KPP-02','KPD-02','Aska','Desa Sentul','087828643432','Kuningan','2005-05-05','Staff'),('KPP-03','KPD-01','Eko Yuli','Desa Sentul','083184394345','Serang','2005-08-26','Staff');
/*!40000 ALTER TABLE `petugas_koperasi` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `pinjaman`
--

DROP TABLE IF EXISTS `pinjaman`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `pinjaman` (
  `id_pinjaman` char(10) NOT NULL,
  `id_anggota` char(10) DEFAULT NULL,
  `id_angsuran` char(10) DEFAULT NULL,
  `nama_pinjaman` varchar(25) DEFAULT NULL,
  `besaran_pinjaman` char(15) DEFAULT NULL,
  `tanggal_pengajuan` date DEFAULT NULL,
  `tanggal_penyetujuan` date DEFAULT NULL,
  `tanggal_peminjaman` date DEFAULT NULL,
  `tanggal_pelunasan` date DEFAULT NULL,
  `keterangan` varchar(20) DEFAULT NULL,
  PRIMARY KEY (`id_pinjaman`),
  KEY `fk_pinjaman_anggota` (`id_anggota`),
  KEY `fk_pinjaman_angsuran` (`id_angsuran`),
  CONSTRAINT `fk_pinjaman_anggota` FOREIGN KEY (`id_anggota`) REFERENCES `anggota` (`id_anggota`),
  CONSTRAINT `fk_pinjaman_angsuran` FOREIGN KEY (`id_angsuran`) REFERENCES `angsuran` (`id_angsuran`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `pinjaman`
--

LOCK TABLES `pinjaman` WRITE;
/*!40000 ALTER TABLE `pinjaman` DISABLE KEYS */;
INSERT INTO `pinjaman` VALUES ('PP-01','KPD-01','AN-01','Pinjaman Asep','10.000.000','2025-02-02','2025-02-05','2025-02-06','2026-02-12','Telat Denda'),('PP-02','KPD-02','AN-02','Pinjaman Siti','5.000.000','2025-03-03','2025-03-12','2025-03-14','2026-02-12','Telat Penjara'),('PP-03','KPD-03','AN-03','Pinjaman Aisyah','1.000.000','2025-02-19','2025-02-22','2025-02-23','2026-02-28','Longgar');
/*!40000 ALTER TABLE `pinjaman` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `simpanan`
--

DROP TABLE IF EXISTS `simpanan`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `simpanan` (
  `id_simpanan` char(10) NOT NULL,
  `nama_simpanan` varchar(25) DEFAULT NULL,
  `id_anggota` char(10) NOT NULL,
  `tanggal_simpanan` date DEFAULT NULL,
  `besar_simpanan` char(10) DEFAULT NULL,
  `keterangan` varchar(15) DEFAULT NULL,
  PRIMARY KEY (`id_simpanan`),
  KEY `fk_simpanan_anggota` (`id_anggota`),
  CONSTRAINT `fk_simpanan_anggota` FOREIGN KEY (`id_anggota`) REFERENCES `anggota` (`id_anggota`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `simpanan`
--

LOCK TABLES `simpanan` WRITE;
/*!40000 ALTER TABLE `simpanan` DISABLE KEYS */;
INSERT INTO `simpanan` VALUES ('SP-01','Simpanan Asep','KPD-01','2025-06-16','5.000.000','Aktif'),('SP-02','Simpanan Siti','KPD-02','2025-03-11','500.000','Tarik'),('SP-03','Simpanan Aisyah','KPD-03','2025-04-18','3.000.000','Aktif');
/*!40000 ALTER TABLE `simpanan` ENABLE KEYS */;
UNLOCK TABLES;

--
-- Table structure for table `user`
--

DROP TABLE IF EXISTS `user`;
/*!40101 SET @saved_cs_client     = @@character_set_client */;
/*!40101 SET character_set_client = utf8 */;
CREATE TABLE `user` (
  `id_user` int(11) NOT NULL AUTO_INCREMENT,
  `username` varchar(50) NOT NULL,
  `password` varchar(255) NOT NULL,
  `nama_lengkap` varchar(100) DEFAULT '',
  `role` varchar(30) DEFAULT 'admin',
  PRIMARY KEY (`id_user`),
  UNIQUE KEY `username` (`username`)
) ENGINE=InnoDB AUTO_INCREMENT=2 DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci;
/*!40101 SET character_set_client = @saved_cs_client */;

--
-- Dumping data for table `user`
--

LOCK TABLES `user` WRITE;
/*!40000 ALTER TABLE `user` DISABLE KEYS */;
INSERT INTO `user` VALUES (1,'admin','123','Administrator','admin');
/*!40000 ALTER TABLE `user` ENABLE KEYS */;
UNLOCK TABLES;
/*!40103 SET TIME_ZONE=@OLD_TIME_ZONE */;

/*!40101 SET SQL_MODE=@OLD_SQL_MODE */;
/*!40014 SET FOREIGN_KEY_CHECKS=@OLD_FOREIGN_KEY_CHECKS */;
/*!40014 SET UNIQUE_CHECKS=@OLD_UNIQUE_CHECKS */;
/*!40101 SET CHARACTER_SET_CLIENT=@OLD_CHARACTER_SET_CLIENT */;
/*!40101 SET CHARACTER_SET_RESULTS=@OLD_CHARACTER_SET_RESULTS */;
/*!40101 SET COLLATION_CONNECTION=@OLD_COLLATION_CONNECTION */;
/*!40111 SET SQL_NOTES=@OLD_SQL_NOTES */;

-- Dump completed on 2026-12-04 11:16:05
