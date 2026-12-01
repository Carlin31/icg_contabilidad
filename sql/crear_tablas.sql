-- Contabilidad ICG: tablas del historial de IVA (SQL Server).
-- El programa las crea solo al iniciar si no existen; este script es para crearlas a mano.
IF DB_ID('ContabilidadICG') IS NULL CREATE DATABASE ContabilidadICG;
GO
USE ContabilidadICG;
GO
IF OBJECT_ID('dbo.iva_calculos') IS NULL
BEGIN
CREATE TABLE iva_calculos (
	id INTEGER NOT NULL IDENTITY, 
	anio INTEGER NOT NULL, 
	mes INTEGER NOT NULL, 
	creado_en DATETIME NOT NULL, 
	usuario NVARCHAR(100) NULL, 
	motor NVARCHAR(20) NULL, 
	definitivo BIT NOT NULL, 
	ajuste_l57 FLOAT NULL, 
	acreditado FLOAT NULL, 
	remanente_inicio FLOAT NULL, 
	ventas_16 FLOAT NULL, 
	ventas_0 FLOAT NULL, 
	iva_trasladado FLOAT NULL, 
	iva_acreditable FLOAT NULL, 
	saldo_mes FLOAT NULL, 
	saldo_final FLOAT NULL, 
	remanente_cierre FLOAT NULL, 
	sugerencia_acreditar FLOAT NULL, 
	estado_general NVARCHAR(30) NULL, 
	archivo_resultado NVARCHAR(500) NULL, 
	carpeta NVARCHAR(500) NULL, 
	notas NTEXT NULL, 
	PRIMARY KEY (id)
);
CREATE INDEX ix_iva_calculos_mes ON iva_calculos (mes);
CREATE INDEX ix_iva_calculos_anio ON iva_calculos (anio);
END;
GO
IF OBJECT_ID('dbo.iva_archivos_entrada') IS NULL
BEGIN
CREATE TABLE iva_archivos_entrada (
	id INTEGER NOT NULL IDENTITY, 
	calculo_id INTEGER NOT NULL, 
	tipo NVARCHAR(10) NOT NULL, 
	nombre_tipo NVARCHAR(120) NULL, 
	archivo NVARCHAR(300) NOT NULL, 
	hoja NVARCHAR(120) NULL, 
	renglones INTEGER NULL, 
	resumen NVARCHAR(300) NULL, 
	sha256 NVARCHAR(64) NULL, 
	PRIMARY KEY (id), 
	FOREIGN KEY(calculo_id) REFERENCES iva_calculos (id)
);
CREATE INDEX ix_iva_archivos_entrada_calculo_id ON iva_archivos_entrada (calculo_id);
END;
GO
IF OBJECT_ID('dbo.iva_verificaciones') IS NULL
BEGIN
CREATE TABLE iva_verificaciones (
	id INTEGER NOT NULL IDENTITY, 
	calculo_id INTEGER NOT NULL, 
	numero NVARCHAR(10) NOT NULL, 
	descripcion NTEXT NULL, 
	valor_a NVARCHAR(60) NULL, 
	valor_b NVARCHAR(60) NULL, 
	diferencia NVARCHAR(60) NULL, 
	estado NVARCHAR(30) NULL, 
	PRIMARY KEY (id), 
	FOREIGN KEY(calculo_id) REFERENCES iva_calculos (id)
);
CREATE INDEX ix_iva_verificaciones_calculo_id ON iva_verificaciones (calculo_id);
END;
GO
