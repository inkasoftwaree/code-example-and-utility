--------------------- TABLA DE TRF_CONCEPTOS ------------------------------------------
insert into TRF_CONCEPTO (ID_CONCEPTO, TX_NOMBRE)
VALUES(1,'Multas Impuestas a los ciudadanos por no recurrir injustificadamente a ejercer su función de Miembros de Mesa')

insert into TRF_CONCEPTO (ID_CONCEPTO, TX_NOMBRE)
VALUES(2,'Multas aplicadas a los cuidadanos omisos al acta de sufragio')

insert into TRF_CONCEPTO (ID_CONCEPTO, TX_NOMBRE)
VALUES(3,'Multas por verificación de lista de adherentes')

insert into TRF_CONCEPTO (ID_CONCEPTO, TX_NOMBRE)
VALUES(4,'Multas de lo recaudado por el RENIEC (derechos, multas y tasas)')

--------------------- TABLA DE TRF_CONCEPTOS ------------------------------------------

insert into TRF_RECAUDACION (ID_CONCEPTO, TX_FECHA_INICIO, NU_PORCENTAJE)
VALUES(1, sysdate, 50)

insert into TRF_RECAUDACION (ID_CONCEPTO, TX_FECHA_INICIO, NU_PORCENTAJE)
VALUES(2, sysdate, 15)

insert into TRF_RECAUDACION (ID_CONCEPTO, TX_FECHA_INICIO, NU_PORCENTAJE)
VALUES(3, sysdate, 50)

insert into TRF_RECAUDACION (ID_CONCEPTO, TX_FECHA_INICIO, NU_PORCENTAJE)
VALUES(4, sysdate, 5)

--------------------- TABLA DE TRF_TRIBUTOS ------------------------------------------

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00515', 2, 'Tributo 00515')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00647', 4, 'Tributo 00647')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00221', 4, 'Tributo 00221')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00671', 4, 'Tributo 00671')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00078', 4, 'Tributo 00078')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00779', 4, 'Tributo 00779')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00612', 4, 'Tributo 00612')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00752', 4, 'Tributo 00752')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00523', 4, 'Tributo 00523')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00906', 4, 'Tributo 00906')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00965', 4, 'Tributo 00965')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('01236', 4, 'Tributo 01236')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00485', 4, 'Tributo 00485')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('00493', 4, 'Tributo 00493')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('01155', 4, 'Tributo 01155')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('01201', 4, 'Tributo 01201')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('02119', 4, 'Tributo 02119')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('02143', 4, 'Tributo 02143')

insert into TRF_TRIBUTO (ID_TRIBUTO, ID_CONCEPTO, TX_NOMBRE)
VALUES('99999', 4, 'Tributo 99999')


--------------------- TABLA DE TRF_TIPO_ERROR ------------------------------------------

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(1, 'No se puede establecer conexión con el FTP')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(2, 'Ningun archivo encontrado')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(3, 'No se puede leer el archivo, al momento de bajarlo del sitio FTP')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(4, 'No se puede borrar el archivo, luego del proceso')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(5, 'Conexión pérdida')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(6, 'Archivo no encontrado')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(7, 'Tipo de Documento no encontrado')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(8, 'Tributo no encontrado')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(9, 'La fecha de movimiento no corresponde con la fecha de archivo')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(10, 'Importe no es un valor númerico')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(11, 'Fecha del movimiento no tiene formato de fecha')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(12, 'Hora del movimiento no tiene formato de Hora')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(13, 'El número de filas que figura en el archivo no corrresponde con el calculado')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(14, 'Suma de importe que figura en el archivo no corresponde con el calculado')

insert into TRF_TIPO_ERROR (ID_TIPO_ERROR, TX_DESCRIPCION)
VALUES(15, 'Error al sumar')


--------------------- TABLA DE TRF_TIPO_DOC ------------------------------------------

insert into TRF_TIPO_DOC (ID_TIP_DOC, TX_NOMBRE)
VALUES('0', 'SIN DOCUMENTO')

insert into TRF_TIPO_DOC (ID_TIP_DOC, TX_NOMBRE)
VALUES('1', 'D.N.I. / LIB.ELECTORAL')

insert into TRF_TIPO_DOC (ID_TIP_DOC, TX_NOMBRE)
VALUES('2', 'LIB. MILITAR')

insert into TRF_TIPO_DOC (ID_TIP_DOC, TX_NOMBRE)
VALUES('3', 'BREVETE')

insert into TRF_TIPO_DOC (ID_TIP_DOC, TX_NOMBRE)
VALUES('4', 'R.U.C')

insert into TRF_TIPO_DOC (ID_TIP_DOC, TX_NOMBRE)
VALUES('5', 'CARNET FF.PP')

insert into TRF_TIPO_DOC (ID_TIP_DOC, TX_NOMBRE)
VALUES('6', 'CARNET FF.AA')

insert into TRF_TIPO_DOC (ID_TIP_DOC, TX_NOMBRE)
VALUES('7', 'PASAPORTE')

insert into TRF_TIPO_DOC (ID_TIP_DOC, TX_NOMBRE)
VALUES('8', 'CARNET ESSALUD')

insert into TRF_TIPO_DOC (ID_TIP_DOC, TX_NOMBRE)
VALUES('9', 'OTROS')


