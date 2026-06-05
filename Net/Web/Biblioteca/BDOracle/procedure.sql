DROP PROCEDURE ADD_ADQUIS;

CREATE OR REPLACE PROCEDURE           ADD_ADQUIS (
   ID_ADQUISICION_           IN OUT TBL_ADQUIS.ID_ADQUISICION%TYPE,
   NU_ADQUISICION_                  TBL_ADQUIS.NU_ADQUISICION%TYPE,
   FE_ADQUISICION_                  TBL_ADQUIS.FE_ADQUISICION%TYPE,
   TX_OBSERVACION_                  TBL_ADQUIS.TX_OBSERVACION%TYPE,
   ID_MATERIAL_                     TBL_ADQUIS.ID_MATERIAL%TYPE,
   ID_TIPO_MATERIAL_                TBL_ADQUIS.ID_TIPO_MATERIAL%TYPE,
   ID_FORMA_INGRESO_                TBL_ADQUIS.ID_FORMA_INGRESO%TYPE,
   TX_USU_CRE_                      TBL_ADQUIS.TX_USU_CRE%TYPE,
   TX_VOLUMEN_                      TBL_ADQUIS.TX_VOLUMEN%TYPE,
   TX_ANO_                          TBL_ADQUIS.TX_ANO%TYPE,
   TX_PERIODO_                      TBL_ADQUIS.TX_PERIODO%TYPE,
   ID_UBICACION_                    TBL_ADQUIS.ID_UBICACION%TYPE,
   ID_SEGUIMIENTO_DETALLE_          TBL_ADQUIS.ID_SEGUIMIENTO_DETALLE%TYPE,
   ID_SEGUIMIENTO_                  TBL_ADQUIS.ID_SEGUIMIENTO%TYPE)
IS
BEGIN
   SELECT SEQ_ADQUISICION.NEXTVAL INTO ID_ADQUISICION_ FROM DUAL;

   INSERT INTO TBL_ADQUIS (ID_ADQUISICION,
                           ID_FORMA_INGRESO,
                           NU_ADQUISICION,
                           FE_ADQUISICION,
                           TX_OBSERVACION,
                           ID_MATERIAL,
                           ID_TIPO_MATERIAL,
                           TX_USU_CRE,
                           TX_VOLUMEN,
                           TX_ANO,
                           TX_PERIODO,
                           ID_UBICACION,
                           ID_SEGUIMIENTO_DETALLE,
                           ID_SEGUIMIENTO)
       VALUES (ID_ADQUISICION_,
               ID_FORMA_INGRESO_,
               NU_ADQUISICION_,
               FE_ADQUISICION_,
               TX_OBSERVACION_,
               ID_MATERIAL_,
               ID_TIPO_MATERIAL_,
               TX_USU_CRE_,
               TX_VOLUMEN_,
               TX_ANO_,
               TX_PERIODO_,
               ID_UBICACION_,
               ID_SEGUIMIENTO_DETALLE_,
               ID_SEGUIMIENTO_);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END ADD_ADQUIS;
/


DROP PROCEDURE ADD_ANALIT;

CREATE OR REPLACE PROCEDURE           add_analit (
   id_analit_    IN OUT tbl_analit.id_analit%TYPE,
   id_tip_ana_          tbl_analit.id_tip_ana%TYPE,
   tx_titulo_           tbl_analit.tx_titulo%TYPE,
   nu_pag_ini_          tbl_analit.nu_pag_ini%TYPE,
   nu_pag_fin_          tbl_analit.nu_pag_fin%TYPE,
   tx_resume_           tbl_analit.tx_resume%TYPE,
   id_materi_           tbl_analit.id_materi%TYPE,
   tx_usu_cre_          tbl_analit.tx_usu_cre%TYPE,
   id_adquis_           tbl_analit.id_adquis%TYPE)
IS
   v_id_adquis   NUMBER;
BEGIN
   v_id_adquis := id_adquis_;

   IF id_adquis_ = 0
   THEN
      v_id_adquis := NULL;
   END IF;

   INSERT INTO tbl_analit (id_analit,
                           id_tip_ana,
                           tx_titulo,
                           nu_pag_ini,
                           nu_pag_fin,
                           tx_resume,
                           tx_usu_cre,
                           id_materi,
                           id_adquis)
       VALUES (id_analit_,
               id_tip_ana_,
               tx_titulo_,
               nu_pag_ini_,
               nu_pag_fin_,
               tx_resume_,
               tx_usu_cre_,
               id_materi_,
               v_id_adquis);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END add_analit;
/


DROP PROCEDURE ADD_DICCIO;

CREATE OR REPLACE PROCEDURE           add_diccio
IS
BEGIN
   DELETE FROM trf_diccionario;

   DELETE FROM tmp_diccionario;

   add_diccio_nom_col;
   add_diccio_serie;
   add_diccio_signat;

   INSERT INTO trf_diccionario (id_diccionario, tx_diccionario)
      (SELECT DISTINCT
              tmp_diccionario.id_diccionario, tmp_diccionario.tx_diccionario
         FROM tmp_diccionario);
END add_diccio;
/


DROP PROCEDURE ADD_DICCIO_NOM_COL;

CREATE OR REPLACE PROCEDURE           add_diccio_nom_col 
IS
   CURSOR cur_
   IS
      SELECT tbl_materi.ser_tx_nom_col
        FROM tbl_materi
       WHERE NOT tbl_materi.ser_tx_nom_col IS NULL;

   row_   cur_%ROWTYPE;
BEGIN
   FOR row_ IN cur_
   LOOP
      INSERT INTO tmp_diccionario (id_diccionario, tx_diccionario)
          VALUES (3, LTRIM (RTRIM (row_.ser_tx_nom_col)));
   END LOOP;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END add_diccio_nom_col;
/


DROP PROCEDURE ADD_DICCIO_SERIE;

CREATE OR REPLACE PROCEDURE           add_diccio_serie 
IS
   CURSOR cur_
   IS
      SELECT tbl_materi.ser_tx_subser
        FROM tbl_materi
       WHERE LENGTH (RTRIM (LTRIM (tbl_materi.ser_tx_subser))) > 1;

   row_   cur_%ROWTYPE;
BEGIN
   FOR row_ IN cur_
   LOOP
      INSERT INTO tmp_diccionario (id_diccionario, tx_diccionario)
          VALUES (2, LTRIM (RTRIM (row_.ser_tx_subser)));
   END LOOP;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END add_diccio_serie;
/


DROP PROCEDURE ADD_DICCIO_SIGNAT;

CREATE OR REPLACE PROCEDURE           add_diccio_signat
IS
   CURSOR cur_
   IS
      SELECT id_materi,
             sig_tx_prefij,
             sig_tx_clasif,
             sig_tx_not_int,
             sig_tx_num_edi,
             sig_tx_ano,
             sig_fg_colecc
        FROM tbl_materi
       WHERE id_tip_mat = 1;

   row_   cur_%ROWTYPE;
   tx_    NVARCHAR2 (150);
BEGIN
   FOR row_ IN cur_
   LOOP
      tx_ := '';

      IF LENGTH (row_.sig_tx_prefij) > 0
      THEN
         tx_ := LTRIM (RTRIM (row_.sig_tx_prefij));
      END IF;

      IF LENGTH (row_.sig_tx_clasif) > 0
      THEN
         IF LENGTH (tx_) > 0
         THEN
            tx_ := tx_ || '/' || LTRIM (RTRIM (row_.sig_tx_clasif));
         ELSE
            tx_ := LTRIM (RTRIM (row_.sig_tx_clasif));
         END IF;
      END IF;

      IF LENGTH (row_.sig_tx_not_int) > 0
      THEN
         IF LENGTH (tx_) > 0
         THEN
            tx_ := tx_ || '/' || LTRIM (RTRIM (row_.sig_tx_not_int));
         ELSE
            tx_ := LTRIM (RTRIM (row_.sig_tx_not_int));
         END IF;
      END IF;

      IF LENGTH (row_.sig_tx_num_edi) > 0
      THEN
         IF LENGTH (tx_) > 0
         THEN
            tx_ := tx_ || '/' || LTRIM (RTRIM (row_.sig_tx_num_edi));
         ELSE
            tx_ := LTRIM (RTRIM (row_.sig_tx_num_edi));
         END IF;
      END IF;

      IF LENGTH (row_.sig_tx_ano) > 0
      THEN
         IF LENGTH (tx_) > 0
         THEN
            tx_ := tx_ || '/' || LTRIM (RTRIM (row_.sig_tx_ano));
         ELSE
            tx_ := LTRIM (RTRIM (row_.sig_tx_ano));
         END IF;
      END IF;

      IF LENGTH (tx_) > 0
      THEN
         INSERT INTO tmp_diccionario (id_diccionario, tx_diccionario)
             VALUES (1, tx_);
      END IF;
   END LOOP;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END add_diccio_signat;
/


DROP PROCEDURE ADQUIS_DEL_X_SEG_DETALLE;

CREATE OR REPLACE PROCEDURE           ADQUIS_DEL_X_SEG_DETALLE (
   ID_SEGUIMIENTO_            TBL_ADQUIS.ID_SEGUIMIENTO%TYPE,
   ID_SEGUIMIENTO_DETALLE_    TBL_ADQUIS.ID_SEGUIMIENTO_DETALLE%TYPE,
   TX_USU_MOD_                TBL_ADQUIS.TX_USU_MOD%TYPE)
IS
   NU_ERROR   NUMBER;
BEGIN
   DELETE FROM TBL_ADQUIS
         WHERE ID_SEGUIMIENTO_DETALLE = ID_SEGUIMIENTO_DETALLE_
               AND ID_SEGUIMIENTO_ = ID_SEGUIMIENTO_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      NU_ERROR := SQLCODE;

      IF NU_ERROR = -2292
      THEN
         raise_application_error (-20000,
                                  '|Esta adquisición esta siendo usada|',
                                  TRUE);
      ELSE
         RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
      END IF;
END ADQUIS_DEL_X_SEG_DETALLE;
/


DROP PROCEDURE ADQUIS_DEL_X_SEGUIMIENTO;

CREATE OR REPLACE PROCEDURE           ADQUIS_DEL_X_SEGUIMIENTO (
   ID_SEGUIMIENTO_    TBL_ADQUIS.ID_SEGUIMIENTO%TYPE,
   TX_USU_MOD_        TBL_ADQUIS.TX_USU_MOD%TYPE)
IS
   NU_ERROR   NUMBER;
BEGIN
   DELETE FROM TBL_ADQUIS
         WHERE ID_SEGUIMIENTO = ID_SEGUIMIENTO_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      NU_ERROR := SQLCODE;

      IF NU_ERROR = -2292
      THEN
         RAISE_APPLICATION_ERROR (-20000,
                                  '|Esta adquisición esta siendo usada|',
                                  TRUE);
      ELSE
         RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
      END IF;
END ADQUIS_DEL_X_SEGUIMIENTO;
/


DROP PROCEDURE ANALITICO_AUTOR_ADD;

CREATE OR REPLACE PROCEDURE           ANALITICO_AUTOR_ADD (
   ID_AUTOR_        TBL_ANALITICO_AUTOR.ID_AUTOR%TYPE,
   ID_ANALITICO_    TBL_ANALITICO_AUTOR.ID_ANALITICO%TYPE,
   TX_USU_CRE_      TBL_ANALITICO_AUTOR.TX_USU_CRE%TYPE)
IS
   QT__   NUMBER := 0;
BEGIN
   SELECT NVL (COUNT ('X'), 0)
     INTO QT__
     FROM TBL_ANALITICO_AUTOR
    WHERE ID_ANALITICO = ID_ANALITICO_ AND ID_AUTOR = ID_AUTOR_;

   IF QT__ = 0
   THEN
      INSERT INTO TBL_ANALITICO_AUTOR (TX_USU_CRE, ID_AUTOR, ID_ANALITICO)
          VALUES (TX_USU_CRE_, ID_AUTOR_, ID_ANALITICO_);
   ELSE
      UPDATE TBL_ANALITICO_AUTOR
         SET FG_SIT_REG = 'A', TX_USU_CRE = TX_USU_CRE_
       WHERE ID_ANALITICO = ID_ANALITICO_ AND ID_AUTOR = ID_AUTOR_;
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END ANALITICO_AUTOR_ADD;
/


DROP PROCEDURE ANALITICO_AUTOR_DEL;

CREATE OR REPLACE PROCEDURE           analitico_autor_del (
   ID_ANALITICO_   IN OUT TBL_ANALITICO_AUTOR.ID_ANALITICO%TYPE,
   tx_usu_MOD_            tbl_analitico_autor.tx_usu_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_ANALITICO_AUTOR
      SET fg_sit_reg = 'I', tx_usu_CRE = tx_usu_MOD_, fe_MOD = SYSDATE
    WHERE ID_ANALITICO = ID_ANALITICO_;
END analitico_autor_del;
/


DROP PROCEDURE ANALITICO_DEL_X_ADQUISICION;

CREATE OR REPLACE PROCEDURE           analitico_del_x_adquisicion (
   id_adquisicion_   tbl_analit.id_adquis%TYPE,
   tx_usu_mod_       tbl_analit.tx_usu_mod%TYPE
)
IS
BEGIN
   UPDATE tbl_analit
      SET fg_sit_reg = 'I',
          tx_usu_mod = tx_usu_mod_,
          fe_mod = SYSDATE
    WHERE id_adquis = id_adquisicion_;
END analitico_del_x_adquisicion;
/


DROP PROCEDURE ANALITICO_DESCRIPTOR_ADD;

CREATE OR REPLACE PROCEDURE           ANALITICO_DESCRIPTOR_add (
   ID_DESCRIPTOR_   IN OUT TBL_ANALITICO_DESCRIPTOR.ID_DESCRIPTOR%TYPE,
   ID_ANALITICO_           TBL_ANALITICO_DESCRIPTOR.ID_ANALITICO%TYPE,
   TX_USU_CRE_             TBL_ANALITICO_DESCRIPTOR.TX_USU_CRE%TYPE)
IS
   QT__   NUMBER := 0;
BEGIN
   SELECT NVL (COUNT ('x'), 0)
     INTO QT__
     FROM TBL_ANALITICO_DESCRIPTOR
    WHERE ID_DESCRIPTOR = ID_DESCRIPTOR_ AND ID_ANALITICO = ID_ANALITICO_;

   IF QT__ = 0
   THEN
      INSERT INTO TBL_ANALITICO_DESCRIPTOR (ID_DESCRIPTOR,
                                            ID_ANALITICO,
                                            TX_USU_CRE)
          VALUES (ID_DESCRIPTOR_, ID_ANALITICO_, TX_USU_CRE_);
   ELSE
      UPDATE TBL_ANALITICO_DESCRIPTOR
         SET FG_SIT_REG = 'A', TX_USU_MOD = TX_USU_CRE_, FE_MOD = SYSDATE
       WHERE ID_DESCRIPTOR = ID_DESCRIPTOR_ AND ID_ANALITICO = ID_ANALITICO_;
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END ANALITICO_DESCRIPTOR_add;
/


DROP PROCEDURE ANALITICO_DESCRIPTOR_DEL;

CREATE OR REPLACE PROCEDURE           ANALITICO_DESCRIPTOR_del (
   ID_ANALITICO_    TBL_ANALITICO_DESCRIPTOR.ID_ANALITICO%TYPE,
   TX_USU_ELI_      TBL_ANALITICO_DESCRIPTOR.TX_USU_ELI%TYPE)
IS
BEGIN
   UPDATE TBL_ANALITICO_DESCRIPTOR
      SET FG_SIT_REG = 'I', TX_USU_ELI = TX_USU_ELI_, fe_eli = SYSDATE
    WHERE ID_ANALITICO = ID_ANALITICO_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END ANALITICO_DESCRIPTOR_del;
/


DROP PROCEDURE ANALITICO_DESCRIPTOR_EDIT_EST;

CREATE OR REPLACE PROCEDURE           ANALITICO_DESCRIPTOR_edit_est (
   ID_DESCRIPTOR_   IN OUT TBL_ANALITICO_DESCRIPTOR.ID_DESCRIPTOR%TYPE,
   ID_ANALITICO_           TBL_ANALITICO_DESCRIPTOR.ID_ANALITICO%TYPE,
   ID_EST_REG_             TBL_ANALITICO_DESCRIPTOR.ID_EST_REG%TYPE,
   TX_USU_MOD_             TBL_ANALITICO_DESCRIPTOR.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_ANALITICO_DESCRIPTOR
      SET ID_EST_REG = ID_EST_REG_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_DESCRIPTOR = ID_DESCRIPTOR_ AND ID_ANALITICO = ID_ANALITICO_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END ANALITICO_DESCRIPTOR_edit_est;
/


DROP PROCEDURE AUTOR_ADD;

CREATE OR REPLACE PROCEDURE           autor_add (
   id_autor_        IN OUT tbl_autor.id_autor%TYPE,
   tx_autor_               tbl_autor.tx_autor%TYPE,
   id_tipo_autor_          tbl_autor.id_tipo_autor%TYPE,
   tx_url_                 tbl_autor.tx_url%TYPE,
   tx_comentario_          tbl_autor.tx_comentario%TYPE,
   fe_nacimiento_          tbl_autor.fe_nacimiento%TYPE,
   tx_usu_cre_             tbl_autor.tx_usu_cre%TYPE)
IS
   qt__   NUMBER := 0;
BEGIN
   SELECT COUNT ('x')
     INTO qt__
     FROM tbl_autor
    WHERE fg_sit_reg = 'A' AND tx_autor = tx_autor_;

   IF qt__ = 0
   THEN
      SELECT tbl_autor_seq.NEXTVAL INTO id_autor_ FROM DUAL;

      INSERT INTO tbl_autor (id_autor,
                             tx_autor,
                             id_tipo_autor,
                             tx_url,
                             tx_comentario,
                             fe_nacimiento,
                             tx_usu_cre)
          VALUES (id_autor_,
                  tx_autor_,
                  id_tipo_autor_,
                  tx_url_,
                  tx_comentario_,
                  fe_nacimiento_,
                  tx_usu_cre_);
   ELSE
      SELECT id_autor
        INTO id_autor_
        FROM tbl_autor
       WHERE fg_sit_reg = 'A' AND tx_autor = tx_autor_;
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END autor_add;
/


DROP PROCEDURE AUTOR_DEL;

CREATE OR REPLACE PROCEDURE           autor_del (
   id_autor_     IN OUT tbl_autor.id_autor%TYPE,
   tx_usu_eli_          tbl_autor.tx_usu_eli%TYPE)
IS
   qt_analitico__   NUMBER := 0;
   qt_material__    NUMBER := 0;
   qt_editor__      NUMBER := 0;
   err_referenciado EXCEPTION;
BEGIN
   SELECT NVL (COUNT ('x'), 0)
     INTO qt_material__
     FROM tbl_material_autor
    WHERE fg_sit_Reg = 'A' AND id_autor = id_autor_;

   SELECT NVL (COUNT ('x'), 0)
     INTO qt_analitico__
     FROM tbl_analitico_autor
    WHERE fg_sit_Reg = 'A' AND id_autor = id_autor_;

   SELECT NVL (COUNT ('x'), 0)
     INTO qt_editor__
     FROM tbl_materi
    WHERE fg_sit_Reg = 'A' AND PUB_PERIODICA_ID_EDITOR = id_autor_;

   IF (qt_material__ + qt_analitico__ + qt_editor__) > 0
   THEN
      RAISE err_referenciado;
   ELSE
      UPDATE tbl_autor
         SET fg_sit_reg = 'I', tx_usu_eli = tx_usu_eli_, fe_eli = SYSDATE
       WHERE id_autor = id_autor_;
   END IF;

   RETURN;
EXCEPTION
   WHEN err_referenciado
   THEN
      raise_application_error (-20000,
                               '|El autor esta enlazado a un libro ..|',
                               TRUE);
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM);
END autor_del;
/


DROP PROCEDURE AUTOR_EDIT;

CREATE OR REPLACE PROCEDURE           autor_edit (
   id_autor_        IN OUT tbl_autor.id_autor%TYPE,
   tx_autor_               tbl_autor.tx_autor%TYPE,
   id_tipo_autor_          tbl_autor.id_tipo_autor%TYPE,
   tx_url_                 tbl_autor.tx_url%TYPE,
   tx_comentario_          tbl_autor.tx_comentario%TYPE,
   fe_nacimiento_          tbl_autor.fe_nacimiento%TYPE,
   tx_usu_mod_             tbl_autor.tx_usu_mod%TYPE)
IS
BEGIN
   UPDATE tbl_autor
      SET tx_autor = tx_autor_,
          id_tipo_autor = id_tipo_autor_,
          tx_url = tx_url_,
          tx_comentario = tx_comentario_,
          fe_nacimiento = fe_nacimiento_,
          tx_usu_mod = tx_usu_mod_,
          fe_mod = SYSDATE
    WHERE id_autor = id_autor_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END autor_edit;
/


DROP PROCEDURE AUTOR_EDIT_EST;

CREATE OR REPLACE PROCEDURE           AUTOR_EDIT_EST (
   ID_AUTOR_      TBL_AUTOR.ID_AUTOR%TYPE,
   ID_EST_REG_    TBL_AUTOR.ID_EST_REG%TYPE,
   TX_USU_MOD_    TBL_AUTOR.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_AUTOR
      SET ID_EST_REG = ID_EST_REG_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_AUTOR = ID_AUTOR_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END AUTOR_EDIT_EST;
/


DROP PROCEDURE CARATULA_ADD;

CREATE OR REPLACE PROCEDURE           CARATULA_ADD (
   ID_MATERIAL_         IN OUT TBL_CARATULA.ID_MATERIAL%TYPE,
   ID_TIPO_MATERIAL_           TBL_CARATULA.ID_TIPO_MATERIAL%TYPE,
   BL_CARATULA_                TBL_CARATULA.BL_CARATULA%TYPE,
   TX_FORMATO_                 TBL_CARATULA.TX_FORMATO%TYPE,
   TX_NOMBRE_ARCHIVO_          TBL_CARATULA.TX_NOMBRE_ARCHIVO%TYPE,
   TX_USU_CRE_                 TBL_CARATULA.TX_USU_CRE%TYPE)
IS
   QT_CARATULA__   NUMBER := 0;
BEGIN
   SELECT COUNT (ID_MATERIAL)
     INTO QT_CARATULA__
     FROM TBL_CARATULA
    WHERE ID_MATERIAL = ID_MATERIAL_ AND ID_TIPO_MATERIAL = ID_TIPO_MATERIAL_;

   IF QT_CARATULA__ = 0
   THEN
      INSERT INTO TBL_CARATULA (ID_MATERIAL,
                                ID_TIPO_MATERIAL,
                                BL_CARATULA,
                                TX_NOMBRE_ARCHIVO,
                                TX_FORMATO,
                                TX_USU_CRE)
          VALUES (ID_MATERIAL_,
                  ID_TIPO_MATERIAL_,
                  BL_CARATULA_,
                  TX_NOMBRE_ARCHIVO_,
                  TX_FORMATO_,
                  TX_USU_CRE_);
   END IF;

   IF QT_CARATULA__ > 0
   THEN
      UPDATE TBL_CARATULA
         SET BL_CARATULA = BL_CARATULA_,
             TX_NOMBRE_ARCHIVO = TX_NOMBRE_ARCHIVO_,
             TX_FORMATO = TX_FORMATO_,
             TX_USU_CRE = TX_USU_CRE_,
             FG_SIT_REG = 'A'
       WHERE ID_MATERIAL = ID_MATERIAL_
             AND ID_TIPO_MATERIAL = ID_TIPO_MATERIAL_;
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END CARATULA_ADD;
/


DROP PROCEDURE CARATULA_DEL;

CREATE OR REPLACE PROCEDURE           caratula_del (
   id_material_   IN OUT tbl_caratula.id_material%TYPE,
   tx_usu_mod_           tbl_caratula.tx_usu_mod%TYPE)
IS
BEGIN
   UPDATE tbl_caratula
      SET fg_sit_reg = 'I', tx_usu_mod = tx_usu_mod_
    WHERE id_material = id_material_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END caratula_del;
/


DROP PROCEDURE CARATULA_EDIT_EST;

CREATE OR REPLACE PROCEDURE           caratula_edit_est (
   id_material_        IN OUT   tbl_caratula.id_material%TYPE,
   id_tipo_material_     tbl_caratula.id_tipo_material%TYPE,
   id_est_reg_                  tbl_caratula.id_est_reg%TYPE,
   tx_usu_mod_                  tbl_caratula.tx_usu_mod%TYPE
)
IS
BEGIN
   UPDATE tbl_caratula
      SET id_est_reg = id_est_reg_,
          tx_usu_mod = tx_usu_mod_,
          fe_mod = SYSDATE
    WHERE id_material = id_material_ AND id_tipo_material = id_tipo_material_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END caratula_edit_est;
/


DROP PROCEDURE CLIENTE_ADD;

CREATE OR REPLACE PROCEDURE           CLIENTE_add (
   ID_CLIENTE_             IN OUT TBL_CLIENTE.ID_CLIENTE%TYPE,
   ID_TIPO_CLIENTE_               TBL_CLIENTE.ID_TIPO_CLIENTE%TYPE,
   TX_NOMBRE_                     TBL_CLIENTE.TX_NOMBRE%TYPE,
   TX_APELLIDO_P_                 TBL_CLIENTE.TX_APELLIDO_P%TYPE,
   TX_APELLIDO_M_                 TBL_CLIENTE.TX_APELLIDO_M%TYPE,
   FE_NACIMIENTO_                 TBL_CLIENTE.FE_NACIMIENTO%TYPE,
   TX_EMAIL_                      TBL_CLIENTE.TX_EMAIL%TYPE,
   TX_TELEFONO_PERSONAL_          TBL_CLIENTE.TX_TELEFONO_PERSONAL%TYPE,
   TX_MOVIL_PERSONAL_             TBL_CLIENTE.TX_MOVIL_PERSONAL%TYPE,
   TX_DIRECCION_                  TBL_CLIENTE.TX_DIRECCION%TYPE,
   ID_IDENTIDAD_                  TBL_CLIENTE.ID_IDENTIDAD%TYPE,
   TX_USUARIO_                    TBL_CLIENTE.TX_USUARIO%TYPE,
   TX_USU_CRE_                    TBL_CLIENTE.TX_USU_CRE%TYPE,
   ID_AREA_                       TBL_CLIENTE.ID_AREA%TYPE)
IS
BEGIN
   SELECT SEQ_CLIENTE.NEXTVAL INTO ID_CLIENTE_ FROM DUAL;

   INSERT INTO TBL_CLIENTE (ID_CLIENTE,
                            ID_TIPO_CLIENTE,
                            TX_NOMBRE,
                            TX_APELLIDO_P,
                            TX_APELLIDO_M,
                            FE_NACIMIENTO,
                            TX_EMAIL,
                            TX_TELEFONO_PERSONAL,
                            TX_MOVIL_PERSONAL,
                            TX_DIRECCION,
                            ID_IDENTIDAD,
                            TX_USUARIO,
                            TX_USU_CRE,
                            ID_AREA)
       VALUES (ID_CLIENTE_,
               ID_TIPO_CLIENTE_,
               TX_NOMBRE_,
               TX_APELLIDO_P_,
               TX_APELLIDO_M_,
               FE_NACIMIENTO_,
               TX_EMAIL_,
               TX_TELEFONO_PERSONAL_,
               TX_MOVIL_PERSONAL_,
               TX_DIRECCION_,
               ID_IDENTIDAD_,
               TX_USUARIO_,
               TX_USU_CRE_,
               ID_AREA_);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END CLIENTE_add;
/


DROP PROCEDURE CLIENTE_DEL;

CREATE OR REPLACE PROCEDURE           CLIENTE_del (
   ID_CLIENTE_   IN OUT TBL_CLIENTE.ID_CLIENTE%TYPE,
   TX_USU_ELI_          TBL_CLIENTE.TX_USU_ELI%TYPE)
IS
BEGIN
   UPDATE TBL_CLIENTE
      SET FG_SIT_REG = 'I', TX_USU_ELI = TX_USU_ELI_, fe_eli = SYSDATE
    WHERE ID_CLIENTE = ID_CLIENTE_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END CLIENTE_del;
/


DROP PROCEDURE CLIENTE_EDIT;

CREATE OR REPLACE PROCEDURE           CLIENTE_edit (
   ID_CLIENTE_             IN OUT TBL_CLIENTE.ID_CLIENTE%TYPE,
   ID_TIPO_CLIENTE_               TBL_CLIENTE.ID_TIPO_CLIENTE%TYPE,
   TX_NOMBRE_                     TBL_CLIENTE.TX_NOMBRE%TYPE,
   TX_APELLIDO_P_                 TBL_CLIENTE.TX_APELLIDO_P%TYPE,
   TX_APELLIDO_M_                 TBL_CLIENTE.TX_APELLIDO_M%TYPE,
   FE_NACIMIENTO_                 TBL_CLIENTE.FE_NACIMIENTO%TYPE,
   TX_EMAIL_                      TBL_CLIENTE.TX_EMAIL%TYPE,
   TX_TELEFONO_PERSONAL_          TBL_CLIENTE.TX_TELEFONO_PERSONAL%TYPE,
   TX_MOVIL_PERSONAL_             TBL_CLIENTE.TX_MOVIL_PERSONAL%TYPE,
   TX_DIRECCION_                  TBL_CLIENTE.TX_DIRECCION%TYPE,
   ID_IDENTIDAD_                  TBL_CLIENTE.ID_IDENTIDAD%TYPE,
   TX_USUARIO_                    TBL_CLIENTE.TX_USUARIO%TYPE,
   TX_USU_MOD_                    TBL_CLIENTE.TX_USU_MOD%TYPE,
   ID_AREA_                    TBL_CLIENTE.ID_AREA%TYPE)
IS
BEGIN
   UPDATE TBL_CLIENTE
      SET ID_TIPO_CLIENTE = ID_TIPO_CLIENTE_,
          TX_NOMBRE = TX_NOMBRE_,
          TX_APELLIDO_P = TX_APELLIDO_P_,
          TX_APELLIDO_M = TX_APELLIDO_M_,
          FE_NACIMIENTO = FE_NACIMIENTO_,
          TX_EMAIL = TX_EMAIL_,
          TX_TELEFONO_PERSONAL = TX_TELEFONO_PERSONAL_,
          TX_MOVIL_PERSONAL = TX_MOVIL_PERSONAL_,
          TX_DIRECCION = TX_DIRECCION_,
          ID_IDENTIDAD = ID_IDENTIDAD_,
          TX_USUARIO = TX_USUARIO_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE,
          ID_AREA=ID_AREA_
    WHERE ID_CLIENTE = ID_CLIENTE_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END CLIENTE_edit;
/


DROP PROCEDURE CLIENTE_EDIT_EST;

CREATE OR REPLACE PROCEDURE           CLIENTE_EDIT_EST (
   ID_CLIENTE_     TBL_CLIENTE.ID_CLIENTE%TYPE,
   ID_EST_REG_          TBL_CLIENTE.ID_EST_REG%TYPE,
   TX_USU_MOD_          TBL_CLIENTE.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_CLIENTE
      SET ID_EST_REG = ID_EST_REG_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_CLIENTE = ID_CLIENTE_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END CLIENTE_EDIT_EST;
/


DROP PROCEDURE DEL_ADQUIS;

CREATE OR REPLACE PROCEDURE           DEL_ADQUIS (
   ID_ADQUISICION_    TBL_ADQUIS.ID_ADQUISICION%TYPE,
   TX_USU_MOD_        TBL_ADQUIS.TX_USU_MOD%TYPE)
IS
   NU_ERROR   NUMBER;
BEGIN
   DELETE FROM TBL_ADQUIS
         WHERE ID_ADQUISICION = ID_ADQUISICION_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      NU_ERROR := SQLCODE;

      IF NU_ERROR = -2292
      THEN
         raise_application_error (-20000,
                                  '|Esta adquisición esta siendo usada|',
                                  TRUE);
      ELSE
         RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
      END IF;
END DEL_ADQUIS;
/


DROP PROCEDURE DEL_ANALIT;

CREATE OR REPLACE PROCEDURE           DEL_ANALIT (
   ID_ANALIT_     TBL_ANALIT.ID_ANALIT%TYPE,
   TX_USU_MOD_    TBL_ANALIT.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_ANALIT
      SET FG_SIT_REG = 'I', TX_USU_MOD = TX_USU_MOD_, FE_MOD = SYSDATE
    WHERE ID_ANALIT = ID_ANALIT_;
END DEL_ANALIT;
/


DROP PROCEDURE DESCRIPTOR_ADD;

CREATE OR REPLACE PROCEDURE           DESCRIPTOR_add (
   ID_DESCRIPTOR_   IN OUT TRF_DESCRIPTOR.ID_DESCRIPTOR%TYPE,
   TX_DESCRIPTOR_          TRF_DESCRIPTOR.TX_DESCRIPTOR%TYPE,
   TX_USU_CRE_             TRF_DESCRIPTOR.TX_USU_CRE%TYPE)
IS
   qt__   NUMBER := 0;
BEGIN
   SELECT COUNT ('x')
     INTO qt__
     FROM trf_descriptor
    WHERE fg_sit_reg = 'A' AND TX_DESCRIPTOR = TX_DESCRIPTOR_;

   IF qt__ = 0
   THEN
      SELECT SEQ_DESCRIPTOR.NEXTVAL INTO ID_DESCRIPTOR_ FROM DUAL;

      INSERT INTO TRF_DESCRIPTOR (ID_DESCRIPTOR, TX_DESCRIPTOR, TX_USU_CRE)
          VALUES (ID_DESCRIPTOR_, TX_DESCRIPTOR_, TX_USU_CRE_);
   ELSE
      SELECT ID_DESCRIPTOR
        INTO ID_DESCRIPTOR_
        FROM trf_descriptor
       WHERE fg_sit_reg = 'A' AND TX_DESCRIPTOR = TX_DESCRIPTOR_;
   END IF;


   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END DESCRIPTOR_add;
/


DROP PROCEDURE DESCRIPTOR_ANTIGUO_ADD;

CREATE OR REPLACE PROCEDURE           DESCRIPTOR_ANTIGUO_add (
   ID_DESCRIPTOR_ANTIGUO_   IN OUT TRF_DESCRIPTOR_ANTIGUO.ID_DESCRIPTOR_ANTIGUO%TYPE,
   TX_DESCRIPTOR_ANTIGUO_          TRF_DESCRIPTOR_ANTIGUO.TX_DESCRIPTOR_ANTIGUO%TYPE,
   ID_DESCRIPTOR_                  TRF_DESCRIPTOR_ANTIGUO.ID_DESCRIPTOR%TYPE,
   TX_USU_CRE_                     TRF_DESCRIPTOR_ANTIGUO.TX_USU_CRE%TYPE)
IS
BEGIN
   SELECT SEQ_DESCRIPTOR_ANTIGUO.NEXTVAL
     INTO ID_DESCRIPTOR_ANTIGUO_
     FROM DUAL;

   INSERT INTO TRF_DESCRIPTOR_ANTIGUO (ID_DESCRIPTOR_ANTIGUO,
                                       TX_DESCRIPTOR_ANTIGUO,
                                       ID_DESCRIPTOR,
                                       TX_USU_CRE)
       VALUES (ID_DESCRIPTOR_ANTIGUO_,
               TX_DESCRIPTOR_ANTIGUO_,
               ID_DESCRIPTOR_,
               TX_USU_CRE_);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END DESCRIPTOR_ANTIGUO_add;
/


DROP PROCEDURE DESCRIPTOR_ANTIGUO_DEL;

CREATE OR REPLACE PROCEDURE           DESCRIPTOR_ANTIGUO_del (
   ID_DESCRIPTOR_ANTIGUO_   IN OUT TRF_DESCRIPTOR_ANTIGUO.ID_DESCRIPTOR_ANTIGUO%TYPE,
   TX_USU_ELI_                     TRF_DESCRIPTOR_ANTIGUO.TX_USU_ELI%TYPE)
IS
BEGIN
   UPDATE TRF_DESCRIPTOR_ANTIGUO
      SET FG_SIT_REG = 'I', TX_USU_ELI = TX_USU_ELI_, fe_eli = SYSDATE
    WHERE ID_DESCRIPTOR_ANTIGUO = ID_DESCRIPTOR_ANTIGUO_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END DESCRIPTOR_ANTIGUO_del;
/


DROP PROCEDURE DESCRIPTOR_ANTIGUO_EDIT;

CREATE OR REPLACE PROCEDURE           DESCRIPTOR_ANTIGUO_edit (
   ID_DESCRIPTOR_ANTIGUO_   IN OUT TRF_DESCRIPTOR_ANTIGUO.ID_DESCRIPTOR_ANTIGUO%TYPE,
   TX_DESCRIPTOR_ANTIGUO_          TRF_DESCRIPTOR_ANTIGUO.TX_DESCRIPTOR_ANTIGUO%TYPE,
   ID_DESCRIPTOR_                  TRF_DESCRIPTOR_ANTIGUO.ID_DESCRIPTOR%TYPE,
   TX_USU_MOD_                     TRF_DESCRIPTOR_ANTIGUO.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TRF_DESCRIPTOR_ANTIGUO
      SET TX_DESCRIPTOR_ANTIGUO = TX_DESCRIPTOR_ANTIGUO_,
       --   ID_DESCRIPTOR = ID_DESCRIPTOR_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_DESCRIPTOR_ANTIGUO = ID_DESCRIPTOR_ANTIGUO_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END DESCRIPTOR_ANTIGUO_edit;
/


DROP PROCEDURE DESCRIPTOR_ANTIGUO_EDIT_EST;

CREATE OR REPLACE PROCEDURE           DESCRIPTOR_ANTIGUO_edit_est (
   ID_DESCRIPTOR_ANTIGUO_   IN OUT TRF_DESCRIPTOR_ANTIGUO.ID_DESCRIPTOR_ANTIGUO%TYPE,
   ID_EST_REG_                     TRF_DESCRIPTOR_ANTIGUO.ID_EST_REG%TYPE,
   TX_USU_MOD_                     TRF_DESCRIPTOR_ANTIGUO.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TRF_DESCRIPTOR_ANTIGUO
      SET ID_EST_REG = ID_EST_REG_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_DESCRIPTOR_ANTIGUO = ID_DESCRIPTOR_ANTIGUO_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END DESCRIPTOR_ANTIGUO_edit_est;
/


DROP PROCEDURE DESCRIPTOR_DEL;

CREATE OR REPLACE PROCEDURE           DESCRIPTOR_del (
   ID_DESCRIPTOR_   IN OUT TRF_DESCRIPTOR.ID_DESCRIPTOR%TYPE,
   TX_USU_ELI_             TRF_DESCRIPTOR.TX_USU_ELI%TYPE)
IS
   qt_analitico__   NUMBER := 0;
   qt_material__    NUMBER := 0;
   err_referenciado EXCEPTION;
BEGIN
   SELECT NVL(COUNT ('x'), 0)
     INTO qt_material__
     FROM tbl_material_descriptor
    WHERE fg_sit_Reg = 'A' AND ID_DESCRIPTOR = ID_DESCRIPTOR_;

   SELECT NVL (COUNT ('x'), 0)
     INTO qt_analitico__
     FROM tbl_analitico_descriptor
    WHERE fg_sit_Reg = 'A' AND ID_DESCRIPTOR = ID_DESCRIPTOR_;

   IF (qt_material__ + qt_analitico__) > 0
   THEN
      RAISE err_referenciado;
   ELSE
      UPDATE TRF_DESCRIPTOR
         SET FG_SIT_REG = 'I', TX_USU_ELI = TX_USU_ELI_, fe_eli = SYSDATE
       WHERE ID_DESCRIPTOR = ID_DESCRIPTOR_;
   END IF;

   RETURN;
EXCEPTION
   WHEN err_referenciado
   THEN
      raise_application_error (-20000,
                               '|El Descriptor esta enlazado a un libro ..|',
                               TRUE);
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END DESCRIPTOR_del;
/


DROP PROCEDURE DESCRIPTOR_EDIT;

CREATE OR REPLACE PROCEDURE           DESCRIPTOR_edit (
   ID_DESCRIPTOR_   IN OUT TRF_DESCRIPTOR.ID_DESCRIPTOR%TYPE,
   TX_DESCRIPTOR_          TRF_DESCRIPTOR.TX_DESCRIPTOR%TYPE,
   TX_USU_MOD_             TRF_DESCRIPTOR.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TRF_DESCRIPTOR
      SET TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE,
          TX_DESCRIPTOR = TX_DESCRIPTOR_
    WHERE ID_DESCRIPTOR = ID_DESCRIPTOR_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END DESCRIPTOR_edit;
/


DROP PROCEDURE DESCRIPTOR_EDIT_EST;

CREATE OR REPLACE PROCEDURE           DESCRIPTOR_edit_est (
   ID_DESCRIPTOR_   IN OUT TRF_DESCRIPTOR.ID_DESCRIPTOR%TYPE,
   ID_EST_REG_             TRF_DESCRIPTOR.ID_EST_REG%TYPE,
   TX_USU_MOD_             TRF_DESCRIPTOR.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TRF_DESCRIPTOR
      SET ID_EST_REG = ID_EST_REG_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_DESCRIPTOR = ID_DESCRIPTOR_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END DESCRIPTOR_edit_est;
/


DROP PROCEDURE DISTRIBUIDOR_ADD;

CREATE OR REPLACE PROCEDURE           distribuidor_add (
   id_distribuidor_   IN OUT   trf_distribuidor.id_distribuidor%TYPE,
   tx_distribuidor_            trf_distribuidor.tx_distribuidor%TYPE,
   tx_direccion_               trf_distribuidor.tx_direccion%TYPE,
   tx_url_                     trf_distribuidor.tx_url%TYPE,
   id_pais_                    trf_distribuidor.id_pais%TYPE,
   tx_ciudad_                  trf_distribuidor.tx_ciudad%TYPE,
   tx_comentario_              trf_distribuidor.tx_comentario%TYPE,
   tx_usu_cre_                 trf_distribuidor.tx_usu_cre%TYPE
)
IS
BEGIN
   SELECT trf_distribuidor_seq.NEXTVAL
     INTO id_distribuidor_
     FROM DUAL;

   INSERT INTO trf_distribuidor
               (id_distribuidor, tx_distribuidor, tx_direccion, tx_url,
                id_pais, tx_ciudad, tx_comentario, tx_usu_cre
               )
        VALUES (id_distribuidor_, tx_distribuidor_, tx_direccion_, tx_url_,
                id_pais_, tx_ciudad_, tx_comentario_, tx_usu_cre_
               );

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END distribuidor_add;
/


DROP PROCEDURE DISTRIBUIDOR_DEL;

CREATE OR REPLACE PROCEDURE           distribuidor_del (
   id_distribuidor_   IN OUT   trf_distribuidor.id_distribuidor%TYPE,  
   tx_usu_mod_                 trf_distribuidor.tx_usu_mod%TYPE
)
IS
BEGIN
   UPDATE trf_distribuidor
      SET fg_sit_reg = 'I',
          tx_usu_mod = tx_usu_mod_
    WHERE id_distribuidor = id_distribuidor_
     ;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END distribuidor_del;
/


DROP PROCEDURE DISTRIBUIDOR_EDIT;

CREATE OR REPLACE PROCEDURE           distribuidor_edit (
   id_distribuidor_   IN OUT   trf_distribuidor.id_distribuidor%TYPE,
   tx_distribuidor_            trf_distribuidor.tx_distribuidor%TYPE,
   tx_direccion_               trf_distribuidor.tx_direccion%TYPE,
   tx_url_                     trf_distribuidor.tx_url%TYPE,
   id_pais_                    trf_distribuidor.id_pais%TYPE,
   tx_ciudad_                  trf_distribuidor.tx_ciudad%TYPE,
   tx_comentario_              trf_distribuidor.tx_comentario%TYPE,
   tx_usu_mod_                 trf_distribuidor.tx_usu_mod%TYPE
)
IS
BEGIN
   UPDATE trf_distribuidor
      SET tx_distribuidor = tx_distribuidor_,
          tx_direccion = tx_direccion_,
          tx_url = tx_url_,
          tx_ciudad = tx_ciudad_,
          id_pais = id_pais_,
          tx_comentario = tx_comentario_,
          tx_usu_mod = tx_usu_mod_,
          fe_mod = SYSDATE
    WHERE id_distribuidor = id_distribuidor_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END distribuidor_edit;
/


DROP PROCEDURE DISTRIBUIDOR_EDIT_EST;

CREATE OR REPLACE PROCEDURE           DISTRIBUIDOR_EDIT_EST (
   ID_DISTRIBUIDOR_    TRF_DISTRIBUIDOR.ID_DISTRIBUIDOR%TYPE,
   ID_EST_REG_             TRF_DISTRIBUIDOR.ID_EST_REG%TYPE,
   TX_USU_MOD_             TRF_DISTRIBUIDOR.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TRF_DISTRIBUIDOR
      SET ID_EST_REG = ID_EST_REG_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_DISTRIBUIDOR = ID_DISTRIBUIDOR_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END DISTRIBUIDOR_EDIT_EST;
/


DROP PROCEDURE EDIT_ADQUIS;

CREATE OR REPLACE PROCEDURE           EDIT_ADQUIS (
   ID_ADQUISICION_     IN OUT TBL_ADQUIS.ID_ADQUISICION%TYPE,
   NU_ADQUISICION_            TBL_ADQUIS.NU_ADQUISICION%TYPE,
   FE_ADQUISICION_            TBL_ADQUIS.FE_ADQUISICION%TYPE,
   TX_OBSERVACION_            TBL_ADQUIS.TX_OBSERVACION%TYPE,
   ID_FORMA_INGRESO_          TBL_ADQUIS.ID_FORMA_INGRESO%TYPE,
   TX_USU_MOD_                TBL_ADQUIS.TX_USU_MOD%TYPE,
   TX_VOLUMEN_                TBL_ADQUIS.TX_VOLUMEN%TYPE,
   TX_ANO_                    TBL_ADQUIS.TX_ANO%TYPE,
   TX_PERIODO_                TBL_ADQUIS.TX_PERIODO%TYPE,
   ID_UBICACION_              TBL_ADQUIS.ID_UBICACION%TYPE)
IS
BEGIN
   UPDATE TBL_ADQUIS
      SET                                            --NU_ADQUIS = NU_ADQUIS_,
         NU_ADQUISICION = NU_ADQUISICION_,
          FE_ADQUISICION = FE_ADQUISICION_,
          ID_FORMA_INGRESO = ID_FORMA_INGRESO_,
          TX_OBSERVACION = TX_OBSERVACION_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE,
          TX_VOLUMEN = TX_VOLUMEN_,
          TX_ANO = TX_ANO_,
          TX_PERIODO = TX_PERIODO_,
          ID_UBICACION = ID_UBICACION_
    WHERE ID_ADQUISICION = ID_ADQUISICION_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END EDIT_ADQUIS;
/


DROP PROCEDURE EDIT_ANALIT;

CREATE OR REPLACE PROCEDURE           edit_analit (
   id_analit_    IN OUT tbl_analit.id_analit%TYPE,
   id_materi_           tbl_analit.id_materi%TYPE,
   tx_titulo_           tbl_analit.tx_titulo%TYPE,
   nu_pag_ini_          tbl_analit.nu_pag_ini%TYPE,
   nu_pag_fin_          tbl_analit.nu_pag_fin%TYPE,
   tx_resume_           tbl_analit.tx_resume%TYPE,
   tx_usu_mod_          tbl_analit.tx_usu_mod%TYPE,
   id_adquis_           tbl_analit.id_adquis%TYPE)
IS
   v_id_adquis   NUMBER;
BEGIN
   v_id_adquis := id_adquis_;

   IF id_adquis_ = 0
   THEN
      v_id_adquis := NULL;
   END IF;

   UPDATE tbl_analit
      SET id_materi = id_materi_,
          tx_titulo = tx_titulo_,
          nu_pag_ini = nu_pag_ini_,
          nu_pag_fin = nu_pag_fin_,
          tx_resume = tx_resume_,
          tx_usu_mod = tx_usu_mod_,
          fe_mod = SYSDATE,
          id_adquis = v_id_adquis
    WHERE id_analit = id_analit_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END edit_analit;
/


DROP PROCEDURE EDIT_EST_ANALIT;

CREATE OR REPLACE PROCEDURE           edit_est_analit (
   id_analit_    IN OUT   tbl_analit.id_analit%TYPE,
   id_est_reg_            tbl_analit.id_est_reg%TYPE,
   tx_usu_mod_            tbl_analit.tx_usu_mod%TYPE
)
IS
BEGIN
   UPDATE tbl_analit
      SET id_est_reg = id_est_reg_,
          tx_usu_mod = tx_usu_mod_,
          fe_mod = SYSDATE
    WHERE id_analit = id_analit_;

   RETURN;
END edit_est_analit;
/


DROP PROCEDURE EDITORIAL_ADD;

CREATE OR REPLACE PROCEDURE           editorial_add (
   id_editorial_    IN OUT trf_editorial.id_editorial%TYPE,
   tx_editorial_           trf_editorial.tx_editorial%TYPE,
   tx_direccion_           trf_editorial.tx_direccion%TYPE,
   tx_url_                 trf_editorial.tx_url%TYPE,
   id_pais_                trf_editorial.id_pais%TYPE,
   tx_ciudad_              trf_editorial.tx_ciudad%TYPE,
   tx_comentario_          trf_editorial.tx_comentario%TYPE,
   tx_cp_                  trf_editorial.tx_cp%TYPE,
   tx_usu_cre_             trf_editorial.tx_usu_cre%TYPE)
IS
   qt__   NUMBER := 0;
BEGIN
   SELECT NVL (COUNT ('x'), 0)
     INTO qt__
     FROM trf_editorial
    WHERE fg_sit_reg = 'A' AND tx_editorial = tx_editorial_;

   IF qt__ = 0
   THEN
      SELECT trf_editorial_seq.NEXTVAL INTO id_editorial_ FROM DUAL;

      INSERT INTO trf_editorial (id_editorial,
                                 tx_editorial,
                                 tx_direccion,
                                 tx_url,
                                 id_pais,
                                 tx_ciudad,
                                 tx_comentario,
                                 tx_cp,
                                 tx_usu_cre)
          VALUES (id_editorial_,
                  tx_editorial_,
                  tx_direccion_,
                  tx_url_,
                  id_pais_,
                  tx_ciudad_,
                  tx_comentario_,
                  tx_cp_,
                  tx_usu_cre_);
   ELSE
      SELECT id_Editorial
        INTO id_editorial_
        FROM trf_editorial
       WHERE fg_sit_reg = 'A' AND tx_editorial = tx_editorial_;
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END editorial_add;
/


DROP PROCEDURE EDITORIAL_DEL;

CREATE OR REPLACE PROCEDURE           EDITORIAL_del (
   ID_EDITORIAL_   IN OUT TRF_EDITORIAL.ID_EDITORIAL%TYPE,
   TX_USU_MOD_            TRF_EDITORIAL.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TRF_EDITORIAL
      SET FG_SIT_REG = 'I', TX_USU_MOD = TX_USU_MOD_
    WHERE ID_EDITORIAL = ID_EDITORIAL_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END EDITORIAL_del;
/


DROP PROCEDURE EDITORIAL_EDIT;

CREATE OR REPLACE PROCEDURE           editorial_edit (
   id_editorial_    IN OUT   trf_editorial.id_editorial%TYPE,
   tx_editorial_             trf_editorial.tx_editorial%TYPE,
   tx_direccion_             trf_editorial.tx_direccion%TYPE,
   tx_url_                   trf_editorial.tx_url%TYPE,
   id_pais_                  trf_editorial.id_pais%TYPE,
   tx_ciudad_                trf_editorial.tx_ciudad%TYPE,
   tx_comentario_            trf_editorial.tx_comentario%TYPE,
   tx_cp_                    trf_editorial.tx_cp%TYPE,
   tx_usu_mod_               trf_editorial.tx_usu_mod%TYPE
)
IS
BEGIN
   UPDATE trf_editorial
      SET tx_editorial = tx_editorial_,
          tx_direccion = tx_direccion_,
          tx_url = tx_url_,
          id_pais = id_pais_,
          tx_ciudad = tx_ciudad_,
          tx_comentario = tx_comentario_,
          tx_cp = tx_cp_,
          tx_usu_mod = tx_usu_mod_,
          fe_mod = SYSDATE
    WHERE id_editorial = id_editorial_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END editorial_edit;
/


DROP PROCEDURE EDITORIAL_EDIT_EST;

CREATE OR REPLACE PROCEDURE           EDITORIAL_EDIT_EST (
   ID_EDITORIAL_    TRF_EDITORIAL.ID_EDITORIAL%TYPE,
   ID_EST_REG_      TRF_EDITORIAL.ID_EST_REG%TYPE,
   TX_USU_MOD_      TRF_EDITORIAL.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TRF_EDITORIAL
      SET ID_EST_REG = ID_EST_REG_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_EDITORIAL = ID_EDITORIAL_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END EDITORIAL_EDIT_EST;
/


DROP PROCEDURE ERROR_ADD;

CREATE OR REPLACE PROCEDURE           ERROR_ADD (
   TX_TIPO_ERROR_           AUD_ERRORES.TX_TIPO_ERROR%TYPE,
   TX_DESCRIPCION_ERROR_    AUD_ERRORES.TX_DESCRIPCION_ERROR%TYPE,
   TX_USUARIO_              AUD_ERRORES.TX_USUARIO%TYPE,
    TX_UBICACION_ AUD_ERRORES.TX_UBICACION%TYPE
   
   )
IS
BEGIN
   INSERT INTO AUD_ERRORES (TX_TIPO_ERROR, TX_DESCRIPCION_ERROR, TX_USUARIO, TX_UBICACION)
       VALUES (TX_TIPO_ERROR_, TX_DESCRIPCION_ERROR_, TX_USUARIO_, TX_UBICACION_);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END ERROR_ADD;
/


DROP PROCEDURE FUENTE_ADD;

CREATE OR REPLACE PROCEDURE           FUENTE_ADD (
   ID_FUENTE_        IN OUT TBL_FUENTE.ID_FUENTE%TYPE,
   TX_FUENTE_               TBL_FUENTE.TX_FUENTE%TYPE,
   ID_TIPO_FUENTE_          TBL_FUENTE.ID_TIPO_FUENTE%TYPE,
   TX_URL_                  TBL_FUENTE.TX_URL%TYPE,
   TX_USU_CRE_              TBL_FUENTE.TX_USU_CRE%TYPE)
IS
BEGIN
   SELECT SEQ_FUENTE.NEXTVAL INTO ID_FUENTE_ FROM DUAL;

   INSERT INTO TBL_FUENTE (TBL_FUENTE.ID_FUENTE,
                           TBL_FUENTE.TX_FUENTE,
                           TBL_FUENTE.ID_TIPO_FUENTE,
                           TBL_FUENTE.TX_URL,
                           TBL_FUENTE.TX_USU_CRE)
       VALUES (ID_FUENTE_,
               TX_FUENTE_,
               ID_TIPO_FUENTE_,
               TX_URL_,
               TX_USU_CRE_);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END FUENTE_ADD;
/


DROP PROCEDURE FUENTE_DEL;

CREATE OR REPLACE PROCEDURE           FUENTE_DEL (
   ID_FUENTE_    IN OUT TBL_FUENTE.ID_FUENTE%TYPE,
   TX_USU_ELI_          TBL_FUENTE.TX_USU_ELI%TYPE)
IS
BEGIN
   UPDATE TBL_FUENTE
      SET TBL_FUENTE.FG_SIT_REG = 'I',
          TBL_FUENTE.TX_USU_ELI = TX_USU_ELI_,
          TBL_FUENTE.FE_ELI = SYSDATE
    WHERE TBL_FUENTE.ID_FUENTE = ID_FUENTE_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END FUENTE_DEL;
/


DROP PROCEDURE FUENTE_EDIT;

CREATE OR REPLACE PROCEDURE           FUENTE_EDIT (
   ID_FUENTE_        IN OUT TBL_FUENTE.ID_FUENTE%TYPE,
   TX_FUENTE_               TBL_FUENTE.TX_FUENTE%TYPE,
   ID_TIPO_FUENTE_          TBL_FUENTE.ID_TIPO_FUENTE%TYPE,
   TX_URL_                  TBL_FUENTE.TX_URL%TYPE,
   TX_USU_MOD_              TBL_FUENTE.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_FUENTE
      SET TBL_FUENTE.TX_FUENTE = TX_FUENTE_,
          TBL_FUENTE.ID_TIPO_FUENTE = ID_TIPO_FUENTE_,
          TBL_FUENTE.TX_URL = TX_URL_,
          TBL_FUENTE.TX_USU_MOD = TX_USU_MOD_,
          TBL_FUENTE.FE_MOD = SYSDATE
    WHERE TBL_FUENTE.ID_FUENTE = ID_FUENTE_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END FUENTE_EDIT;
/


DROP PROCEDURE FUENTE_EDIT_EST;

CREATE OR REPLACE PROCEDURE           FUENTE_EDIT_EST (
   ID_FUENTE_    IN OUT TBL_FUENTE.ID_FUENTE%TYPE,
   ID_EST_REG_          TBL_FUENTE.ID_EST_REG%TYPE,
   TX_USU_MOD_          TBL_FUENTE.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_FUENTE
      SET TBL_FUENTE.ID_EST_REG = ID_EST_REG_,
          TBL_FUENTE.TX_USU_MOD = TX_USU_MOD_,
          TBL_FUENTE.FE_MOD = SYSDATE
    WHERE TBL_FUENTE.ID_FUENTE = ID_FUENTE_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END FUENTE_EDIT_EST;
/


DROP PROCEDURE MATERIAL_ADD;

CREATE OR REPLACE PROCEDURE           MATERIAL_ADD (
   ID_MATERI_                        TBL_MATERI.ID_MATERI%TYPE,
   ID_TIP_MAT_                       TBL_MATERI.ID_TIP_MAT%TYPE,
   SIG_FG_COLECC_                    TBL_MATERI.SIG_FG_COLECC%TYPE,
   SIG_TX_CLASIF_                    TBL_MATERI.SIG_TX_CLASIF%TYPE,
   SIG_TX_NOT_INT_                   TBL_MATERI.SIG_TX_NOT_INT%TYPE,
   SIG_TX_NUM_EDI_                   TBL_MATERI.SIG_TX_NUM_EDI%TYPE,
   SIG_TX_ANO_                       TBL_MATERI.SIG_TX_ANO%TYPE,
   SIG_TX_PREFIJ_                    TBL_MATERI.SIG_TX_PREFIJ%TYPE,
   DES_TX_TOMO_                      TBL_MATERI.DES_TX_TOMO%TYPE,
   DES_ID_TIP_MED_                   TBL_MATERI.DES_ID_TIP_MED%TYPE,
   DES_TX_PAG_                       TBL_MATERI.DES_TX_PAG%TYPE,
   PIE_TX_CIUDAD_                    TBL_MATERI.PIE_TX_CIUDAD%TYPE,
   PIE_ID_EDITORIAL_                 TBL_MATERI.PIE_ID_EDITORIAL%TYPE,
   PIE_TX_ANO_                       TBL_MATERI.PIE_TX_ANO%TYPE,
   SER_TX_NOM_COL_                   TBL_MATERI.SER_TX_NOM_COL%TYPE,
   SER_TX_SUBSER_                    TBL_MATERI.SER_TX_SUBSER%TYPE,
   TX_TITULO_                        TBL_MATERI.TX_TITULO%TYPE,
   TX_EDICION_                       TBL_MATERI.TX_EDICION%TYPE,
   TX_NOT_GEN_                       TBL_MATERI.TX_NOT_GEN%TYPE,
   TX_ISBN_                          TBL_MATERI.TX_ISBN%TYPE,
   TX_ISSN_                          TBL_MATERI.TX_ISSN%TYPE,
   TX_RESUME_                        TBL_MATERI.TX_RESUME%TYPE,
   ID_PERIOD_                        TBL_MATERI.ID_PERIOD%TYPE,
   FE_PUBLICACION_                   TBL_MATERI.FE_PUBLICACION%TYPE,
   --TX_FUENTE_                  TBL_MATERI.TX_FUENTE%TYPE,
   TX_USU_CRE_                       TBL_MATERI.TX_USU_CRE%TYPE,
   PUB_PERIODICA_ID_EDITOR_          TBL_MATERI.PUB_PERIODICA_ID_EDITOR%TYPE,
   ID_FUENTE_                 IN OUT TBL_MATERI.ID_FUENTE%TYPE,
   ID_SECCION_                       TBL_MATERI.ID_SECCION%TYPE,
   NU_PAGINA_INI_                    TBL_MATERI.NU_PAGINA_INI%TYPE,
   NU_PAGINA_FIN_                    TBL_MATERI.NU_PAGINA_FIN%TYPE,
   TX_URL_                           TBL_MATERI.TX_URL%TYPE)
IS
BEGIN
   IF ID_FUENTE_ = 0
   THEN
      ID_FUENTE_ := NULL;
   END IF;

   INSERT INTO TBL_MATERI (ID_MATERI,
                           ID_TIP_MAT,
                           SIG_TX_CLASIF,
                           SIG_TX_NOT_INT,
                           SIG_TX_NUM_EDI,
                           TX_TITULO,
                           TX_EDICION,
                           DES_TX_TOMO,
                           PIE_TX_CIUDAD,
                           PIE_ID_EDITORIAL,
                           SER_TX_NOM_COL,
                           TX_NOT_GEN,
                           SER_TX_SUBSER,
                           TX_ISBN,
                           TX_ISSN,
                           TX_RESUME,
                           FE_PUBLICACION,
                           TX_USU_CRE,
                           ID_PERIOD,
                           DES_ID_TIP_MED,
                           DES_TX_PAG,
                           SIG_TX_ANO,
                           PIE_TX_ANO,
                           SIG_FG_COLECC,
                           SIG_TX_PREFIJ,
                           PUB_PERIODICA_ID_EDITOR,
                           TX_SIGNATURA_BUSQUEDA,
                           ID_FUENTE,
                           ID_SECCION,
                           NU_PAGINA_INI,
                           NU_PAGINA_FIN,
                           TX_URL,
                           FL_PREINGRESO)
       VALUES (ID_MATERI_,
               ID_TIP_MAT_,
               SIG_TX_CLASIF_,
               SIG_TX_NOT_INT_,
               SIG_TX_NUM_EDI_,
               TX_TITULO_,
               TX_EDICION_,
               DES_TX_TOMO_,
               PIE_TX_CIUDAD_,
               PIE_ID_EDITORIAL_,
               SER_TX_NOM_COL_,
               TX_NOT_GEN_,
               SER_TX_SUBSER_,
               TX_ISBN_,
               TX_ISSN_,
               TX_RESUME_,
               FE_PUBLICACION_,
               TX_USU_CRE_,
               ID_PERIOD_,
               DES_ID_TIP_MED_,
               DES_TX_PAG_,
               SIG_TX_ANO_,
               PIE_TX_ANO_,
               SIG_FG_COLECC_,
               SIG_TX_PREFIJ_,
               PUB_PERIODICA_ID_EDITOR_,
               F_VIEW_SIGNAT (SIG_FG_COLECC_,
                              SIG_TX_PREFIJ_,
                              SIG_TX_CLASIF_,
                              SIG_TX_NOT_INT_,
                              SIG_TX_NUM_EDI_,
                              SIG_TX_ANO_),
               ID_FUENTE_,
               ID_SECCION_,
               NU_PAGINA_INI_,
               NU_PAGINA_FIN_,
               TX_URL_,
               '0');

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END MATERIAL_ADD;
/


DROP PROCEDURE MATERIAL_AUTOR_ADD;

CREATE OR REPLACE PROCEDURE           MATERIAL_AUTOR_ADD (
   ID_AUTOR_       TBL_MATERIAL_AUTOR.ID_AUTOR%TYPE,
   ID_MATERIAL_    TBL_MATERIAL_AUTOR.ID_MATERIAL%TYPE,
   TX_USU_CRE_     TBL_MATERIAL_AUTOR.TX_USU_CRE%TYPE)
IS
   QT__   NUMBER := 0;
BEGIN
   SELECT NVL (COUNT ('X'), 0)
     INTO QT__
     FROM TBL_MATERIAL_AUTOR
    WHERE ID_MATERIAL = ID_MATERIAL_ AND ID_AUTOR = ID_AUTOR_;

   IF QT__ = 0
   THEN
      INSERT INTO TBL_MATERIAL_AUTOR (TX_USU_CRE, ID_AUTOR, ID_MATERIAL)
          VALUES (TX_USU_CRE_, ID_AUTOR_, ID_MATERIAL_);
   ELSE
      UPDATE TBL_MATERIAL_AUTOR
         SET FG_SIT_REG = 'A', TX_USU_CRE = TX_USU_CRE_
       WHERE ID_MATERIAL = ID_MATERIAL_ AND ID_AUTOR = ID_AUTOR_;
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END MATERIAL_AUTOR_ADD;
/


DROP PROCEDURE MATERIAL_AUTOR_DEL;

CREATE OR REPLACE PROCEDURE           MATERIAL_AUTOR_DEL (
   ID_MATERIAL_    TBL_MATERIAL_AUTOR.ID_MATERIAL%TYPE,
   TX_USU_MOD_     TBL_MATERIAL_AUTOR.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_MATERIAL_AUTOR
      SET FG_SIT_REG = 'I', TX_USU_MOD = TX_USU_MOD_, FE_MOD = SYSDATE
    WHERE ID_MATERIAL = ID_MATERIAL_;
END MATERIAL_AUTOR_DEL;
/


DROP PROCEDURE MATERIAL_DEL;

CREATE OR REPLACE PROCEDURE           MATERIAL_DEL (
   ID_MATERI_     TBL_MATERI.ID_MATERI%TYPE,
   TX_USU_MOD_    TBL_MATERI.TX_USU_MOD%TYPE)
IS
   NU_ERROR   NUMBER;
BEGIN
   DELETE FROM TBL_MATERIAL_IDIOMA
         WHERE ID_MATERIAL = ID_MATERI_;

   DELETE FROM TBL_MATERIAL_AUTOR
         WHERE ID_MATERIAL = ID_MATERI_;

   DELETE FROM TBL_MATERIAL_DESCRIPTOR
         WHERE ID_MATERIAL = ID_MATERI_;

   DELETE FROM TBL_MATERI
         WHERE ID_MATERI = ID_MATERI_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      NU_ERROR := SQLCODE;

      IF NU_ERROR = -2292
      THEN
         raise_application_error (-20000,
                                  '|Este Material esta siendo usado|',
                                  TRUE);
      ELSE
         RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
      END IF;
END MATERIAL_DEL;
/


DROP PROCEDURE MATERIAL_DEL_X_SEGUIMIENTO_DET;

CREATE OR REPLACE PROCEDURE           MATERIAL_DEL_X_SEGUIMIENTO_DET (
   ID_SEGUMIENTO_DETALLE_    TBL_SEGUIMIENTO_DETALLE.ID_SEGUMIENTO_DETALLE%TYPE,
   TX_USU_MOD_               TBL_MATERI.TX_USU_MOD%TYPE)
IS
   NU_ERROR   NUMBER;
BEGIN
   DELETE FROM TBL_MATERI      
    WHERE ID_MATERI IN
                (SELECT ID_MATERIAL
                   FROM TBL_SEGUIMIENTO_DETALLE
                  WHERE ID_SEGUMIENTO_DETALLE = ID_SEGUMIENTO_DETALLE_);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      NU_ERROR := SQLCODE;

      IF NU_ERROR = -2292
      THEN
         raise_application_error (-20000,
                                  '|Este Material esta siendo usado|',
                                  TRUE);
      ELSE
         RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
      END IF;
END MATERIAL_DEL_X_SEGUIMIENTO_DET;
/


DROP PROCEDURE MATERIAL_DESCRIPTOR_ADD;

CREATE OR REPLACE PROCEDURE           MATERIAL_DESCRIPTOR_add (
   ID_DESCRIPTOR_   IN OUT TBL_MATERIAL_DESCRIPTOR.ID_DESCRIPTOR%TYPE,
   ID_MATERIAL_            TBL_MATERIAL_DESCRIPTOR.ID_MATERIAL%TYPE,
   TX_USU_CRE_             TBL_MATERIAL_DESCRIPTOR.TX_USU_CRE%TYPE)
IS
   QT__   NUMBER := 0;
BEGIN
   SELECT NVL (COUNT ('x'), 0)
     INTO QT__
     FROM TBL_MATERIAL_DESCRIPTOR
    WHERE ID_DESCRIPTOR = ID_DESCRIPTOR_ AND ID_MATERIAL = ID_MATERIAL_;

   IF QT__ = 0
   THEN
      INSERT INTO TBL_MATERIAL_DESCRIPTOR (ID_DESCRIPTOR,
                                           ID_MATERIAL,
                                           TX_USU_CRE)
          VALUES (ID_DESCRIPTOR_, ID_MATERIAL_, TX_USU_CRE_);
   ELSE
      UPDATE TBL_MATERIAL_DESCRIPTOR
         SET TX_USU_MOD = TX_USU_CRE_, FE_MOD = SYSDATE, fg_sit_reg = 'A'
       WHERE ID_DESCRIPTOR = ID_DESCRIPTOR_ AND ID_MATERIAL = ID_MATERIAL_;
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END MATERIAL_DESCRIPTOR_add;
/


DROP PROCEDURE MATERIAL_DESCRIPTOR_DEL;

CREATE OR REPLACE PROCEDURE           MATERIAL_DESCRIPTOR_del (
   ID_MATERIAL_   IN OUT TBL_MATERIAL_DESCRIPTOR.ID_MATERIAL%TYPE,
   TX_USU_ELI_           TBL_MATERIAL_DESCRIPTOR.TX_USU_ELI%TYPE)
IS
BEGIN
   UPDATE TBL_MATERIAL_DESCRIPTOR
      SET FG_SIT_REG = 'I', TX_USU_ELI = TX_USU_ELI_, fe_eli = SYSDATE
    WHERE ID_MATERIAL = ID_MATERIAL_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END MATERIAL_DESCRIPTOR_del;
/


DROP PROCEDURE MATERIAL_DESCRIPTOR_EDIT_EST;

CREATE OR REPLACE PROCEDURE           MATERIAL_DESCRIPTOR_edit_est (
   ID_DESCRIPTOR_   IN OUT TBL_MATERIAL_DESCRIPTOR.ID_DESCRIPTOR%TYPE,
   ID_MATERIAL_            TBL_MATERIAL_DESCRIPTOR.ID_MATERIAL%TYPE,
   ID_EST_REG_             TBL_MATERIAL_DESCRIPTOR.ID_EST_REG%TYPE,
   TX_USU_MOD_             TBL_MATERIAL_DESCRIPTOR.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_MATERIAL_DESCRIPTOR
      SET ID_EST_REG = ID_EST_REG_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_DESCRIPTOR = ID_DESCRIPTOR_ AND ID_MATERIAL = ID_MATERIAL_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END MATERIAL_DESCRIPTOR_edit_est;
/


DROP PROCEDURE MATERIAL_EDIT;

CREATE OR REPLACE PROCEDURE           MATERIAL_EDIT (
   ID_MATERI_                  TBL_MATERI.ID_MATERI%TYPE,
   ID_TIP_MAT_                 TBL_MATERI.ID_TIP_MAT%TYPE,
   SIG_FG_COLECC_              TBL_MATERI.SIG_FG_COLECC%TYPE,
   SIG_TX_CLASIF_              TBL_MATERI.SIG_TX_CLASIF%TYPE,
   SIG_TX_NOT_INT_             TBL_MATERI.SIG_TX_NOT_INT%TYPE,
   SIG_TX_NUM_EDI_             TBL_MATERI.SIG_TX_NUM_EDI%TYPE,
   SIG_TX_ANO_                 TBL_MATERI.SIG_TX_ANO%TYPE,
   SIG_TX_PREFIJ_              TBL_MATERI.SIG_TX_PREFIJ%TYPE,
   DES_TX_TOMO_                TBL_MATERI.DES_TX_TOMO%TYPE,
   DES_ID_TIP_MED_             TBL_MATERI.DES_ID_TIP_MED%TYPE,
   DES_TX_PAG_                 TBL_MATERI.DES_TX_PAG%TYPE,
   PIE_TX_CIUDAD_              TBL_MATERI.PIE_TX_CIUDAD%TYPE,
   PIE_ID_EDITORIAL_           TBL_MATERI.PIE_ID_EDITORIAL%TYPE,
   PIE_TX_ANO_                 TBL_MATERI.PIE_TX_ANO%TYPE,
   SER_TX_NOM_COL_             TBL_MATERI.SER_TX_NOM_COL%TYPE,
   SER_TX_SUBSER_              TBL_MATERI.SER_TX_SUBSER%TYPE,
   TX_TITULO_                  TBL_MATERI.TX_TITULO%TYPE,
   TX_EDICION_                 TBL_MATERI.TX_EDICION%TYPE,
   TX_NOT_GEN_                 TBL_MATERI.TX_NOT_GEN%TYPE,
   TX_ISBN_                    TBL_MATERI.TX_ISBN%TYPE,
   TX_ISSN_                    TBL_MATERI.TX_ISSN%TYPE,
   TX_RESUME_                  TBL_MATERI.TX_RESUME%TYPE,
   ID_PERIOD_                  TBL_MATERI.ID_PERIOD%TYPE,
   FE_PUBLICACION_             TBL_MATERI.FE_PUBLICACION%TYPE,
   --TX_FUENTE_                        TBL_MATERI.TX_FUENTE%TYPE,
   TX_USU_MOD_                 TBL_MATERI.TX_USU_MOD%TYPE,
   PUB_PERIODICA_ID_EDITOR_    TBL_MATERI.PUB_PERIODICA_ID_EDITOR%TYPE,
   ID_FUENTE_       IN OUT           TBL_MATERI.ID_FUENTE%TYPE,
   ID_SECCION_                 TBL_MATERI.ID_SECCION%TYPE,
   NU_PAGINA_INI_              TBL_MATERI.NU_PAGINA_INI%TYPE,
   NU_PAGINA_FIN_              TBL_MATERI.NU_PAGINA_FIN%TYPE,
   TX_URL_                     TBL_MATERI.TX_URL%TYPE)
IS
BEGIN
   IF ID_FUENTE_ = 0
   THEN
      ID_FUENTE_ := NULL;
   END IF;
   UPDATE TBL_MATERI
      SET SIG_TX_CLASIF = SIG_TX_CLASIF_,
          SIG_TX_NOT_INT = SIG_TX_NOT_INT_,
          SIG_TX_NUM_EDI = SIG_TX_NUM_EDI_,
          TX_TITULO = TX_TITULO_,
          TX_EDICION = TX_EDICION_,
          DES_TX_TOMO = DES_TX_TOMO_,
          PIE_TX_CIUDAD = PIE_TX_CIUDAD_,
          PIE_ID_EDITORIAL = PIE_ID_EDITORIAL_,
          SER_TX_NOM_COL = SER_TX_NOM_COL_,
          TX_NOT_GEN = TX_NOT_GEN_,
          SER_TX_SUBSER = SER_TX_SUBSER_,
          TX_ISBN = TX_ISBN_,
          TX_ISSN = TX_ISSN_,
          TX_RESUME = TX_RESUME_,
          FE_PUBLICACION = FE_PUBLICACION_,
          ID_FUENTE = ID_FUENTE_,
          ID_SECCION = ID_SECCION_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE,
          ID_PERIOD = ID_PERIOD_,
          DES_ID_TIP_MED = DES_ID_TIP_MED_,
          DES_TX_PAG = DES_TX_PAG_,
          SIG_TX_ANO = SIG_TX_ANO_,
          PIE_TX_ANO = PIE_TX_ANO_,
          SIG_FG_COLECC = SIG_FG_COLECC_,
          SIG_TX_PREFIJ = SIG_TX_PREFIJ_,
          PUB_PERIODICA_ID_EDITOR = PUB_PERIODICA_ID_EDITOR_,
          NU_PAGINA_INI = NU_PAGINA_INI_,
          NU_PAGINA_FIN = NU_PAGINA_FIN_,
          TX_SIGNATURA_BUSQUEDA =
             F_VIEW_SIGNAT (SIG_FG_COLECC_,
                            SIG_TX_PREFIJ_,
                            SIG_TX_CLASIF_,
                            SIG_TX_NOT_INT_,
                            SIG_TX_NUM_EDI_,
                            SIG_TX_ANO_),
          TX_URL = TX_URL_,
          FL_PREINGRESO = 0
    WHERE ID_MATERI = ID_MATERI_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END MATERIAL_EDIT;
/


DROP PROCEDURE MATERIAL_EDIT_EST;

CREATE OR REPLACE PROCEDURE           MATERIAL_EDIT_EST (
   ID_MATERIAL_    TBL_MATERI.ID_MATERI%TYPE,
   ID_EST_REG_     TBL_MATERI.ID_EST_REG%TYPE,
   TX_USU_MOD_     TBL_MATERI.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_MATERI
      SET ID_EST_REG = ID_EST_REG_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_MATERI = ID_MATERIAL_;

   RETURN;
END MATERIAL_EDIT_EST;
/


DROP PROCEDURE MATERIAL_IDIOMA_ADD;

CREATE OR REPLACE PROCEDURE           matERIAL_idiOMA_ADD (
   id_IDIOMA_      tbl_matERIAL_idiOMA.id_IDIOMA%TYPE,
   id_materiAL_    tbl_matERIAL_idiOMA.id_materiAL%TYPE,
   tx_usu_CRE_     tbl_matERIAL_idiOMA.tx_usu_CRE%TYPE)
IS
   qt__   NUMBER;
BEGIN
   SELECT NVL (COUNT (id_materiAL), 0)
     INTO qt__
     FROM tbl_matERIAL_idiOMA
    WHERE id_materiAL = id_materiAL_ AND id_IDIOMA = id_IDIOMA_;

   IF qt__ = 0
   THEN
      INSERT INTO tbl_matERIAL_idiOMA (id_IDIOMA, id_materiAL, tx_usu_CRE)
          VALUES (id_IDIOMA_, id_materiAL_, tx_usu_CRE_);
   ELSE
      UPDATE tbl_matERIAL_idiOMA
         SET fg_sit_reg = 'A'
       WHERE id_materiAL = id_materiAL_ AND id_IDIOMA = id_IDIOMA_;
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END matERIAL_idiOMA_ADD;
/


DROP PROCEDURE MATERIAL_IDIOMA_DEL;

CREATE OR REPLACE PROCEDURE           matERIAL_idiOMA_del (
   id_materiAL_    tbl_matERIAL_idiOMA.id_materiAL%TYPE,
   tx_usu_MOD_     tbl_matERIAL_idiOMA.tx_usu_MOD%TYPE)
IS
BEGIN
   UPDATE tbl_matERIAL_idiOMA
      SET fg_sit_reg = 'I', tx_usu_MOD = tx_usu_MOD_
    WHERE id_materiAL = id_materiAL_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END matERIAL_idiOMA_del;
/


DROP PROCEDURE MATERIAL_PRE_INGRESO_ADD;

CREATE OR REPLACE PROCEDURE           MATERIAL_PRE_INGRESO_ADD (
   ID_MATERI_                  TBL_MATERI.ID_MATERI%TYPE,
   ID_TIP_MAT_                 TBL_MATERI.ID_TIP_MAT%TYPE,
   TX_TITULO_                  TBL_MATERI.TX_TITULO%TYPE,
   ID_PERIOD_                  TBL_MATERI.ID_PERIOD%TYPE,
   PUB_PERIODICA_ID_EDITOR_    TBL_MATERI.PUB_PERIODICA_ID_EDITOR%TYPE,
   TX_USU_CRE_                 TBL_MATERI.TX_USU_CRE%TYPE)
IS
BEGIN
   INSERT INTO TBL_MATERI (ID_MATERI,
                           ID_TIP_MAT,
                           TX_TITULO,
                           TX_USU_CRE,
                           ID_PERIOD,
                           PUB_PERIODICA_ID_EDITOR,
                           FL_PREINGRESO)
       VALUES (ID_MATERI_,
               ID_TIP_MAT_,
               TX_TITULO_,
               TX_USU_CRE_,
               ID_PERIOD_,
               PUB_PERIODICA_ID_EDITOR_,
               1);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END MATERIAL_PRE_INGRESO_ADD;
/


DROP PROCEDURE MATERIAL_PRE_INGRESO_EDIT;

CREATE OR REPLACE PROCEDURE           MATERIAL_PRE_INGRESO_EDIT (
   ID_MATERIAL_                TBL_MATERI.ID_MATERI%TYPE,
   TX_TITULO_                  TBL_MATERI.TX_TITULO%TYPE,
   ID_PERIOD_                  TBL_MATERI.ID_PERIOD%TYPE,
   PUB_PERIODICA_ID_EDITOR_    TBL_MATERI.PUB_PERIODICA_ID_EDITOR%TYPE,
   TX_USU_MOD_                 TBL_MATERI.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_MATERI
      SET TX_TITULO = TX_TITULO_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE,
          ID_PERIOD = ID_PERIOD_,
          PUB_PERIODICA_ID_EDITOR = PUB_PERIODICA_ID_EDITOR_
    WHERE ID_MATERI = ID_MATERIAL_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END MATERIAL_PRE_INGRESO_EDIT;
/


DROP PROCEDURE MATERIAL_SET_INGRESO;

CREATE OR REPLACE PROCEDURE           MATERIAL_SET_INGRESO (
   ID_MATERIAL_    TBL_MATERI.ID_MATERI%TYPE,
   TX_USU_MOD_     TBL_MATERI.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_MATERI
      SET FL_PREINGRESO = 0
    WHERE ID_MATERI = ID_MATERIAL_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END MATERIAL_SET_INGRESO;
/


DROP PROCEDURE PRESTAMO_ADD;

CREATE OR REPLACE PROCEDURE           PRESTAMO_ADD (
   ID_PRESTAMO_        IN OUT TBL_PRESTAMO.ID_PRESTAMO%TYPE,
   ID_CLIENTE_                TBL_PRESTAMO.ID_CLIENTE%TYPE,
   ID_TIPO_PRESTAMO_          TBL_PRESTAMO.ID_TIPO_PRESTAMO%TYPE,
   FE_PRESTAMO_               TBL_PRESTAMO.FE_PRESTAMO%TYPE,
    FE_RESERVA_               TBL_PRESTAMO.FE_RESERVA%TYPE,
   TX_USU_CRE_                TBL_PRESTAMO.TX_USU_CRE%TYPE)
IS
BEGIN
   SELECT TBL_PRESTAMO_SEQ.NEXTVAL INTO ID_PRESTAMO_ FROM DUAL;

   INSERT INTO TBL_PRESTAMO (ID_PRESTAMO,
                             ID_CLIENTE,
                             ID_TIPO_PRESTAMO,
                             FE_PRESTAMO,
                             FE_RESERVA,
                             TX_USU_CRE)
       VALUES (ID_PRESTAMO_,
               ID_CLIENTE_,
               ID_TIPO_PRESTAMO_,
               FE_PRESTAMO_,
               FE_RESERVA_,
               TX_USU_CRE_);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END PRESTAMO_ADD;
/


DROP PROCEDURE PRESTAMO_DETALLE_ADD;

CREATE OR REPLACE PROCEDURE           PRESTAMO_DETALLE_ADD (
   ID_PRESTAMO_                TBL_PRESTAMO_DETALLE.ID_PRESTAMO%TYPE,
   ID_MATERIAL_                TBL_PRESTAMO_DETALLE.ID_MATERIAL%TYPE,
   ID_TIPO_MATERIAL_           TBL_PRESTAMO_DETALLE.ID_TIPO_MATERIAL%TYPE,
   FE_DEVOLUCION_              TBL_PRESTAMO_DETALLE.FE_DEVOLUCION%TYPE,
   ID_ADQUISICION_             TBL_PRESTAMO_DETALLE.ID_ADQUISICION%TYPE,
   ID_ADQUISICION_PRESTADO_    TBL_PRESTAMO_DETALLE.ID_ADQUISICION_PRESTADO%TYPE,
   TX_USU_CRE_                 TBL_PRESTAMO_DETALLE.TX_USU_CRE%TYPE)
IS
BEGIN
   INSERT INTO TBL_PRESTAMO_DETALLE (TBL_PRESTAMO_DETALLE.ID_PRESTAMO,
                                     TBL_PRESTAMO_DETALLE.ID_MATERIAL,
                                     TBL_PRESTAMO_DETALLE.ID_TIPO_MATERIAL,
                                     TBL_PRESTAMO_DETALLE.FE_DEVOLUCION,
                                     TBL_PRESTAMO_DETALLE.ID_ADQUISICION,
                                     ID_ADQUISICION_PRESTADO,
                                     TBL_PRESTAMO_DETALLE.TX_USU_CRE)
       VALUES (ID_PRESTAMO_,
               ID_MATERIAL_,
               ID_TIPO_MATERIAL_,
               FE_DEVOLUCION_,
               ID_ADQUISICION_,
               ID_ADQUISICION_PRESTADO_,
               TX_USU_CRE_);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END PRESTAMO_DETALLE_ADD;
/


DROP PROCEDURE PRESTAMO_DETALLE_ANULAR;

CREATE OR REPLACE PROCEDURE           PRESTAMO_DETALLE_ANULAR (
   ID_PRESTAMO_       TBL_PRESTAMO_DETALLE.ID_PRESTAMO%TYPE,
   ID_MATERIAL_       TBL_PRESTAMO_DETALLE.ID_MATERIAL%TYPE,
   ID_ADQUISICION_    TBL_PRESTAMO_DETALLE.ID_ADQUISICION%TYPE,
   TX_USU_MOD_        TBL_PRESTAMO_DETALLE.TX_USU_MOD%TYPE)
IS
   QT_INVALIDO__   NUMBER := 0;
   QT_TOTAL__      NUMBER := 0;
BEGIN
   UPDATE TBL_PRESTAMO_DETALLE
      SET TBL_PRESTAMO_DETALLE.ID_EST_REG = 0,
          TBL_PRESTAMO_DETALLE.TX_USU_MOD = TX_USU_MOD_,
          TBL_PRESTAMO_DETALLE.ID_ADQUISICION_PRESTADO = NULL,
          TBL_PRESTAMO_DETALLE.FE_ELI = SYSDATE
    WHERE     TBL_PRESTAMO_DETALLE.ID_PRESTAMO = ID_PRESTAMO_
          AND TBL_PRESTAMO_DETALLE.ID_MATERIAL = ID_MATERIAL_
          AND TBL_PRESTAMO_DETALLE.ID_ADQUISICION = ID_ADQUISICION_;

   COMMIT;

   SELECT COUNT (1)
     INTO QT_TOTAL__
     FROM TBL_PRESTAMO_DETALLE
    WHERE TBL_PRESTAMO_DETALLE.FG_SIT_REG = 'A'
          AND TBL_PRESTAMO_DETALLE.ID_PRESTAMO = ID_PRESTAMO_;

   SELECT COUNT (1)
     INTO QT_INVALIDO__
     FROM TBL_PRESTAMO_DETALLE
    WHERE     TBL_PRESTAMO_DETALLE.FG_SIT_REG = 'A'
          AND TBL_PRESTAMO_DETALLE.ID_EST_REG = 0
          AND TBL_PRESTAMO_DETALLE.ID_PRESTAMO = ID_PRESTAMO_;


   IF QT_TOTAL__ = QT_INVALIDO__
   THEN
      UPDATE TBL_PRESTAMO
         SET ID_EST_REG = 0, TX_USU_MOD = TX_USU_MOD_
       WHERE ID_PRESTAMO = ID_PRESTAMO_;
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END PRESTAMO_DETALLE_ANULAR;
/


DROP PROCEDURE PRESTAMO_DETALLE_DEL;

CREATE OR REPLACE PROCEDURE           PRESTAMO_DETALLE_DEL (
   ID_PRESTAMO_       TBL_PRESTAMO_DETALLE.ID_PRESTAMO%TYPE,
   ID_MATERIAL_       TBL_PRESTAMO_DETALLE.ID_MATERIAL%TYPE,
   ID_ADQUISICION_    TBL_PRESTAMO_DETALLE.ID_ADQUISICION%TYPE,
   TX_USU_ELI_        TBL_PRESTAMO_DETALLE.TX_USU_ELI%TYPE)
IS
   QT_ELIMINADO__   NUMBER := 0;
   -- QT_VALIDO__      NUMBER := 0;
   QT_TOTAL__       NUMBER := 0;
BEGIN
   UPDATE TBL_PRESTAMO_DETALLE
      SET TBL_PRESTAMO_DETALLE.FG_SIT_REG = 'I',
          TBL_PRESTAMO_DETALLE.TX_USU_ELI = TX_USU_ELI_,
          TBL_PRESTAMO_DETALLE.ID_ADQUISICION_PRESTADO = NULL,
          TBL_PRESTAMO_DETALLE.FE_ELI = SYSDATE
    WHERE     TBL_PRESTAMO_DETALLE.ID_PRESTAMO = ID_PRESTAMO_
          AND TBL_PRESTAMO_DETALLE.ID_MATERIAL = ID_MATERIAL_
          AND TBL_PRESTAMO_DETALLE.ID_ADQUISICION = ID_ADQUISICION_;

   COMMIT;

   SELECT COUNT (1)
     INTO QT_TOTAL__
     FROM TBL_PRESTAMO_DETALLE
    WHERE TBL_PRESTAMO_DETALLE.ID_PRESTAMO = ID_PRESTAMO_;

   SELECT COUNT (1)
     INTO QT_ELIMINADO__
     FROM TBL_PRESTAMO_DETALLE
    WHERE TBL_PRESTAMO_DETALLE.FG_SIT_REG = 'I'
          AND TBL_PRESTAMO_DETALLE.ID_PRESTAMO = ID_PRESTAMO_;

   /*
      SELECT COUNT (1)
        INTO QT_VALIDO__
        FROM TBL_PRESTAMO_DETALLE
       WHERE TBL_PRESTAMO_DETALLE.FG_SIT_REG = 'A'
             AND TBL_PRESTAMO_DETALLE.ID_PRESTAMO = ID_PRESTAMO_;
   */
   IF QT_TOTAL__ = QT_ELIMINADO__
   THEN
      UPDATE TBL_PRESTAMO
         SET FG_SIT_REG = 'I', TX_USU_MOD = TX_USU_ELI_
       WHERE ID_PRESTAMO = ID_PRESTAMO_;
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END PRESTAMO_DETALLE_DEL;
/


DROP PROCEDURE PRESTAMO_DETALLE_DEVOLVER;

CREATE OR REPLACE PROCEDURE           PRESTAMO_DETALLE_DEVOLVER (
   ID_PRESTAMO_               TBL_PRESTAMO_DETALLE.ID_PRESTAMO%TYPE,
   ID_MATERIAL_               TBL_PRESTAMO_DETALLE.ID_MATERIAL%TYPE,
   ID_ADQUISICION_            TBL_PRESTAMO_DETALLE.ID_ADQUISICION%TYPE,
   FE_DEVOLUCION_EFECTIVA_    TBL_PRESTAMO_DETALLE.FE_DEVOLUCION_EFECTIVA%TYPE,
   TX_USU_MOD_                TBL_PRESTAMO_DETALLE.TX_USU_MOD%TYPE,
   FE_DEVOLUCION_             TBL_PRESTAMO_DETALLE.FE_DEVOLUCION%TYPE,
   FL_RENOVACION_             NUMBER DEFAULT 0)
IS
   ID_PRESTAMO__        TBL_PRESTAMO.ID_PRESTAMO%TYPE;
   ID_CLIENTE__         TBL_PRESTAMO.ID_CLIENTE%TYPE;
   ID_TIPO_PRESTAMO__   TBL_PRESTAMO.ID_TIPO_PRESTAMO%TYPE;
   ID_TIPO_MATERIAL__   TBL_PRESTAMO_DETALLE.ID_TIPO_MATERIAL%TYPE;
BEGIN
   UPDATE TBL_PRESTAMO_DETALLE
      SET FE_DEVOLUCION_EFECTIVA = FE_DEVOLUCION_EFECTIVA_,
          TBL_PRESTAMO_DETALLE.ID_ADQUISICION_PRESTADO = NULL,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE     ID_PRESTAMO = ID_PRESTAMO_
          AND ID_MATERIAL = ID_MATERIAL_
          AND ID_ADQUISICION = ID_ADQUISICION_;

   IF FL_RENOVACION_ = 1
   THEN
      PRESTAMO_RENOVACION (ID_PRESTAMO_,
                           ID_MATERIAL_,
                           ID_ADQUISICION_,
                           FE_DEVOLUCION_EFECTIVA_,
                           TX_USU_MOD_,
                           FE_DEVOLUCION_);
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END PRESTAMO_DETALLE_DEVOLVER;
/


DROP PROCEDURE PRESTAMO_DETALLE_EDIT;

CREATE OR REPLACE PROCEDURE           PRESTAMO_DETALLE_EDIT (
   ID_PRESTAMO_       TBL_PRESTAMO_DETALLE.ID_PRESTAMO%TYPE,
   ID_MATERIAL_       TBL_PRESTAMO_DETALLE.ID_MATERIAL%TYPE,
   FE_DEVOLUCION_     TBL_PRESTAMO_DETALLE.FE_DEVOLUCION%TYPE,
   ID_ADQUISICION_    TBL_PRESTAMO_DETALLE.ID_ADQUISICION%TYPE,
   TX_USU_MOD_        TBL_PRESTAMO_DETALLE.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_PRESTAMO_DETALLE
      SET TBL_PRESTAMO_DETALLE.FE_DEVOLUCION = FE_DEVOLUCION_,
          TBL_PRESTAMO_DETALLE.TX_USU_MOD = TX_USU_MOD_,
          TBL_PRESTAMO_DETALLE.FE_MOD = SYSDATE
    WHERE     TBL_PRESTAMO_DETALLE.ID_PRESTAMO = ID_PRESTAMO_
          AND TBL_PRESTAMO_DETALLE.ID_MATERIAL = ID_MATERIAL_
          AND TBL_PRESTAMO_DETALLE.ID_ADQUISICION = ID_ADQUISICION_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END PRESTAMO_DETALLE_EDIT;
/


DROP PROCEDURE PRESTAMO_EDIT;

CREATE OR REPLACE PROCEDURE           PRESTAMO_EDIT (
   ID_PRESTAMO_        IN OUT TBL_PRESTAMO.ID_PRESTAMO%TYPE,  
   ID_CLIENTE_                TBL_PRESTAMO.ID_CLIENTE%TYPE,
   ID_TIPO_PRESTAMO_          TBL_PRESTAMO.ID_TIPO_PRESTAMO%TYPE,
    FE_PRESTAMO_               TBL_PRESTAMO.FE_PRESTAMO%TYPE,
   TX_USU_MOD_                TBL_PRESTAMO.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_PRESTAMO
      SET FE_PRESTAMO = FE_PRESTAMO_,
          ID_CLIENTE = ID_CLIENTE_,
          ID_TIPO_PRESTAMO = ID_TIPO_PRESTAMO_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_PRESTAMO = ID_PRESTAMO_;


   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END PRESTAMO_EDIT;
/


DROP PROCEDURE PRESTAMO_RENOVACION;

CREATE OR REPLACE PROCEDURE           PRESTAMO_RENOVACION (
   ID_PRESTAMO_               TBL_PRESTAMO_DETALLE.ID_PRESTAMO%TYPE,
   ID_MATERIAL_               TBL_PRESTAMO_DETALLE.ID_MATERIAL%TYPE,
   ID_ADQUISICION_            TBL_PRESTAMO_DETALLE.ID_ADQUISICION%TYPE,
   FE_DEVOLUCION_EFECTIVA_    TBL_PRESTAMO_DETALLE.FE_DEVOLUCION_EFECTIVA%TYPE,
   TX_USU_CRE_                TBL_PRESTAMO_DETALLE.TX_USU_CRE%TYPE,
   FE_DEVOLUCION_             TBL_PRESTAMO_DETALLE.FE_DEVOLUCION%TYPE)
IS
   ID_PRESTAMO__        TBL_PRESTAMO.ID_PRESTAMO%TYPE;
   ID_CLIENTE__         TBL_PRESTAMO.ID_CLIENTE%TYPE;
   ID_TIPO_PRESTAMO__   TBL_PRESTAMO.ID_TIPO_PRESTAMO%TYPE;
   ID_TIPO_MATERIAL__   TBL_PRESTAMO_DETALLE.ID_TIPO_MATERIAL%TYPE;
BEGIN
   SELECT ID_CLIENTE, ID_TIPO_PRESTAMO
     INTO ID_CLIENTE__, ID_TIPO_PRESTAMO__
     FROM TBL_PRESTAMO
    WHERE ID_PRESTAMO = ID_PRESTAMO_;

   PRESTAMO_ADD (ID_PRESTAMO__,
                 ID_CLIENTE__,
                 ID_TIPO_PRESTAMO__,
                 FE_DEVOLUCION_EFECTIVA_,
                 NULL,
                 TX_USU_CRE_);

   SELECT ID_TIPO_MATERIAL
     INTO ID_TIPO_MATERIAL__
     FROM TBL_PRESTAMO_DETALLE
    WHERE     ID_PRESTAMO = ID_PRESTAMO_
          AND ID_MATERIAL = ID_MATERIAL_
          AND ID_ADQUISICION = ID_ADQUISICION_;

   PRESTAMO_DETALLE_ADD (ID_PRESTAMO__,
                         ID_MATERIAL_,
                         ID_TIPO_MATERIAL__,
                         FE_DEVOLUCION_,
                         ID_ADQUISICION_,
                         ID_ADQUISICION_,
                         TX_USU_CRE_);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END PRESTAMO_RENOVACION;
/


DROP PROCEDURE SEGUIMIENTO_ADD;

CREATE OR REPLACE PROCEDURE           SEGUIMIENTO_ADD (
   ID_SEGUIMIENTO_         IN OUT TBL_SEGUIMIENTO.ID_SEGUIMIENTO%TYPE,
   NU_ORDEN_COMPRA_               TBL_SEGUIMIENTO.NU_ORDEN_COMPRA%TYPE,
   NU_MONTO_                      TBL_SEGUIMIENTO.NU_MONTO%TYPE,
   FE_ORDEN_COMPRA_               TBL_SEGUIMIENTO.FE_ORDEN_COMPRA%TYPE,
   TX_DOCUMENTO_                TBL_SEGUIMIENTO.TX_DOCUMENTO%TYPE,
   FE_DOCUMENTO_                       TBL_SEGUIMIENTO.FE_DOCUMENTO%TYPE,
   TX_USU_CRE_                    TBL_SEGUIMIENTO.TX_USU_CRE%TYPE,
   ID_EDITORIAL_                  TBL_SEGUIMIENTO.ID_EDITORIAL%TYPE,
   TX_OBSERVACION_                TBL_SEGUIMIENTO.TX_OBSERVACION%TYPE,
   ID_DISTRIBUIDOR_               TBL_SEGUIMIENTO.ID_DISTRIBUIDOR%TYPE,
   TX_FACTURA_                    TBL_SEGUIMIENTO.TX_FACTURA%TYPE,
   FE_FACTURA_                    TBL_SEGUIMIENTO.FE_FACTURA%TYPE,
   FL_CAJA_CHICA_                 TBL_SEGUIMIENTO.FL_CAJA_CHICA%TYPE,
   ID_TIPO_DOCUMENTO_             TBL_SEGUIMIENTO.ID_TIPO_DOCUMENTO%TYPE,
   ID_FORMA_ADQUISICION_          TBL_SEGUIMIENTO.ID_FORMA_ADQUISICION%TYPE)
IS
BEGIN
   SELECT TBL_SEGUIMIENTO_SEQ.NEXTVAL INTO ID_SEGUIMIENTO_ FROM DUAL;

   INSERT INTO TBL_SEGUIMIENTO (ID_SEGUIMIENTO,
                                NU_ORDEN_COMPRA,
                                NU_MONTO,
                                FE_ORDEN_COMPRA,
                                ID_EDITORIAL,
                                TX_DOCUMENTO,
                                FE_DOCUMENTO,
                                TX_USU_CRE,
                                TX_OBSERVACION,
                                ID_DISTRIBUIDOR,
                                TX_FACTURA,
                                FE_FACTURA,
                                FL_CAJA_CHICA,
                                ID_TIPO_DOCUMENTO,
                                ID_FORMA_ADQUISICION)
       VALUES (ID_SEGUIMIENTO_,
               NU_ORDEN_COMPRA_,
               NU_MONTO_,
               FE_ORDEN_COMPRA_,
               ID_EDITORIAL_,
               TX_DOCUMENTO_,
               FE_DOCUMENTO_,
               TX_USU_CRE_,
               TX_OBSERVACION_,
               ID_DISTRIBUIDOR_,
               TX_FACTURA_,
               FE_FACTURA_,
               FL_CAJA_CHICA_,
               ID_TIPO_DOCUMENTO_,
               ID_FORMA_ADQUISICION_);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END SEGUIMIENTO_ADD;
/


DROP PROCEDURE SEGUIMIENTO_DEL;

CREATE OR REPLACE PROCEDURE           seguimiento_del (
   id_seguimiento_   IN OUT   tbl_seguimiento.id_seguimiento%TYPE,
   tx_usu_mod_                tbl_seguimiento.tx_usu_mod%TYPE
)
IS
BEGIN
   UPDATE tbl_seguimiento
      SET fg_sit_reg = 'I',
          tx_usu_mod = tx_usu_mod_
    WHERE id_seguimiento = id_seguimiento_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END seguimiento_del;
/


DROP PROCEDURE SEGUIMIENTO_DETALLE_ADD;

CREATE OR REPLACE PROCEDURE           SEGUIMIENTO_DETALLE_add (
   ID_SEGUMIENTO_DETALLE_   IN OUT TBL_SEGUIMIENTO_DETALLE.ID_SEGUMIENTO_DETALLE%TYPE,
   ID_SEGUIMIENTO_                 TBL_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO%TYPE,
   ID_MATERIAL_                    TBL_SEGUIMIENTO_DETALLE.ID_MATERIAL%TYPE,
   NU_CANTIDAD_ORDENADA_           TBL_SEGUIMIENTO_DETALLE.NU_CANTIDAD_ORDENADA%TYPE,
   TX_USU_CRE_                     TBL_SEGUIMIENTO_DETALLE.TX_USU_CRE%TYPE)
IS
   QT__   NUMBER := 0;
BEGIN
   SELECT COUNT (1)
     INTO QT__
     FROM TBL_SEGUIMIENTO_DETALLE
    WHERE   ID_SEGUIMIENTO = ID_SEGUIMIENTO_
          AND ID_MATERIAL = ID_MATERIAL_;

   IF QT__ = 0
   THEN
      SELECT TBL_SEGUIMIENTO_DETALLE_seq.NEXTVAL
        INTO ID_SEGUMIENTO_DETALLE_
        FROM DUAL;

      INSERT INTO TBL_SEGUIMIENTO_DETALLE (ID_SEGUMIENTO_DETALLE,
                                           ID_SEGUIMIENTO,
                                           ID_MATERIAL,
                                           NU_CANTIDAD_ORDENADA,
                                           TX_USU_CRE)
          VALUES (ID_SEGUMIENTO_DETALLE_,
                  ID_SEGUIMIENTO_,
                  ID_MATERIAL_,
                  NU_CANTIDAD_ORDENADA_,
                  TX_USU_CRE_);
   ELSE
      UPDATE TBL_SEGUIMIENTO_DETALLE
         SET FG_SIT_REG = 'A', TX_USU_MOD = TX_USU_CRE_
       WHERE   ID_SEGUIMIENTO = ID_SEGUIMIENTO_
             AND ID_MATERIAL = ID_MATERIAL_;
   END IF;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END SEGUIMIENTO_DETALLE_add;
/


DROP PROCEDURE SEGUIMIENTO_DETALLE_DEL;

CREATE OR REPLACE PROCEDURE           SEGUIMIENTO_DETALLE_DEL (
   ID_SEGUMIENTO_DETALLE_    TBL_SEGUIMIENTO_DETALLE.ID_SEGUMIENTO_DETALLE%TYPE,
   TX_USU_MOD_               TBL_SEGUIMIENTO_DETALLE.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_SEGUIMIENTO_DETALLE
      SET FG_SIT_REG = 'I', TX_USU_MOD = TX_USU_MOD_
    WHERE ID_SEGUMIENTO_DETALLE = ID_SEGUMIENTO_DETALLE_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END SEGUIMIENTO_DETALLE_DEL;
/


DROP PROCEDURE SEGUIMIENTO_DETALLE_DEL_ALL;

CREATE OR REPLACE PROCEDURE           SEGUIMIENTO_DETALLE_DEL_ALL (
   ID_SEGUIMIENTO_    TBL_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO%TYPE,
   TX_USU_MOD_        TBL_SEGUIMIENTO_DETALLE.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_SEGUIMIENTO_DETALLE
      SET FG_SIT_REG = 'I', TX_USU_MOD = TX_USU_MOD_
    WHERE ID_SEGUIMIENTO = ID_SEGUIMIENTO_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END SEGUIMIENTO_DETALLE_DEL_ALL;
/


DROP PROCEDURE SEGUIMIENTO_DETALLE_EDIT;

CREATE OR REPLACE PROCEDURE           SEGUIMIENTO_DETALLE_EDIT (
   ID_SEGUIMIENTO_            TBL_SEGUIMIENTO_DETALLE.ID_SEGUIMIENTO%TYPE,
   ID_SEGUIMIENTO_DETALLE_    TBL_SEGUIMIENTO_DETALLE.ID_SEGUMIENTO_DETALLE%TYPE,
   NU_CANTIDAD_ORDENADA_      TBL_SEGUIMIENTO_DETALLE.NU_CANTIDAD_ORDENADA%TYPE,
   TX_USU_MOD_                TBL_SEGUIMIENTO_DETALLE.TX_USU_MOD%TYPE)
IS
BEGIN
   UPDATE TBL_SEGUIMIENTO_DETALLE
      SET NU_CANTIDAD_ORDENADA = NU_CANTIDAD_ORDENADA_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE
    WHERE ID_SEGUIMIENTO = ID_SEGUIMIENTO_
          AND ID_SEGUMIENTO_DETALLE = ID_SEGUIMIENTO_DETALLE_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END SEGUIMIENTO_DETALLE_EDIT;
/


DROP PROCEDURE SEGUIMIENTO_EDIT;

CREATE OR REPLACE PROCEDURE           SEGUIMIENTO_EDIT (
   ID_SEGUIMIENTO_          TBL_SEGUIMIENTO.ID_SEGUIMIENTO%TYPE,
   NU_ORDEN_COMPRA_         TBL_SEGUIMIENTO.NU_ORDEN_COMPRA%TYPE,
   NU_MONTO_                TBL_SEGUIMIENTO.NU_MONTO%TYPE,
   FE_ORDEN_COMPRA_         TBL_SEGUIMIENTO.FE_ORDEN_COMPRA%TYPE,
   TX_DOCUMENTO_            TBL_SEGUIMIENTO.TX_DOCUMENTO%TYPE,
   FE_DOCUMENTO_            TBL_SEGUIMIENTO.FE_DOCUMENTO%TYPE,
   TX_USU_MOD_              TBL_SEGUIMIENTO.TX_USU_MOD%TYPE,
   ID_EDITORIAL_            TBL_SEGUIMIENTO.ID_EDITORIAL%TYPE,
   TX_OBSERVACION_          TBL_SEGUIMIENTO.TX_OBSERVACION%TYPE,
   ID_DISTRIBUIDOR_         TBL_SEGUIMIENTO.ID_DISTRIBUIDOR%TYPE,
   TX_FACTURA_              TBL_SEGUIMIENTO.TX_FACTURA%TYPE,
   FE_FACTURA_              TBL_SEGUIMIENTO.FE_FACTURA%TYPE,
   FL_CAJA_CHICA_           TBL_SEGUIMIENTO.FL_CAJA_CHICA%TYPE,
   ID_TIPO_DOCUMENTO_       TBL_SEGUIMIENTO.ID_TIPO_DOCUMENTO%TYPE,
   ID_FORMA_ADQUISICION_    TBL_SEGUIMIENTO.ID_FORMA_ADQUISICION%TYPE)
IS
   ID_DISTRIBUIDOR__   NUMBER := ID_DISTRIBUIDOR_;
   ID_EDITORIAL__      NUMBER := ID_EDITORIAL_;
BEGIN
   IF ID_DISTRIBUIDOR_ = 0
   THEN
      ID_DISTRIBUIDOR__ := NULL;
   END IF;

   IF ID_EDITORIAL_ = 0
   THEN
      ID_EDITORIAL__ := NULL;
   END IF;

   UPDATE TBL_SEGUIMIENTO
      SET NU_ORDEN_COMPRA = NU_ORDEN_COMPRA_,
          NU_MONTO = NU_MONTO_,
          FE_ORDEN_COMPRA = FE_ORDEN_COMPRA_,
          ID_EDITORIAL = ID_EDITORIAL__,
          TX_DOCUMENTO = TX_DOCUMENTO_,
          FE_DOCUMENTO = FE_DOCUMENTO_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE,
          TX_OBSERVACION = TX_OBSERVACION_,
          ID_DISTRIBUIDOR = ID_DISTRIBUIDOR__,
          TX_FACTURA = TX_FACTURA_,
          FE_FACTURA = FE_FACTURA_,
          FL_CAJA_CHICA = FL_CAJA_CHICA_,
          ID_TIPO_DOCUMENTO = ID_TIPO_DOCUMENTO_,
          ID_FORMA_ADQUISICION = ID_FORMA_ADQUISICION_
    WHERE ID_SEGUIMIENTO = ID_SEGUIMIENTO_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END SEGUIMIENTO_EDIT;
/


DROP PROCEDURE SETEAR_BUSQUEDAS;

CREATE OR REPLACE PROCEDURE           setear_busquedas (
   id_analit_    IN OUT   tbl_analit.id_analit%TYPE,
   id_tip_ana_            tbl_analit.id_tip_ana%TYPE
)
IS
BEGIN
   UPDATE tbl_analit
      SET search_autor =
               f_view_aut_analit (tbl_analit.id_analit, tbl_analit.id_tip_ana);

   UPDATE tbl_materi
      SET search_autor =
               f_view_aut_materi (tbl_materi.id_materi, tbl_materi.id_tip_mat);

   UPDATE tbl_materi
      SET search_editorial = f_view_editorial (tbl_materi.pie_id_editorial);

   UPDATE tbl_materi
      SET search_pub_periodica_editor =
                    f_view_editor_pub_per (tbl_materi.pub_periodica_id_editor);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      raise_application_error (-20000, SQLERRM, TRUE);
END setear_busquedas;
/


DROP PROCEDURE TIPO_ADD;

CREATE OR REPLACE PROCEDURE           TIPO_ADD (
   ID_TIPO_       IN OUT TRF_TIPO.ID_TIPO%TYPE,
   ID_GRUPO_             TRF_TIPO.ID_GRUPO%TYPE,
   TX_TIPO_              TRF_TIPO.TX_TIPO%TYPE,
   TX_USU_CRE_           TRF_TIPO.TX_USU_CRE%TYPE,
   TX_SIGLA_             TRF_TIPO.TX_SIGLA%TYPE,
   ID_TIPO_REF_   IN OUT TRF_TIPO.ID_TIPO_REF%TYPE)
IS
BEGIN
   SELECT S_TBL_TIPO.NEXTVAL INTO ID_TIPO_ FROM DUAL;

   INSERT INTO TRF_TIPO (ID_TIPO,
                         ID_GRUPO,
                         TX_TIPO,
                         TX_SIGLA,
                         ID_TIPO_REF,
                         TX_USU_CRE)
       VALUES (ID_TIPO_,
               ID_GRUPO_,
               TX_TIPO_,
               TX_SIGLA_,
               ID_TIPO_REF_,
               TX_USU_CRE_);

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END TIPO_ADD;
/


DROP PROCEDURE TIPO_DEL;

CREATE OR REPLACE PROCEDURE           TIPO_DEL (
   id_tipo_      trf_tipo.id_tipo%TYPE,
   tx_usu_mod_   trf_tipo.tx_usu_mod%TYPE
)
IS
BEGIN
   UPDATE trf_tipo
      SET fg_sit_reg = 'I',
          tx_usu_mod = tx_usu_mod_,
          fe_mod = SYSDATE
    WHERE id_tipo = id_tipo_;
END TIPO_DEL;
/


DROP PROCEDURE TIPO_EDIT;

CREATE OR REPLACE PROCEDURE           TIPO_EDIT (
   ID_TIPO_       IN OUT TRF_TIPO.ID_TIPO%TYPE,
   TX_TIPO_              TRF_TIPO.TX_TIPO%TYPE,
   TX_USU_MOD_           TRF_TIPO.TX_USU_MOD%TYPE,
   ID_EST_REG_           TRF_TIPO.ID_EST_REG%TYPE,
   TX_SIGLA_             TRF_TIPO.TX_SIGLA%TYPE,
   ID_TIPO_REF_   IN OUT TRF_TIPO.ID_TIPO_REF%TYPE)
IS
BEGIN
   UPDATE TRF_TIPO
      SET TX_TIPO = TX_TIPO_,
          TX_SIGLA = TX_SIGLA_,
          TX_USU_MOD = TX_USU_MOD_,
          FE_MOD = SYSDATE,
          ID_TIPO_REF = ID_TIPO_REF_
    WHERE ID_TIPO = ID_TIPO_;

   RETURN;
EXCEPTION
   WHEN OTHERS
   THEN
      RAISE_APPLICATION_ERROR (-20000, SQLERRM, TRUE);
END TIPO_EDIT;
/


DROP PROCEDURE TIPO_EDIT_EST;

CREATE OR REPLACE PROCEDURE           TIPO_EDIT_EST (
   id_tipo_       trf_tipo.id_tipo%TYPE,
   id_est_reg_    trf_tipo.id_est_reg%TYPE,
   tx_usu_mod_    trf_tipo.tx_usu_mod%TYPE)
IS
BEGIN
   UPDATE trf_tipo
      SET id_est_reg = id_est_reg_,
          tx_usu_mod = tx_usu_mod_,
          fe_mod = SYSDATE
    WHERE id_tipo = id_tipo_;

   RETURN;
END TIPO_EDIT_EST;
/
