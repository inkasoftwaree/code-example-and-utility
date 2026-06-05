DROP TRIGGER TGR_MATERIAL;

CREATE OR REPLACE TRIGGER TGR_MATERIAL
BEFORE DELETE
ON TBL_MATERI 
REFERENCING NEW AS New OLD AS Old
FOR EACH ROW
/* Formatted on 14/11/2011 11:46:13 a.m. (QP5 v5.136.908.31019) */
DECLARE
BEGIN
   INSERT INTO TBL_MATERIAL_AUD (DES_ID_TIP_MED,
                                 DES_TX_PAG,
                                 DES_TX_TOMO,
                                 FE_CRE,
                                 FE_MOD,
                                 FE_PUBLICACION,
                                 FG_SIT_REG,
                                 FL_PREINGRESO,
                                 ID_EST_REG,
                                 ID_FUENTE,
                                 ID_MATERI,
                                 ID_PERIOD,
                                 ID_SECCION,
                                 ID_TIP_MAT,
                                 NU_PAGINA_FIN,
                                 NU_PAGINA_INI,
                                 PIE_ID_EDITORIAL,
                                 PIE_TX_ANO,
                                 PIE_TX_CIUDAD,
                                 PUB_PERIODICA_ID_EDITOR,
                                 SER_TX_NOM_COL,
                                 SER_TX_SUBSER,
                                 SIG_FG_COLECC,
                                 SIG_TX_ANO,
                                 SIG_TX_CLASIF,
                                 SIG_TX_NOT_INT,
                                 SIG_TX_NUM_EDI,
                                 SIG_TX_PREFIJ,
                                 TX_EDICION,
                                 TX_ISBN,
                                 TX_ISSN,
                                 TX_NOT_GEN,
                                 TX_RESUME,
                                 TX_SIGNATURA_BUSQUEDA,
                                 TX_TITULO,
                                 TX_URL,
                                 TX_USU_CRE,
                                 TX_USU_MOD)
       VALUES (:OLD.DES_ID_TIP_MED,
               :OLD.DES_TX_PAG,
               :OLD.DES_TX_TOMO,
               :OLD.FE_CRE,
               :OLD.FE_MOD,
               :OLD.FE_PUBLICACION,
               :OLD.FG_SIT_REG,
               :OLD.FL_PREINGRESO,
               :OLD.ID_EST_REG,
               :OLD.ID_FUENTE,
               :OLD.ID_MATERI,
               :OLD.ID_PERIOD,
               :OLD.ID_SECCION,
               :OLD.ID_TIP_MAT,
               :OLD.NU_PAGINA_FIN,
               :OLD.NU_PAGINA_INI,
               :OLD.PIE_ID_EDITORIAL,
               :OLD.PIE_TX_ANO,
               :OLD.PIE_TX_CIUDAD,
               :OLD.PUB_PERIODICA_ID_EDITOR,
               :OLD.SER_TX_NOM_COL,
               :OLD.SER_TX_SUBSER,
               :OLD.SIG_FG_COLECC,
               :OLD.SIG_TX_ANO,
               :OLD.SIG_TX_CLASIF,
               :OLD.SIG_TX_NOT_INT,
               :OLD.SIG_TX_NUM_EDI,
               :OLD.SIG_TX_PREFIJ,
               :OLD.TX_EDICION,
               :OLD.TX_ISBN,
               :OLD.TX_ISSN,
               :OLD.TX_NOT_GEN,
               :OLD.TX_RESUME,
               :OLD.TX_SIGNATURA_BUSQUEDA,
               :OLD.TX_TITULO,
               :OLD.TX_URL,
               :OLD.TX_USU_CRE,
               :OLD.TX_USU_MOD);
EXCEPTION
   WHEN OTHERS
   THEN
      -- Consider logging the error and then re-raise
      RAISE;
END;
/


DROP TRIGGER TRG_ADQUISICION;

CREATE OR REPLACE TRIGGER TRG_ADQUISICION
BEFORE DELETE
ON TBL_ADQUIS 
REFERENCING NEW AS NEW OLD AS OLD
FOR EACH ROW
DECLARE
tmpVar NUMBER;
/******************************************************************************
   NAME:       TRG_ADQUISICION
   PURPOSE:    

   REVISIONS:
   Ver        Date        Author           Description
   ---------  ----------  ---------------  ------------------------------------
   1.0        14/11/2011      jabregu       1. Created this trigger.

   NOTES:

   Automatically available Auto Replace Keywords:
      Object Name:     TRG_ADQUISICION
      Sysdate:         14/11/2011
      Date and Time:   14/11/2011, 11:25:43 a.m., and 14/11/2011 11:25:43 a.m.
      Username:        jabregu (set in TOAD Options, Proc Templates)
      Table Name:      TBL_ADQUIS (set in the "New PL/SQL Object" dialog)
      Trigger Options:  (set in the "New PL/SQL Object" dialog)
******************************************************************************/
BEGIN
   INSERT INTO TBL_ADQUISICION_AUD (
   FE_ADQUISICION, FE_CRE, FE_MOD, 
   FG_SIT_REG, ID_ADQUISICION, ID_FORMA_INGRESO, 
   ID_MATERIAL, ID_SEGUIMIENTO, ID_SEGUIMIENTO_DETALLE, 
   ID_TIPO_MATERIAL, ID_UBICACION, NU_ADQUISICION, 
   TX_ANO, TX_OBSERVACION, TX_PERIODO, 
   TX_USU_CRE, TX_USU_MOD, TX_VOLUMEN) 
VALUES (  
   :OLD.FE_ADQUISICION,:OLD.FE_CRE, :OLD.FE_MOD, 
  :OLD.FG_SIT_REG, :OLD.ID_ADQUISICION, :OLD.ID_FORMA_INGRESO, 
   :OLD.ID_MATERIAL, :OLD.ID_SEGUIMIENTO, :OLD.ID_SEGUIMIENTO_DETALLE, 
   :OLD.ID_TIPO_MATERIAL,:OLD.ID_UBICACION, :OLD.NU_ADQUISICION, 
   :OLD.TX_ANO, :OLD.TX_OBSERVACION, :OLD.TX_PERIODO, 
   :OLD.TX_USU_CRE, :OLD.TX_USU_MOD, :OLD.TX_VOLUMEN 
 
   );                   
   

   EXCEPTION
     WHEN OTHERS THEN
       -- Consider logging the error and then re-raise
       RAISE;
END TRG_ADQUISICION;
/
