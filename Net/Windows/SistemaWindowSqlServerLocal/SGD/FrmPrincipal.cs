using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Office.Bussines.Local.Sgd;
using Office.Bussines.Sgd;
using Office.Model;
using Office.Model.Local.Sgd;
using Office.Model.Sgd;
using Office.Utility.Excel;
using Office.Utility.Global;
using System.ComponentModel;

namespace Office.App
{
    public partial class FrmPrincipal : Form
    {
        public FrmPrincipal()
        {
            InitializeComponent();

        }

        private void LoadNroEntregaDespacho()
        {
            BindingList<KeyValuePair<string, string>> items = new BindingList<KeyValuePair<string, string>>();

            for (int i = 1; i < 10; i++)
            {
                items.Add(new KeyValuePair<string, string>(i.ToString(), i.ToString()));
            }
            CboEntregaDespacho.DisplayMember = "Key";
            CboEntregaDespacho.ValueMember = "Value";
            CboEntregaDespacho.DataSource = items;
            CboEntregaDespacho.Refresh();

            CboEntregaDespacho.SelectedIndex = 0;
        }

        private void FrmPrincipal_Load(object sender, EventArgs e)
        {
            DtpFechaDespacho.Format = DateTimePickerFormat.Custom;
            DtpFechaDespacho.CustomFormat = "dd/MM/yyyy";
            DtpFechaDespacho.MaxDate = DateTime.Today;

            dtpFechaInicial.Format = DateTimePickerFormat.Custom;
            dtpFechaInicial.CustomFormat = "dd/MM/yyyy hh:mm";
            dtpFechaInicial.MaxDate = DateTime.Today;

            dtpFechaFinal.Format = DateTimePickerFormat.Custom;
            dtpFechaFinal.CustomFormat = "dd/MM/yyyy hh:mm";
            dtpFechaFinal.MaxDate = DateTime.Today;

            LoadNroEntregaDespacho();

            //dtpFechaInicial.Format = DateTimePickerFormat.Custom;
            //dtpFechaInicial.CustomFormat = "MM/dd/yyyy hh:mm:ss";
        }

        private void BtnBusca_Click(object sender, EventArgs e)
        {
            RemitoBussines bRemito = new();
            DespachoDetBussines bDespachoDet = new();


            List<RemitoModel> RemitoLst = bRemito.GetAllByRemito(new RemitoModel()
            {
                FEEMISION = dtpFechaInicial.Value.ToString("yyyyMMdd") + "000000"
            });
            RemitoLst = RemitoLst.OrderBy(x => x.FEEMISION).ToList();
            foreach (RemitoModel item in RemitoLst)
            {
                //            @NuAnioDocumento Char(4),
                //@NuEmisionDocumento NVARCHAR(10)
                DespachoDetModel DespachoDet = new();
                DespachoDet.NuAnioDocumento = item.NUANIODOCUMENTO;
                DespachoDet.NuEmisionDocumento = item.NUEMISIONDOCUMENTO;
                DespachoDet = bDespachoDet.GetByDespacho(DespachoDet);
                if (DespachoDet != null)
                {
                    item.IdDespachoDet = DespachoDet.IdDespachoDet;
                }
            }

            dgwRemito.DataSource = null;
            //Set AutoGenerateColumns False
            dgwRemito.AutoGenerateColumns = false;

            //Set Columns Count
            dgwRemito.ColumnCount = 9;

            //Add Columns
            dgwRemito.Columns[0].Name = "FEEMISION";
            dgwRemito.Columns[0].HeaderText = "Fec. Emision";
            dgwRemito.Columns[0].DataPropertyName = "FEEMISION";

            dgwRemito.Columns[1].Name = "NUEXPEDIENTE";
            dgwRemito.Columns[1].HeaderText = "Expediente";
            dgwRemito.Columns[1].DataPropertyName = "NUEXPEDIENTE";
            dgwRemito.Columns[1].Width = 260;

            dgwRemito.Columns[2].Name = "GetDocumento";
            dgwRemito.Columns[2].HeaderText = "Tipo Doc.";
            dgwRemito.Columns[2].DataPropertyName = "GetDocumento";
            dgwRemito.Columns[2].Width = 350;

           

            dgwRemito.Columns[3].Name = "TXEMISIONTIPO";
            dgwRemito.Columns[3].HeaderText = "Tipo Emisor";
            dgwRemito.Columns[3].DataPropertyName = "TXEMISIONTIPO";

            dgwRemito.Columns[4].Name = "TXEMISIONDEPENDENCIA";
            dgwRemito.Columns[4].HeaderText = "Dependencia";
            dgwRemito.Columns[4].DataPropertyName = "TXEMISIONDEPENDENCIA";

            dgwRemito.Columns[5].Name = "TXEMISIONPROVEEDOR";
            dgwRemito.Columns[5].HeaderText = "Proveedor";
            dgwRemito.Columns[5].DataPropertyName = "TXEMISIONPROVEEDOR";

            dgwRemito.Columns[6].Name = "GetEmisionNombres";
            dgwRemito.Columns[6].HeaderText = "Nombres";
            dgwRemito.Columns[6].DataPropertyName = "GetEmisionNombres";
            dgwRemito.Columns[6].Width = 350;

            dgwRemito.Columns[7].Name = "GetEmisionNumeroDocumento";
            dgwRemito.Columns[7].HeaderText = "Documento";
            dgwRemito.Columns[7].DataPropertyName = "GetEmisionNumeroDocumento";
            //dgwRemito.Columns[8].Width = 350;

            //GetEmisionNombres
            //GetEmisionNumeroDocumento
            dgwRemito.Columns[8].Name = "IdDespachoDet";
            dgwRemito.Columns[8].HeaderText = "IdDespachoDet";
            dgwRemito.Columns[8].DataPropertyName = "IdDespachoDet";


            dgwRemito.DataSource = RemitoLst;



        }

        //private void ReadFileDespacho()
        //{
        //    //System.Reflection.Assembly.GetExecutingAssembly().Location1
        //    string applicationLocation = System.Reflection.Assembly.GetEntryAssembly().Location;
        //    // Oficio.RutaIni = applicationLocation.Substring(0, applicationLocation.IndexOf("\\bin") + 1) + @"\docs\" + Oficio.File_Name_Plantilla;
        //    string fileName = applicationLocation.Substring(0, applicationLocation.IndexOf("\\bin") + 1) + @"\Document\Despacho.xlsx";

        //    using (var excel = SpreadsheetDocument.Open(fileName, false))
        //    {

        //        IEnumerable<WorksheetPart> sheets = excel.WorkbookPart.WorksheetParts;
        //        foreach (WorksheetPart wp in sheets)
        //        {
        //            Worksheet worksheet = wp.Worksheet;

        //            if (worksheet.LocalName == "Historial")
        //            {




        //            }

        //            // Loop through each of the rows in the current sheet
        //            //var rows = worksheet.GetFirstChild<SheetData>().Elements<Row>();
        //            //foreach (var row in rows)
        //            //{
        //            //    // Loop through each of the cells in the current row.
        //            //    var cells = row.Elements<Cell>();
        //            //    foreach (var cell in cells)
        //            //    {
        //            //        // Here is where you would do something with the values of the spreadsheet.
        //            //        string str = cell.CellValue.Text;
        //            //    }
        //            //}
        //        }

        //        excel.Close();
        //    }
        //}


        private int? GetIdClasificador(RemitoModel c)
        {

            string txAsunto = c.TXASUNTO;
            int IdTipoExpediente = -5;
            if (txAsunto.IndexOf("RENUNCIA") > -1 || txAsunto.IndexOf("DESAFIL") > -1 || txAsunto.IndexOf("DESAFILIACION") > -1)
            {
                IdTipoExpediente = 1;
            }

            if (txAsunto.IndexOf("DIRECTIVO") > -1)
            {
                IdTipoExpediente = 2;
            }

            if (txAsunto.IndexOf("CONSTANCIA DE AFI") > -1 || txAsunto.IndexOf("CONSTANCIA") > -1)
            {
                IdTipoExpediente = 3;

            }

            if (txAsunto.IndexOf("FISCALIA PENAL") > -1 || txAsunto.IndexOf("RECURSO DE RECONSIDERACION") > -1
                || txAsunto.IndexOf("INDEBIDA") > -1 || txAsunto.IndexOf("PADRON DE AFILIADO") > -1
                || txAsunto.IndexOf("VERIFICACION DE FIRMA") > -1
                || txAsunto.IndexOf("NULIDAD") > -1
                || txAsunto.IndexOf("PERSONERO") > -1
                || txAsunto.IndexOf("APELACION") > -1
                || txAsunto.IndexOf("PADRON DE AFILIADO") > -1
            )
            {
                IdTipoExpediente = 2;
            }

            return IdTipoExpediente;

        }

        private void CreateExcelFileDespacho(string pathNameFileSave, List<RemitoModel> RemitoLst)
        {
            if (File.Exists(pathNameFileSave))
            {
                File.Delete(pathNameFileSave);
            }



            SpreadsheetDocument document = SpreadsheetDocument.Create(pathNameFileSave, SpreadsheetDocumentType.Workbook, true);
            WorkbookPart workbookPart = document.AddWorkbookPart();
            workbookPart.Workbook = new Workbook();

            WorksheetPart worksheetPart = workbookPart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new Worksheet();


            Columns columns = new Columns();
            columns.Append(1.CreateColumnData(10));//N,	
            columns.Append(2.CreateColumnData(15));//Expediente,	
            columns.Append(3.CreateColumnData(20)); //Remitente,
            columns.Append(4.CreateColumnData(30));//Asunto,
            columns.Append(5.CreateColumnData(20)); //Tipo remitente
            columns.Append(6.CreateColumnData(15));	//Apellido paterno,	
            columns.Append(7.CreateColumnData(15));// Apellido materno,
            columns.Append(8.CreateColumnData(15)); // Nombres
            columns.Append(9.CreateColumnData(15));//Tipo documento,
            columns.Append(10.CreateColumnData(13));//Documento,            
            columns.Append(11.CreateColumnData(12));//Separación,	          

            worksheetPart.Worksheet.Append(columns);

            Sheets sheets = workbookPart.Workbook.AppendChild(new Sheets());
            Sheet sheet = new Sheet() { Id = workbookPart.GetIdOfPart(worksheetPart), SheetId = 1, Name = "Despacho" };
            sheets.Append(sheet);
            worksheetPart.Worksheet.Save();


            SheetData sheetData = worksheetPart.Worksheet.AppendChild(new SheetData());


            WorkbookStylesPart stylePart = workbookPart.AddNewPart<WorkbookStylesPart>();
            stylePart.Stylesheet = ExcelStyle.VocStyleSheet();
            stylePart.Stylesheet.CellFormats.Count = UInt32Value.FromUInt32((uint)stylePart.Stylesheet.CellFormats.ChildElements.Count);

            stylePart.Stylesheet.Save();

            Row row;
            int nuRow = 16;

            row = new Row();
            row.Append(
                "NUANIO".ConstructCell(CellValues.String, 2),
                "NUEMISION".ConstructCell(CellValues.String, 2),
                "N".ConstructCell(CellValues.String, 2),
                "Expediente".ConstructCell(CellValues.String, 2),
                "Remitente".ConstructCell(CellValues.String, 2),//NoManzana,
                "Asunto".ConstructCell(CellValues.String, 2),//NuLote,

                "Expediente Sgd".ConstructCell(CellValues.String, 2),
                "Tipo remitente".ConstructCell(CellValues.String, 2), //NuArea,
                "Apellido paterno".ConstructCell(CellValues.String, 2), //NuArea,
                "Apellido materno".ConstructCell(CellValues.String, 2),
                "Nombres".ConstructCell(CellValues.String, 2),
                "Tipo documento".ConstructCell(CellValues.String, 2),
                "DNI".ConstructCell(CellValues.String, 2),
                "Tipo documento".ConstructCell(CellValues.String, 2),
                "N° documento".ConstructCell(CellValues.String, 2),
               
                "Archivo".ConstructCell(CellValues.String, 2),
                 "Clasificador".ConstructCell(CellValues.String, 2)
                ); sheetData.AppendChild(row);

            nuRow++;


            foreach (RemitoModel item in RemitoLst)
            {
                nuRow++;
                row = new Row();
                row.Append(
                   item.NUANIODOCUMENTO.ConstructCell(CellValues.String, 5),
                   item.NUEMISIONDOCUMENTO.ConstructCell(CellValues.String, 5),
                   "".ConstructCell(CellValues.String, 5),
                    "".ConstructCell(CellValues.String, 5),
                  
                  string.Concat(item.TXEMISIONNOMBRE, " ", item.TXEMISIONAPELLIDOPATERNO, " ", item.TXEMISIONAPELLIDOMATERNO).ConstructCell(CellValues.String, 7),
                   item.TXASUNTO.ConstructCell(CellValues.String, 7),
                    item.NUEXPEDIENTE.ConstructCell(CellValues.String, 5),
                   item.TXEMISIONTIPO.ConstructCell(CellValues.String, 7),
                   item.TXEMISIONAPELLIDOPATERNO.ConstructCell(CellValues.Number, 7),
                   item.TXEMISIONAPELLIDOMATERNO.ConstructCell(CellValues.Number, 7),
                    item.TXEMISIONNOMBRE.ConstructCell(CellValues.String, 7),
                   
                    item.TXEMISIONTIPODOCUMENTO.ConstructCell(CellValues.String, 7),
                   item.TXEMISIONNUMERODOCUMENTO.ConstructCell(CellValues.String, 7),
                                     
                   item.TIPODOCUMENTO.ConstructCell(CellValues.String, 7),
                   item.NUDOCUMENTO.ConstructCell(CellValues.String, 7),
                   (item.NUANIODOCUMENTO + "_" + item.NUEMISIONDOCUMENTO + "_Doc.pdf").ConstructCell(CellValues.String, 7),
                   GetIdClasificador(item).Text().ConstructCell(CellValues.Number, 2)
                );

                sheetData.AppendChild(row);
            }

            //string TxPathLogoEmpresa = EnuTipoGeneral.FormatoArchivo.Seguridad.LogoEmpresa.With(x => { x.NoArchivo = Etapa.NoArchivoEmpresa; x.NoExtension = Etapa.NoExtensionEmpresa; }).GetPathArchivoFile(_configuration);
            // Oficio.RutaIni = applicationLocation.Substring(0, applicationLocation.IndexOf("\\bin") + 1) + @"\docs\" + Oficio.File_Name_Plantilla;
            //ExcelHelper.InsertImage(worksheetPart.Worksheet, 0, 0, 3, 1, fileName);

            worksheetPart.Worksheet.Save();
            workbookPart.Workbook.Save();
            document.Close();
        }


        private void BtnExportar_Click(object sender, EventArgs e)
        {
            int? IdDespachoCab = CreaDespachoCab();
            if (IdDespachoCab == -1)
            {
                MessageBox.Show("El despacho ya existe", "Exito");
                return;
            }

            RemitoBussines bRemito = new();
            ArchivoBussines bArchivo = new();
            AnexoBussines bAnexo = new();
            DespachoDetBussines bDespachoDet = new();

            List<RemitoModel> RemitoLst = bRemito.GetAllByRemito(new RemitoModel()
            {
                FEEMISION = dtpFechaInicial.Value.ToString("yyyyMMdd") + "000000"
            });


            LocationModel Location = new() { Folder = DtpFechaDespacho.Value.ToString("yyyyMMdd"), IdEntrega = CboEntregaDespacho.SelectedValue.Num() };


            if (Directory.Exists(Location.GetPathFolder))
            {
                Directory.Delete(Location.GetPathFolder, true);
            }

            if (!Directory.Exists(Location.GetPathFolder))
            {
                Directory.CreateDirectory(Location.GetPathFolder);
            }

            RemitoLst = RemitoLst.OrderBy(x => x.FEEMISION).ToList();

            foreach (RemitoModel item in RemitoLst)
            {
                ArchivoModel Archivo = bArchivo.GetByRemito(new ArchivoModel() { NUANIODOCUMENTO = item.NUANIODOCUMENTO, NUEMISIONDOCUMENTO = item.NUEMISIONDOCUMENTO });
                if (Archivo != null)
                {
                    string pathNameFolderSaveThis = Location.GetPathFolder + item.NUANIODOCUMENTO + "_" + item.NUEMISIONDOCUMENTO + "_Doc.pdf";
                    using (FileStream fs = new FileStream(pathNameFolderSaveThis, FileMode.Create, FileAccess.Write))
                    {
                        fs.Write(Archivo.BLDOCUMENTO, 0, Archivo.BLDOCUMENTO.Length);
                        //return true;
                    }
                }
                Archivo = null;

                List<AnexoModel> AnexoLst = bAnexo.GetAllByRemito(new AnexoModel() { NUANIODOCUMENTO = item.NUANIODOCUMENTO, NUEMISIONDOCUMENTO = item.NUEMISIONDOCUMENTO });
                AnexoLst = AnexoLst.OrderBy(x => x.NUANEXO).ToList();
                foreach (AnexoModel itemAnexo in AnexoLst)
                {
                    string pathNameFolderSaveThis = Location.GetPathFolder + item.NUANIODOCUMENTO + "_" + item.NUEMISIONDOCUMENTO + "_Ane_" + itemAnexo.NUANEXO + ".pdf";
                    using (FileStream fs = new FileStream(pathNameFolderSaveThis, FileMode.Create, FileAccess.Write))
                    {
                        fs.Write(itemAnexo.BLDOCUMENTO, 0, itemAnexo.BLDOCUMENTO.Length);
                        //return true;
                    }
                }
                AnexoLst.Clear();
                AnexoLst = null;

                DespachoDetModel DespachoDet = new();
                DespachoDet.IdDespachoCab = IdDespachoCab;
                DespachoDet.NuAnioDocumento = item.NUANIODOCUMENTO;
                DespachoDet.NuEmisionDocumento = item.NUEMISIONDOCUMENTO;
                DespachoDet.FeEmision = item.FEEMISION;
                bDespachoDet.Insert(DespachoDet);
            }

            CreateExcelFileDespacho(Location.GetPathFileExcelDespacho, RemitoLst);
        }

        private int? CreaDespachoCab()
        {
            DespachoCabBussines bDespachoCab = new();
            DespachoCabModel DespachoCab = new();
            DespachoCab.FeDespacho = DateTime.Now.ToString("yyyyMMdd");
            DespachoCab.IdEntrega = CboEntregaDespacho.SelectedValue.Num();

            DespachoCabModel DespachoCabTmp = bDespachoCab.GetByDespacho(DespachoCab);
            if (DespachoCabTmp != null)
            {
                return -1;
            }
            else
            {
                return bDespachoCab.Insert(DespachoCab);
            }

        }

        private void BtnEliminaDespacho_Click(object sender, EventArgs e)
        {
            DespachoBussines bDespacho = new();
            DespachoCabModel DespachoCab = new();
            DespachoCab.FeDespacho = DtpFechaDespacho.Value.ToString("yyyyMMdd");
            DespachoCab.IdEntrega = CboEntregaDespacho.SelectedValue.Num();
            bDespacho.Delete(DespachoCab);
            bDespacho = null;
            MessageBox.Show("Se elimino", "Exito");
        }

        private void dgwRemito_RowPrePaint(object sender, DataGridViewRowPrePaintEventArgs e)
        {
            if (Convert.ToInt32(dgwRemito.Rows[e.RowIndex].Cells[8].Value) > 0)
            {
                dgwRemito.Rows[e.RowIndex].DefaultCellStyle.BackColor = System.Drawing.Color.LightCoral;
            }
        }

        private void BtnMoverArchivo_Click(object sender, EventArgs e)
        {
            LocationModel Location = new() { Folder = DtpFechaDespacho.Value.ToString("yyyyMMdd"), IdEntrega = CboEntregaDespacho.SelectedValue.Num() };

            using (SpreadsheetDocument document = SpreadsheetDocument.Open(Location.GetPathFileExcelDespacho, true))
            {
                WorkbookPart wbPart = document.WorkbookPart;
                Sheet theSheet = wbPart.Workbook.Descendants<Sheet>().Where(s => s.Name == "Despacho").FirstOrDefault();

                if (theSheet == null)
                {
                    throw new ArgumentException("sheetName");
                }
                WorksheetPart wsPart = (WorksheetPart)(wbPart.GetPartById(theSheet.Id));

                int NuRenuncia = 0;// (int)cell.CellValue.Text.Num();
                int NuSolicitud = 0;// (int)cell.CellValue.Text.Num();
                int NuConstancia = 0;// (int)cell.CellValue.Text.Num();


                for (int rowIndex = 2; rowIndex <= 1500; rowIndex++)
                {
                    string NuAnnioDocumento = wbPart.GetValue2(wsPart, "A" + rowIndex);

                    //if (Directory.Exists(Location.GetPathFolder))
                    //{
                    //    Directory.Delete(Location.GetPathFolder, true);
                    //}
                    //if (!Directory.Exists(Location.GetPathFolder)) Directory.CreateDirectory(Location.GetPathFolder);

                    if (NuAnnioDocumento.NoNulo())
                    {
                        string NuEmisionDocumento = wbPart.GetValue2(wsPart, "B" + rowIndex);
                        int? IdTipoExpediente = wbPart.GetValue2(wsPart, "Q" + rowIndex).Num();
                        //2022_0000060293_Doc
                        string fileDocSource = string.Concat(NuAnnioDocumento, "_", NuEmisionDocumento,"_Doc.pdf");// (string)cell.CellValue.Text;
                        //string fileDocumento = (string)(sheetConsulta.Cells[rowIndex, 3] as Range).Value2;

                        if (fileDocSource.NoNulo())
                        {
                            string CodExpediente = wbPart.GetValue2(wsPart, "G" + rowIndex);
                            string AreaSigla = null;
                            string Anio = null;
                            string Numero = null;
                            if (CodExpediente.NoNulo())
                            {
                                 AreaSigla = CodExpediente.Substring(0, 6);
                                 Anio = CodExpediente.Substring(6, 4);
                                 Numero = CodExpediente.Substring(10, 7);
                                if (int.TryParse(AreaSigla, out int f))
                                {
                                    CodExpediente = Numero + "-" + Anio;
                                }
                                else
                                {
                                    CodExpediente = AreaSigla + "-" + Numero + "-" + Anio;
                                }
                            }
                            else
                            {
                                CodExpediente = wbPart.GetValue2(wsPart, "N" + rowIndex) +"_"+ wbPart.GetValue2(wsPart, "O" + rowIndex);
                                //AreaSigla = CodExpediente.Substring(0, 6);
                                //Anio = CodExpediente.Substring(6, 4);
                                //Numero = CodExpediente.Substring(10, 7);
                            }

                            

                            Cell cell = wsPart.Worksheet.GetCell("D", rowIndex);
                            cell.CellValue = new CellValue(CodExpediente);
                            cell.DataType = new EnumValue<CellValues>(CellValues.String);

                            //   sheetConsulta.Cells[rowIndex, 18].Value = CodExpediente;
                            //CodExpediente = CodExpediente.Mayuscula().Replace(".PDF", "");
                            //string CodDocumento = cell.CellValue.Text;

                            string pathFileSource = Location.GetPathFolder + @"\" + fileDocSource;
                            //string PathFileTarget = PathRootFolderDate + @"\{0}\{1}";
                            string _pathFolderTarget = Location.GetPathFolder + @"\{0}\";

                            string _pathRelativeFile = Location.GetPathFolder + @"\{0}\{1}";
                            //Renuncia
                            if (IdTipoExpediente == 1)
                            {
                                NuRenuncia = NuRenuncia + 1;
                                string thisFolder = "Renuncia";
                                string pathFolderTarget = string.Format(_pathFolderTarget, thisFolder);
                                if (!File.Exists(pathFolderTarget))
                                {
                                    Directory.CreateDirectory(pathFolderTarget);
                                }
                                cell = wsPart.Worksheet.GetCell("C", rowIndex);
                                cell.CellValue = new CellValue(NuRenuncia);
                                cell.DataType = new EnumValue<CellValues>(CellValues.Number);
                                //cell.CellValue = new CellValue(NuRenuncia);
                                //    sheetConsulta.Cells[rowIndex, 1] = NuRenuncia;
                                //string fileTarget = NuRenuncia + "__" + CodExpediente + (CodDocumento.NoNulo() ? "__" + CodDocumento : "") + ".pdf";
                                string fileTarget = NuRenuncia + "__" + CodExpediente + ".pdf";
                                string pathFileTarget = pathFolderTarget + fileTarget;
                                string pathRelativeFile = string.Format(_pathRelativeFile, thisFolder, fileTarget);
                                File.Copy(pathFileSource, pathFileTarget);

                               

                                //sheetConsulta.Hyperlinks.Add(sheetConsulta.Cells[rowIndex, 1], pathRelativeFile, Type.Missing, CodExpediente, CodExpediente);
                                // ExpedienteList.Add(new ExpedienteModel() { CoTipoExpediente = IdTipoExpediente, Index = NuRenuncia });
                            }
                            else if (IdTipoExpediente == 2)
                            {
                                NuSolicitud = NuSolicitud + 1;
                                string thisFolder = "Solicitud";
                                string pathFolderTarget = string.Format(_pathFolderTarget, thisFolder);
                                if (!File.Exists(pathFolderTarget))
                                {
                                    Directory.CreateDirectory(pathFolderTarget);
                                }
                                cell = wsPart.Worksheet.GetCell("C", rowIndex);
                                cell.CellValue = new CellValue(NuSolicitud);
                                cell.DataType = new EnumValue<CellValues>(CellValues.Number);
                                //  sheetConsulta.Cells[rowIndex, 1] = NuSolicitud;
                                string fileTarget = NuSolicitud + "__" + CodExpediente +  ".pdf";
                                string pathFileTarget = pathFolderTarget + fileTarget;
                                string pathRelativeFile = string.Format(_pathRelativeFile, thisFolder, fileTarget);
                                File.Copy(pathFileSource, pathFileTarget);

                                //Link 
                                //sheetConsulta.Hyperlinks.Add(sheetConsulta.Cells[rowIndex, 1], pathRelativeFile, Type.Missing, CodExpediente, CodExpediente);
                                //    ExpedienteList.Add(new ExpedienteModel() { CoTipoExpediente = IdTipoExpediente, Index = NuSolicitud });
                            }
                            else if (IdTipoExpediente == 3)
                            {
                                NuConstancia = NuConstancia + 1;
                                string thisFolder = "Constancia";
                                string pathFolderTarget = string.Format(_pathFolderTarget, thisFolder);
                                if (!File.Exists(pathFolderTarget))
                                {
                                    Directory.CreateDirectory(pathFolderTarget);
                                }
                                cell = wsPart.Worksheet.GetCell("C", rowIndex);
                                cell.CellValue = new CellValue(NuConstancia);
                                cell.DataType = new EnumValue<CellValues>(CellValues.Number);
                                //  sheetConsulta.Cells[rowIndex, 1] = NuConstancia;
                                string fileTarget = NuConstancia + "__" + CodExpediente +  ".pdf";
                                string pathFileTarget = pathFolderTarget + fileTarget;
                                string pathRelativeFile = string.Format(_pathRelativeFile, thisFolder, fileTarget);
                                File.Copy(pathFileSource, pathFileTarget);

                                //Link 
                                // sheetConsulta.Hyperlinks.Add(sheetConsulta.Cells[rowIndex, 1], pathRelativeFile, Type.Missing, CodExpediente, CodExpediente);
                                //    ExpedienteList.Add(new ExpedienteModel() { CoTipoExpediente = IdTipoExpediente, Index = NuConstancia });
                            }


                        }

                    }

                }






            }


            //StringBuilder sb = new StringBuilder();
            ////
            //string txAsunto = "Descarga de expedientes de la casilla virtual - {0} - {1}\n\n\n\n";
            //// Correo para enviar
            //if (int.Parse(DateTime.Now.ToString("HHmm")) <= 1200)
            //{
            //    sb.Append(string.Format(txAsunto, DateTime.Now.ToString("dd/MM/yyyy"), 1));
            //    sb.Append("Buenos días;\n\n");
            //}
            //else
            //{
            //    sb.Append(string.Format(txAsunto, DateTime.Now.ToString("dd/MM/yyyy"), 2));
            //    sb.Append("Buenas tardes;\n\n");
            //}

            //int count = 0, min = 0, max = 0;
            //List<ExpedienteModel> list = null;
            //sb.Append("Se registraron los siguientes expedientes:\n\n");
            //list = ExpedienteList.FindAll(x => x.CoTipoExpediente == 1);
            //count = list.Count();
            //min = 0; max = 0;

            //if (count > 0)
            //{
            //    min = list.Min(x => x.Index);
            //    max = list.Max(x => x.Index);
            //}
            //sb.Append(string.Format("   {0} expediente(s) de renuncia(s) ({1}-{2})\n", count, min, max));

            //list = ExpedienteList.FindAll(x => x.CoTipoExpediente == 2);
            //count = list.Count();
            //min = 0; max = 0;
            //if (count > 0)
            //{
            //    min = list.Min(x => x.Index);
            //    max = list.Max(x => x.Index);
            //}
            //sb.Append(string.Format("   {0} expediente(s) de solicitud(s) ({1}-{2})\n", count, min, max));

            //list = ExpedienteList.FindAll(x => x.CoTipoExpediente == 3);
            //count = list.Count();
            //min = 0; max = 0;
            //if (count > 0)
            //{
            //    min = list.Min(x => x.Index);
            //    max = list.Max(x => x.Index);
            //}
            //sb.Append(string.Format("   {0} expediente(s) de constancia(s) ({1}-{2})\n\n", count, min, max));
            //sb.Append("Además se copio los archivos que contienen los expedientes escaneados:\n\n");
            //sb.Append("   Ruta del archivo de registro de inventario (Ms Excel): \\00 DESPACHO\\MPV\\DOCUMENTOS VIRTUALES 2021.xlsx\n");
            //sb.Append(string.Format("   Ruta de los expedientes (Pdf): \\00 DESPACHO\\MPV\\{0}\n\n", TxDateFolder));

            //sb.Append("PD: Asimismo, se actualizo el registro de Padrón de Afiliados con los expedientes recién ingresados el día de hoy, con lo que Johana realizara la constatación con el físico:\n\n");
            //sb.Append("   Ruta del archivo de registro de Padrón de Afiliados (Ms Excel): \\00 DESPACHO\\MPV\\PadronAfiliado.xlsx\n\n");
            //sb.Append("Atte.\nJonatan Abregu");

            //sheetConsulta.Cells[1, 23] = sb.ToString();

            //CerrarArchivo();

        }
    }
}
