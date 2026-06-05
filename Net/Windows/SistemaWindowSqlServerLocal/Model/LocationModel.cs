using System.Runtime.Serialization;

namespace Office.Model
{
  
    public partial class LocationModel
    {
        private string _PathLocal;
        //path = path.Substring(0, path.IndexOf("\\bin") + 1);
        private string FolderDocument = @"Document\";

        public LocationModel() {
            _PathLocal = System.Reflection.Assembly.GetEntryAssembly().Location;
            _PathLocal = _PathLocal.Substring(0, _PathLocal.IndexOf("\\bin") + 1) + @"\";
        }


        private string _Folder;
        public string Folder
        {
            set { _Folder =  value; }
        }

        private int? _IdEntrega;
        public int? IdEntrega
        {
            set { _IdEntrega = value; }
        }

        private string GetFileExcelDespacho
        {
            get
            {
                return _Folder +"_"+ _IdEntrega + ".xlsx"; ;
            }
        }
                
        //public string GetPathFolderTmp
        //{
        //    get
        //    {
        //        return _PathLocal + FolderDocument + _Folder + @"Tmp\";
        //    }
        //}

        public string GetPathFolder
        {
            get
            {
                return _PathLocal + FolderDocument + _Folder + "_" + _IdEntrega + @"\"; 
            }
        }

        public string GetPathFileExcelDespacho
        {
            get
            {
                return _PathLocal + FolderDocument +  GetFileExcelDespacho;
            }
        }

    }
}