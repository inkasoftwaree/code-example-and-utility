using Eleccion.Business.Eleccion;
using Eleccion.Business.Maestro;
using Eleccion.Data.Eleccion;
using Eleccion.Implement.Mvc;
using Eleccion.Implement.Mvc.Paging;
using Eleccion.Model.Control;
using Eleccion.Model.Eleccion;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.Rendering;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;


namespace Eleccion.Admin.Areas.Maestro.Controllers
{
    [Area("Maestro")]
    public class TipoController : BaseMvcController
    {
        TipoBusiness? bTipo = null;
        public TipoController()
        {
            bTipo = new TipoBusiness();
        }

        public IActionResult Index(TipoModel c)
        {          
            ViewBag.GrupoList = new SelectList(bTipo.GetGrupoAllActive(new TipoModel() { IDGRUPO = 0 }),"IDTIPO","TXDESCRIPCION");
            return View(c);
        }

        public IActionResult Title(TipoModel c)
        {
            TitleModel Title = new TitleModel() { TxTitle = "Tipos", TxDescription = "Tablas maestras" };
            if (c.IDGRUPO != null)
            {
                Title.Id = "Tipo";
                Title.BreadCrumbItemList = new();       
                Title.BreadCrumbItemList.Add(new BreadCrumbItemModel() { Id = "IDGRUPO", TxTitle = c.TXTIPO, TxValue = c.IDGRUPO.Text() });
                return ViewComponent("LayoutPageTitle", Title);
            }
            else
            {
                return new EmptyResult();
            }
        }

        public IActionResult GetById(TipoModel c)
        {
            TipoModel Tipo = bTipo.GetById(c);
            if (Tipo == null)
            {
                Tipo = new();
                Tipo.IDGRUPO = c.IDGRUPO;
                Tipo.IdEstadoPagina = Enu.EstadoPagina.Nuevo;
            }
            else
            {
                Tipo.IdEstadoPagina = Enu.EstadoPagina.Edicion;
            }

            TipoModel Grupo = bTipo.GetGrupoById(new TipoModel() { IDGRUPO = c.IDGRUPO });
            //await _httpClientMaestro.One<TipoModel>("TipoApi/GetByIdGrupo", new TipoModel() { CoModulo = c.CoModulo, CoGrupo = c.CoGrupo });
            (TipoModel, TipoModel) Modelo = new(Grupo, Tipo);
            return PartialView(Modelo);
        }

        public IActionResult GetAll([FromQuery] TipoModel c)
        {
           
            List<TipoModel> items = bTipo.GetAll(c);

            Paging<TipoModel> paging = new()
            {
                items = items,
                PageIndex = c.PageIndex,
                PageSize = c.PageSize,
                PagerId = "Tipo"
            };
            return PartialView(paging);
           
            
        }

    }
}

