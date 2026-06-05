using Eleccion.Business.Eleccion;
using Eleccion.Implement.Mvc;
using Eleccion.Implement.Mvc.Paging;
using Eleccion.Model.Control;
using Eleccion.Model.Eleccion;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.Rendering;

namespace Eleccion.Admin.Areas.Eleccion.Controllers
{
    [Area("Eleccion")]
    public class ListaController : BaseMvcController
    {
        public IActionResult Index(ListaModel c)
        {
            EleccionBusiness bEleccion = new();
            List<EleccionModel> EleccionLst = bEleccion.GetAllActive(new EleccionModel());
            EleccionLst = EleccionLst.OrderByDescending(x => x.FEELECCION).ToList();
            foreach (EleccionModel eleccion in EleccionLst)
            {
                eleccion.TXELECCION = eleccion.TXELECCION + " " + eleccion.FEELECCION.FechaHora();
            }
            ViewBag.EleccionLst = new SelectList(EleccionLst, "IDELECCION", "TXELECCION");
            return View(c);
        }
        public IActionResult Title(ListaModel c)
        {
            TitleModel Title = new TitleModel() { TxTitle = "Listas", TxDescription = "Mantenimiento de Listas" };
            if (c.IDELECCION != null)
            {
                Title.Id = "Lista";
                Title.BreadCrumbItemList = new();
                Title.BreadCrumbItemList.Add(new BreadCrumbItemModel() { Id = "IDELECCION", TxTitle = c.TXELECCION, TxValue = c.IDELECCION.Text() });
                return ViewComponent("LayoutPageTitle", Title);
            }
            else
            {
                return new EmptyResult();
            }
        }

        public IActionResult GetById(ListaModel c)
        {
            ListaBusiness bLista = new();
            ListaModel? Lista = bLista.GetById(c);
            if (Lista == null)
            {
                Lista = new();
                Lista.IDELECCION = c.IDELECCION;
                Lista.IdEstadoPagina = Enu.EstadoPagina.Nuevo;
            }
            else
            {
                Lista.IdEstadoPagina = Enu.EstadoPagina.Edicion;

            }
            return PartialView(Lista);
        }

        public IActionResult GetAll(ListaModel c)
        {
            ListaBusiness bLista = new();
            List<ListaModel> items = bLista.GetAll(c);
            items = items.OrderBy(x => x.NUORDEN).ToList();
            Paging<ListaModel> paging = new()
            {
                items = items,
                PageIndex = c.PageIndex,
                PageSize = c.PageSize,
                PagerId = "Lista"
            };
            return PartialView(paging);
        }

    }
}
