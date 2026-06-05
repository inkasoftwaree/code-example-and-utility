using Eleccion.Business.Eleccion;
using Eleccion.Business.Maestro;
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
    public class PadronController : BaseMvcController
    {
        PadronBusiness? bPadron = null;
        public IActionResult Index(PadronModel c)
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

        public IActionResult Title(PadronModel c)
        {
            TitleModel Title = new TitleModel() { TxTitle = "Padrones", TxDescription = "Mantenimiento de Padrones" };
            if (c.IDELECCION != null)
            {
                Title.Id = "Padron";
                Title.BreadCrumbItemList = new();
                Title.BreadCrumbItemList.Add(new BreadCrumbItemModel() { Id = "IDELECCION", TxTitle = c.TXELECCION, TxValue = c.IDELECCION.Text() });
                return ViewComponent("LayoutPageTitle", Title);
            }
            else
            {
                return new EmptyResult();
            }
        }


        public IActionResult GetById(PadronModel c)
        {
            PadronBusiness bPadron = new();
            PadronModel? Padron = bPadron.GetById(c);
            if (Padron == null)
            {
                Padron = new();
                Padron.IdEstadoPagina = Enu.EstadoPagina.Nuevo;
                Padron.IDELECCION = c.IDELECCION;

            }
            else
            {
                Padron.IdEstadoPagina = Enu.EstadoPagina.Edicion;

            }
            return PartialView(Padron);
        }

        public IActionResult  GetAll(PadronModel c)
        {
            PadronBusiness bPadron = new();
            List<PadronModel> items = bPadron.GetAll(c);

            Paging<PadronModel> paging = new()
            {
                items = items,
                PageIndex = c.PageIndex,
                PageSize = c.PageSize,
                PagerId = "Padron"
            };
            return PartialView(paging);
        }

    }
}
