using Eleccion.Business.Eleccion;
using Eleccion.Implement.Mvc;
using Eleccion.Implement.Mvc.Paging;
using Eleccion.Model.Eleccion;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Admin.Areas.Eleccion.Controllers
{

    [Area("Eleccion")]
    public class EleccionController : BaseMvcController
    {
        public IActionResult Index()
        {
            return View();
        }
        public IActionResult? GetById(EleccionModel? c)
        {
            EleccionBusiness bEleccion = new();
            EleccionModel? Eleccion = bEleccion.GetById(c);
            if (Eleccion == null)
            {
                Eleccion = new();
                Eleccion.IdEstadoPagina = Enu.EstadoPagina.Nuevo;
                Eleccion.FEELECCION = DateTime.Now.ToString("yyyy-MM-dd");

            }
            else
            {
                Eleccion.IdEstadoPagina = Enu.EstadoPagina.Edicion;
                string[]? FEELECCION = Eleccion.FEELECCION.InputFecha();
                Eleccion.FEELECCION = FEELECCION[0];
            }
            return PartialView(Eleccion);
        }

        public IActionResult GetAll([FromQuery] EleccionModel c)
        {
            EleccionBusiness bEleccion = new();
            List<EleccionModel> items = bEleccion.GetAll(c);
            items = items.OrderByDescending(x => x.FEELECCION).ToList();

            Paging<EleccionModel> paging = new()
            {
                items = items,
                PageIndex = c.PageIndex,
                PageSize = c.PageSize,
                PagerId = "Eleccion"
            };
            return PartialView(paging);
        }

    }
}
