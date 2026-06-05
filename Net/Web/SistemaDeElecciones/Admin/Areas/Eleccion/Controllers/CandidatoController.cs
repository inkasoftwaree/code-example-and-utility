using Eleccion.Business.Eleccion;
using Eleccion.Business.Maestro;
using Eleccion.Implement.Mvc;
using Eleccion.Implement.Mvc.Paging;
using Eleccion.Model.Eleccion;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Mvc.Rendering;

namespace Eleccion.Admin.Areas.Eleccion.Controllers
{
    [Area("Eleccion")]
    public class CandidatoController : BaseMvcController
    {
        public IActionResult Index(CandidatoModel c)
        {
            return View(c);
        }

      

        public IActionResult GetById(CandidatoModel c)
        {
            CandidatoBusiness bCandidato = new();
            CandidatoModel? Candidato = bCandidato.GetById(c);
            if (Candidato == null)
            {
                Candidato = new();
                Candidato.IdEstadoPagina = Enu.EstadoPagina.Nuevo;
                Candidato.IDELECCION = c.IDELECCION;
                Candidato.IDLISTA = c.IDLISTA;

            }
            else
            {
                Candidato.IdEstadoPagina = Enu.EstadoPagina.Edicion;
              
            }

            TipoBusiness bTipo = new();
            List<TipoModel> CargoLst = bTipo.GetAllActive(new TipoModel() { IDGRUPO = Enu.Tipo.CargoCandidato });
            CargoLst = CargoLst.OrderByDescending(x => x.NUORDEN).ToList();            
            ViewBag.CargoLst = new SelectList(CargoLst, "IDTIPO", "TXTIPO", Candidato.IDCARGO.Text());


            return PartialView(Candidato);
        }

        public IActionResult GetAll(CandidatoModel c)
        {
            CandidatoBusiness bCandidato = new();
            List<CandidatoModel> items = bCandidato.GetAll(c);
            items= items.OrderBy(x => x.NUORDEN).ToList();
            return PartialView(items);
        }

    }
}
