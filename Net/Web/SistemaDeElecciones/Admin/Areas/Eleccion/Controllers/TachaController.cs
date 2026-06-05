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
    public class TachaController : BaseMvcController
    {
        public IActionResult Index(TachaModel c)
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

        public IActionResult Title(TachaModel c)
        {
            TitleModel Title = new TitleModel() { TxTitle = "Tachas", TxDescription = "Mantenimiento de Tachas" };
            if (c.IDELECCION != null)
            {
                Title.Id = "Tacha";
                Title.BreadCrumbItemList = new();
                Title.BreadCrumbItemList.Add(new BreadCrumbItemModel() { Id = "IDELECCION", TxTitle = c.TXELECCION, TxValue = c.IDELECCION.Text() });
                return ViewComponent("LayoutPageTitle", Title);
            }
            else
            {
                return new EmptyResult();
            }
        }

        public IActionResult GetById(TachaModel c)
        {
            List<TipoModel> MotivoLst = new();
            TachaBusiness bTacha = new();
            TachaModel? Tacha = bTacha.GetById(c);
            if (Tacha == null)
            {
                Tacha = new();
                Tacha.IdEstadoPagina = Enu.EstadoPagina.Nuevo;
                Tacha.IDELECCION = c.IDELECCION;
                Tacha.IDTIPOTACHA = 1;
            }
            else
            {
                Tacha.IdEstadoPagina = Enu.EstadoPagina.Edicion;
            }

            TipoBusiness bTipo = new();
            if (Tacha.IDTIPOTACHA == 1)
            {
                MotivoLst = bTipo.GetAllActive(new TipoModel() { IDGRUPO = Enu.Tipo.MotivoTachaLista });
            }
            else
            {
                MotivoLst = bTipo.GetAllActive(new TipoModel() { IDGRUPO = Enu.Tipo.MotivoTachaCandidato });
            }
            MotivoLst = MotivoLst.OrderByDescending(x => x.NUORDEN).ToList();
            ViewBag.MotivoLst = new SelectList(MotivoLst, "IDTIPO", "TXTIPO", Tacha.IDMOTIVO.Text());
           

            ListaBusiness bLista = new();
            ViewBag.ListaLst= new SelectList(bLista.GetAllActive(new ListaModel() { IDELECCION = c.IDELECCION }), "IDLISTA", "NUORDEN",Tacha.IDLISTA);

            CandidatoBusiness bCandidato = new();
            List<CandidatoModel> CandidatoLst = bCandidato.GetAllActive(new CandidatoModel() { IDELECCION = c.IDELECCION, IDLISTA = Tacha.IDLISTA });
            CandidatoLst = CandidatoLst.OrderBy(x => x.NUORDEN).ToList();
            ViewBag.CandidatoLst = new SelectList(CandidatoLst, "IDCANDIDATO", "TxNombreCompleto", Tacha.IDCANDIDATO);

            return PartialView(Tacha);
        }

        public IActionResult GetAll(TachaModel c)
        {
            TachaBusiness bTacha = new();
            List<TachaModel> items = bTacha.GetAll(c);

            Paging<TachaModel> paging = new()
            {
                items = items,
                PageIndex = c.PageIndex,
                PageSize = c.PageSize,
                PagerId = "Tacha"
            };
            return PartialView(paging);
        }

    }
}
