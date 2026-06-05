using Eleccion.Business.Eleccion;
using Eleccion.Model.Eleccion;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace Balotaje.Controllers
{
    public class HomeController : Controller
    {
       

        [AllowAnonymous]
        public IActionResult Index()
        {
            EleccionBusiness bEleccion = new();
            ListaBusiness bLista = new();
            EleccionModel? Eleccion =  bEleccion.GetByDefault();
            if (Eleccion==null)
            {
                Eleccion= new();
                Eleccion.TXELECCION = "No se encontro elección activa";


            }
            else
            {
                Eleccion.ListaLst = bLista.GetAllActive(new ListaModel() { IDELECCION = Eleccion.IDELECCION });
            }
            ViewBag.Eleccion = Eleccion;




            return View(Eleccion);
        }

       
    }
}