using Eleccion.Implement.Mvc;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Admin.Controllers
{
    public class HomeController : BaseMvcController
    {
        [AllowAnonymous]
        public IActionResult Index()
        {
            //Yo.CoEmpresa;
            return View();
        }
    }
}
