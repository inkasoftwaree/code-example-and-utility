using Eleccion.Implement.Mvc;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Resource.Controllers
{
    public class GeneralController : BaseMvcController
    {

        [AllowAnonymous]
        public ActionResult NoAcceso()
        {
            return View();
        }

        [AllowAnonymous]
        public ActionResult Error404()
        {
            return View();
        }

        [AllowAnonymous]
        public ActionResult Error500()
        {
            return View();
        }


        [AllowAnonymous]
        public IActionResult ProblemDetails(ProblemDetails c)
        {
            return View(c);

        }

        [AllowAnonymous]
        public IActionResult ProblemDetailsRequest(ProblemDetails c)
        {

            return View(c);

        }





    }

}
