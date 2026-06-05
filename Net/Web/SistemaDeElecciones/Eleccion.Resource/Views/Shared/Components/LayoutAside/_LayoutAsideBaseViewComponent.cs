using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Resource.Views.Shared.Components.LayoutAside
{
    public class _LayoutAsideBaseViewComponent : ViewComponent
    {
        public IViewComponentResult Invoke()
        {
            return View("~/Views/Shared/Components/LayoutAside/_Base.cshtml");
        }

    }
}
