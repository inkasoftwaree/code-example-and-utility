using Eleccion.Model.Control;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Caching.Memory;

namespace Eleccion.Resource.Views.Shared.Components.LayoutPageTitle
{
    public class LayoutTopBarUserMenuViewComponent : ViewComponent
    {
        private readonly IMemoryCache _cache;
        //  private readonly HttpConnect _httpConnect;
        public LayoutTopBarUserMenuViewComponent(IMemoryCache cache)
        {
            _cache = cache;
        }

        public IViewComponentResult Invoke(TitleModel c)
        {
            //return View(new ModelTitle() { TxTitle = "Tipos", TxDescription = "desccsssdasas" });
            return View("~/Views/Shared/Components/LayoutTopBarUserMenu/Default.cshtml", c);
        }




    }
}
