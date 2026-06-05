using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Caching.Memory;

namespace Eleccion.Resource.Views.Shared.Components.LayoutHeader
{
    public class _LayoutHeaderBaseViewComponent : ViewComponent
    {
        private readonly IMemoryCache _cache;
        //  private readonly HttpConnect _httpConnect;
        public _LayoutHeaderBaseViewComponent(IMemoryCache cache)
        {
            _cache = cache;
        }

        public IViewComponentResult Invoke()
        {
            return View("~/Views/Shared/Components/LayoutHeader/_Base.cshtml");
        }




    }
}
