using Eleccion.Implement.Mvc;
using Eleccion.Model;
using Eleccion.Model.Seguridad;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;
using Microsoft.AspNetCore.Routing;
using Microsoft.Extensions.Caching.Memory;
using Microsoft.Extensions.Options;

namespace Eleccion.Resource.Views.Shared.Components.LayoutHeader
{
    public class _LayoutHeaderMenuViewComponent : ViewComponent
    {
        private readonly ConfigurationModel _configuration;
        private readonly IMemoryCache _cache;
        //  private readonly HttpConnect _httpConnect;
        public _LayoutHeaderMenuViewComponent(
            IMemoryCache cache
            , IOptions<ConfigurationModel> configuration
            )
        {
            _cache = cache;
            _configuration = configuration.Value;
        }

        public IViewComponentResult Invoke()
        {
            string UrlApp = ConfigurationModel.GetUrlServer(_configuration) + Url.Content("~").Replace("/", "").CheckSlashEnd();

            //string UrlApp = ServiceProviderYo.UrlServer(_cache) + Url.Content("~").Replace("/", "").CheckSlashEnd();
            RouteValueDictionary rv = this.RouteData.Values;
            object NoArea;
            object NoControlador;
            object NoAccion;

            rv.TryGetValue("area", out NoArea);
            rv.TryGetValue("controller", out NoControlador);
            rv.TryGetValue("action", out NoAccion);

            GlobalMenuModel SessionMenu = Yo.GetMenu();

            PaginaModel PaginaSeleccionada = null;
            SubPaginaModel SubPaginaSeleccionada = null;

            foreach (ModuloUsuarioModel ModuloUsuario in SessionMenu.ModuloUsuarioCol)
            {
                if (PaginaSeleccionada != null || SubPaginaSeleccionada != null)
                {
                    break;
                }
                foreach (MenuModel Menu in ModuloUsuario.MenuCol.AsNotNull())
                {
                    PaginaSeleccionada = Menu.PaginalCol.FirstOrDefault(x => x.TxArea == NoArea.Text() && x.TxControlador == NoControlador.Text() && (x.TxAccion == NoAccion.Text() || x.TxParametro == "*"));
                    if (PaginaSeleccionada == null)
                    {
                        foreach (PaginaModel Pagina in Menu.PaginalCol.AsNotNull())
                        {
                            if (Pagina.SubPaginaCol != null)
                            {
                                SubPaginaSeleccionada = Pagina.SubPaginaCol.FirstOrDefault(x => x.TxArea == NoArea.Text() && x.TxControlador == NoControlador.Text() && (x.TxAccion == NoAccion.Text() || x.TxParametro == "*"));
                                if (SubPaginaSeleccionada != null)
                                {
                                    break;
                                }

                            }
                        }
                    }
                    else
                    {
                        break;
                    }
                }
            }

            Yo.SetPaginaActual(PaginaSeleccionada, SubPaginaSeleccionada);

            if (PaginaSeleccionada == null)
            {
                PaginaSeleccionada = SessionMenu.PaginaSeleccionada;
            }
            if (SubPaginaSeleccionada == null)
            {
                SubPaginaSeleccionada = SessionMenu.SubPaginaSeleccionada;
            }

            // @model Tuple<IEnumerable<ModuloUsuarioModel>, PaginaModel, SubPaginaModel>;
            //PaginaModel i =  r.Find(x => x.NoArea.Mayuscula() == Area & x.NoControlador.Mayuscula() == controller & x.NoAccion.Mayuscula() == Action );

            Tuple<IEnumerable<ModuloUsuarioModel>, PaginaModel, SubPaginaModel, string> Modelo = new Tuple<IEnumerable<ModuloUsuarioModel>, PaginaModel, SubPaginaModel, string>(
                SessionMenu.ModuloUsuarioCol, PaginaSeleccionada, SubPaginaSeleccionada, UrlApp);

            //return Generar(SessionMenu.ModuloUsuarioCol, UrlLocal, PaginaSeleccionada, SubPaginaSeleccionada);

            //return View(Modelo);


            //ViewBag.ActivePage = EnuBogaExt.ActivePage.Rubro.Index;
            ////@await Html.PartialAsync("~/Views/Service/Components/Index.cshtml", Item)
            return View("~/Views/Shared/Components/LayoutHeader/_Menu.cshtml", Modelo);
            //  return View("Index", c);
        }




    }
}
