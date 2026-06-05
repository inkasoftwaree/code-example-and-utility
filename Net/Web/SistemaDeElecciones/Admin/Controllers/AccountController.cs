using Eleccion.Implement.Mvc;
using Eleccion.Model;
using Eleccion.Model.Seguridad;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Options;

namespace Eleccion.Admin.Controllers
{
    [Route("Account")]
    public class AccountController : BaseMvcController
    {
        private readonly ConfigurationModel _configuration;

        public AccountController(
             IOptions<ConfigurationModel> configuration
        ) //: base(httpClientSeguridad, httpClientMaestro, configuration.Value)
        {
            _configuration = configuration.Value;

        }


        [AllowAnonymous]
        [Route("Login")]
        public async Task<IActionResult> Login(PermisoModel Permiso)
        {

            if (Permiso.TxFuncion == "Ok")
            {
                string noMensaje =  GetCredential(Permiso, _configuration.CoModulo);
                if (noMensaje.NoNulo())
                {
                    MsgAdvertencia(noMensaje);
                }
                else
                {
                    return RedirectToAction("Index", "Home", new { area = "" });
                }
            }

            return View("Login", Permiso);
        }




        private string GetCredential(PermisoModel c, int? CoModulo)
        {

            string noMensaje = null;
            if (c.NoUsuario.EsNulo() || c.NoClave.EsNulo())
            {
                noMensaje = "Ingrese datos del usuario.";
            }
            else
            {
                GlobalCredentialModel Credential = new()
                {
                    IdUsuario = -1,
                    NoEmpresa = "Jurado Nacional de Elecciones",
                    TxApellidoM = "Abregu",
                    TxApellidoP = "Chalco",
                    TxPersona = "Jonatan",
                    TxUsuario = "jabregu"
                };


                if (Credential != null)
                {
                    Yo.SetCredential(Credential);

                    GlobalMenuModel MenuModel = new GlobalMenuModel();
                    MenuModel.ModuloUsuarioCol = new List<ModuloUsuarioModel>
                    {
                         new ModuloUsuarioModel(){
                             IdModulo = 1,
                             TxModulo = "Procesos",
                             TxModuloDescripcion = "Módulo de Procesos de Elecciones",
                             MenuCol = new(){
                                    new MenuModel(){ IdMenu=1,
                                                    NuOrden =1,
                                                    IdPerfil =1,
                                                    TxMenu = "Mantenimientos",
                                                    PaginalCol = new()
                                                    {
                                                        new PaginaModel(){ IdMenu = 1, IdTipoPagina =1, IdPagina=1, NuOrden=1, TxOpcion="Elecciones", TxArea ="Eleccion", TxControlador="Eleccion", TxAccion="Index"},
                                                        new PaginaModel(){ IdMenu = 1, IdTipoPagina =1, IdPagina=2, NuOrden=2, TxOpcion="Padrón", TxArea ="Eleccion", TxControlador="Padron", TxAccion="Index"},

                                                    }
                                    },
                                     new MenuModel(){ IdMenu=2,
                                                    NuOrden =1,
                                                    IdPerfil =1,
                                                    TxMenu = "Registros",
                                                    PaginalCol = new()
                                                    {
                                                        new PaginaModel(){ IdMenu = 2, IdTipoPagina =1, IdPagina=3, NuOrden=1, TxOpcion="Listas", TxArea ="Eleccion", TxControlador="Lista", TxAccion="Index"},
                                                        new PaginaModel(){ IdMenu = 2, IdTipoPagina =1, IdPagina=4, NuOrden=2, TxOpcion="Tachas", TxArea ="Eleccion", TxControlador="Tacha", TxAccion="Index"}
                                                    }
                                    }
                             }
                         },
                          new ModuloUsuarioModel(){
                             IdModulo = 2,
                             TxModulo = "Maestros",
                             TxModuloDescripcion = "Módulo de Maestros",
                             MenuCol = new(){
                                    new MenuModel(){ IdMenu=1,
                                                    NuOrden =1,
                                                    IdPerfil =1,
                                                    TxMenu = "Registros",
                                                    PaginalCol = new()
                                                    {
                                                        new PaginaModel(){ IdMenu = 1, IdTipoPagina =1, IdPagina=1, NuOrden=1, TxOpcion="Tipos", TxArea ="Maestro", TxControlador="Tipo", TxAccion="Index"}
                                                    }
                                    }
                             }
                         },



                         new ModuloUsuarioModel(){ IdModulo=2, TxModulo="Seguridad", TxModuloDescripcion="Módulo de Seguridad"  },
                         //new ModuloUsuarioModel(){ IdModulo=3, TxModulo="Maestros", TxModuloDescripcion="Módulo de Maestros"  }
                    };

                    if (MenuModel.ModuloUsuarioCol != null)
                    {
                        Yo.SetMenu(MenuModel);
                    }
                }
                else
                {
                    noMensaje = "Usuario no encontrado.";
                    //MsgAdvertencia("Usuario no encontrado.");
                }
            }


            return noMensaje;
        }




        private async Task Logout()
        {
            //await _httpClientSeguridad.Post<IngresoModel>("Cuenta/IngresoApi/CloseToken", new IngresoModel() { CoEmpresa = Yo.CoEmpresa, CoIngreso = Yo.Ingreso.CoIngreso });
            HttpContext.Session.Clear();
        }

        [Route("Logout")]
        [AllowAnonymous]
        public async Task<IActionResult> Logout(ModuloUsuarioModel c)
        {
            GlobalCredentialModel GlobalCredential = Yo.GetCredential();
            await Logout();
            return View("Login", new PermisoModel());
        }

        private string IpAddress()
        {
            if (Request.Headers.ContainsKey("X-Forwarded-For"))
            {
                return Request.Headers["X-Forwarded-For"];
            }
            else
            {
                return HttpContext.Connection.RemoteIpAddress.MapToIPv4().ToString();
            }
        }

    }
}
