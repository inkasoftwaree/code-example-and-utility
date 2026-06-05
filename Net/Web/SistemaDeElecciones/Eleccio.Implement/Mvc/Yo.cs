using Eleccion.Model.Seguridad;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Implement.Mvc;
public static class Yo
{
    public static int? IdUsuario => GetCredential()?.IdUsuario;
    public static string? TxPersona => GetCredential()?.TxPersona;
    public static string? TxApellidoP => GetCredential()?.TxApellidoP;
    public static string? TxApellidoM => GetCredential()?.TxApellidoM;
    public static string? NoEmpresa => GetCredential()?.NoEmpresa;

    public static void AnadirMensaje(ProblemDetails? i)
    {
        List<ProblemDetails>? ProblemDetailsList = null;
        byte[]? bytee = null;
        bool? fl = ServiceProviderYo.Session.TryGetValue(Enu.GLOBAL_NAME_SESSION_MESSAGE, out bytee);
        if (fl == true)
        {
            ProblemDetailsList = bytee.ByteToObject<List<ProblemDetails>>();
            ProblemDetailsList.Add(i);
            ServiceProviderYo.Session.Set(Enu.GLOBAL_NAME_SESSION_MESSAGE, ProblemDetailsList);
        }
    }

    public static GlobalCredentialModel? GetCredential()
    {
        return ServiceProviderYo.Session.Get<GlobalCredentialModel>(Enu.GLOBAL_NAME_SESSION_CREDENTIAL);
    }

    public static void SetCredential(GlobalCredentialModel credential)
    {
        ServiceProviderYo.Session.Set(Enu.GLOBAL_NAME_SESSION_CREDENTIAL, credential);
    }

    public static GlobalMenuModel? GetMenu()
    {
        return ServiceProviderYo.Session.Get<GlobalMenuModel>(Enu.GLOBAL_NAME_SESSION_MENU);
    }

    public static void SetMenu(GlobalMenuModel? menu)
    {
        ServiceProviderYo.Session.Set(Enu.GLOBAL_NAME_SESSION_MENU, menu);
    }

    //public static GlobalTokenModel GetToken() => ServiceProviderYo.Current.Session.SesionGet<GlobalTokenModel>(EnuCommon.GLOBAL_NAME_SESSION_TOKEN);
    //public static void SetToken(GlobalTokenModel token) => ServiceProviderYo.Current.Session.SesionSet(EnuCommon.GLOBAL_NAME_SESSION_TOKEN, token);

    public static bool FindPage(string NoArea, string NoControlador, string NoAccion)
    {
        NoArea = NoArea.Minuscula();
        NoControlador = NoControlador.Minuscula();
        NoAccion = NoAccion.Minuscula();

        GlobalMenuModel? SessionMenu = GetMenu();

        bool Fl = false;

        foreach (ModuloUsuarioModel? ModuloUsuario in SessionMenu?.ModuloUsuarioCol?.AsNotNull())
            foreach (var Menu in ModuloUsuario.MenuCol.AsNotNull())
            {
                PaginaModel? TmpPagina = Menu.PaginalCol.AsNotNull().Find(x => x.TxArea.Minuscula() == NoArea && x.TxControlador.Minuscula() == NoControlador && (x.TxAccion.Minuscula() == NoAccion || x.TxParametro == "*"));

                if (TmpPagina != null)
                    Fl = true;
                else
                    foreach (var Pagina in Menu.PaginalCol)
                    {
                        PaginaFlotanteModel? TmpPaginaFlotante = Pagina.PaginaFlotanteCol.AsNotNull().Find(x =>
                            x.TxArea.Minuscula() == NoArea && x.TxControlador.Minuscula() == NoControlador &&
                            (x.TxAccion.Minuscula() == NoAccion || x.TxParametro == "*"));
                        if (TmpPaginaFlotante != null) Fl = true;
                        ServicioWebModel? TmpServicioWeb = Pagina.ServicioWebCol.AsNotNull().Find(x =>
                            x.TxControlador.Minuscula() == NoControlador &&
                            (x.TxAccion.Minuscula() == NoAccion || x.TxParametro == "*"));
                        if (TmpServicioWeb != null) Fl = true;

                        SubPaginaModel? TmpSubPagina = Pagina.SubPaginaCol.AsNotNull().Find(x =>
                            x.TxArea.Minuscula() == NoArea && x.TxControlador.Minuscula() == NoControlador &&
                            (x.TxAccion.Minuscula() == NoAccion || x.TxParametro == "*"));

                        if (TmpPagina != null)
                            Fl = true;
                        else
                            foreach (SubPaginaModel SubPagina in Pagina.SubPaginaCol.AsNotNull())
                            {
                                PaginaFlotanteModel? TmpSubPaginaFlotante = SubPagina.PaginaFlotanteCol.AsNotNull().Find(x =>
                                    x.TxArea.Minuscula() == NoArea && x.TxControlador.Minuscula() == NoControlador &&
                                    (x.TxAccion.Minuscula() == NoAccion || x.TxParametro == "*"));
                                if (TmpSubPaginaFlotante != null) Fl = true;
                                ServicioWebModel? TmpSubServicioWeb = SubPagina.ServicioWebCol.AsNotNull().Find(x =>
                                    x.TxControlador.Minuscula() == NoControlador &&
                                    (x.TxAccion.Minuscula() == NoAccion || x.TxParametro == "*"));
                                if (TmpSubServicioWeb != null) Fl = true;
                            }
                    }
            }

        return Fl;
    }

    public static void SetPaginaActual(PaginaModel c, SubPaginaModel d)
    {
        if (c != null)
        {
            GlobalMenuModel? SessionMenu = GetMenu();
            SessionMenu.PaginaSeleccionada = c;
            SessionMenu.SubPaginaSeleccionada = d;
            SetMenu(SessionMenu);
        }
    }




}