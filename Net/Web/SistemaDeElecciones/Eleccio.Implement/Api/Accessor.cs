using Microsoft.Extensions.Configuration;

namespace Eleccion.Implement.Api;

public static class Accessor
{
    public static IConfiguration? Configuration;
    public static int? IdUsuario { set; get; }

}