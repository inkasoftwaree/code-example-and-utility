using Microsoft.AspNetCore.Http;

namespace Eleccion.Implement.Http;

[Serializable]
public static class HttpClientUtil
{

    public static bool IsAjaxRequest(HttpContext context)
    {
        if (context == null)
            throw new ArgumentNullException(nameof(context));
        if (context.Request.Query["X-Requested-With"] == "XMLHttpRequest")
            return true;
        if (context.Request.Headers != null)
            return context.Request.Headers["X-Requested-With"] == "XMLHttpRequest";
        return false;
    }
}