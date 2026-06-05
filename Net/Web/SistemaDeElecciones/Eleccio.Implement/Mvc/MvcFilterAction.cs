using Eleccion.Implement.Api;
using Eleccion.Implement.Http;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc.Controllers;
using Microsoft.AspNetCore.Mvc.Filters;
using System.Reflection;
using System.Security.Claims;

namespace Eleccion.Implement.Mvc;

public class MvcFilterAction : IAsyncActionFilter //, IAuthorizationFilter IAsyncActionFilter
{

    public async Task OnActionExecutionAsync(ActionExecutingContext context, ActionExecutionDelegate next)
    {

        Enu.GLOBAL_IS_AJAX = HttpClientUtil.IsAjaxRequest(context.HttpContext);


        var rv = context.RouteData.Values;
        object? NoArea, NoControlador, NoAccion;
        rv.TryGetValue("area", out NoArea);
        rv.TryGetValue("controller", out NoControlador);
        rv.TryGetValue("action", out NoAccion);

        bool FlAllowAnonymous = context.ActionDescriptor.EndpointMetadata.Any(em => em.GetType() == typeof(AllowAnonymousAttribute));
        if (FlAllowAnonymous)
        {
            await next(); //need to pass the execution to next
            return;
        };
       

        await next(); //need to pass the execution to next
    }
}
