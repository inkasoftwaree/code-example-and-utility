using Eleccion.Implement.Mvc;
using Eleccion.Model.Seguridad;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Mvc.Controllers;
using Microsoft.AspNetCore.Mvc.Filters;
using System.Collections;
using System.Linq;
using System.Security.Claims;

namespace Eleccion.Implement.Api;

public class ApiFilterAction : IActionFilter //, IAuthorizationFilter
{
    

    public void OnActionExecuting(ActionExecutingContext context)
    {
        //return;
        var rv = context.RouteData.Values;
        object? TxArea, TxControlador, TxAccion;
        rv.TryGetValue("area", out TxArea);
        rv.TryGetValue("controller", out TxControlador);
        rv.TryGetValue("action", out TxAccion);

        

        bool FlAllowAnonymous = context.ActionDescriptor.EndpointMetadata.Any(em => em.GetType() == typeof(AllowAnonymousAttribute)); 
        if (FlAllowAnonymous) return;


        Accessor.IdUsuario = null;

        /*Solo en este codigo*/
       GlobalCredentialModel? GlobalCredential = Yo.GetCredential();
        /*End Solo en este codigo*/

        //Claim claimCoPersona = context.HttpContext.User.Claims.First(x => x.Type == "IdUsuario");
        if (GlobalCredential != null)
        {
            var descriptor = context.ActionDescriptor as ControllerActionDescriptor;
            if (descriptor != null)
            {
                var parameters = descriptor.MethodInfo.GetParameters();
                foreach (var parameter in parameters)
                {
                    var argument = context.ActionArguments[parameter.Name];
                    var tObject = argument.GetType();
                    if (tObject.Namespace == "System.Collections.Generic")
                    {
                        var collection = (IList)argument;
                        //var argument2 = (IDictionary<string, object>)context.ActionArguments[parameter.Name];
                        foreach (var Item in collection)
                        {
                            var tItem = Item.GetType();
                            var propiedad = tItem.GetProperty("IdUsuario");
                            if (propiedad != null) propiedad.SetValue(Item, int.Parse(GlobalCredential.IdUsuario.Text()), null);
                        }
                    }
                    else
                    {
                        var propiedad = tObject.GetProperty("IdUsuario");
                        if (propiedad != null) propiedad.SetValue(argument, int.Parse(GlobalCredential.IdUsuario.Text()), null);
                    }
                }
            }

            //Accessor.IdUsuario = context.HttpContext.User.Claims.First(x => x.Type == "IdUsuario").Value.Num();
            Accessor.IdUsuario = GlobalCredential.IdUsuario;


            // Accessor.CoIngreso = context.HttpContext.User.Claims.First(x => x.Type == "CoIngreso").Value.Num();

            // Accessor.NoUsuario = context.HttpContext.User.Claims.First(x => x.Type == "NoUsuario").Value;
            //  Accessor.FeUtcIssued = long.Parse(context.HttpContext.User.Claims.First(claim => claim.Type == "iat").Value);
            //  Accessor.FeUtcExpiration = long.Parse(context.HttpContext.User.Claims.First(claim => claim.Type == "exp").Value);
        }

        //     if (context.HttpContext.Request.Headers != null)
    }

    public void OnActionExecuted(ActionExecutedContext context)
    {
    }
}