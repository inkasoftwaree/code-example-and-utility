using Eleccion.Implement.Api;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Implement.Mvc;


[ServiceFilter(typeof(MvcFilterAction))]
public class BaseMvcController : Controller
{

    public void MsgExito(string msg = "Se guardaron los cambios.")
    {
        ObjectResult2(200, msg);
    }

    public void MsgInformacion(string msg)
    {
        ObjectResult2(100, msg);
    }

    public void MsgPeligro(string msg)
    {
        ObjectResult2(500, msg);
    }

    public void MsgAdvertencia(string msg)
    {
        ObjectResult2(400, msg);
    }

    //protected ObjectResult BadRequest2(string msg = "Incorrect information") => ObjectResult2(400, msg);
    //protected ObjectResult NotFound2(string msg = "Record not found") => ObjectResult2(404, msg);
    private void ObjectResult2(int codeStatusHttp, string msg)
    {
        var http = Glo.StatusHttp(codeStatusHttp);

        var problem = new ProblemDetails();
        problem.Status = int.Parse(http[0]);
        problem.Title = http[1];
        problem.Instance = Request.Path;
        problem.Type = http[2];
        problem.Detail = msg;

        //ProblemDetails problem= new ProblemDetails(msg, Request.Path, int.Parse(http[0]), http[1], http[2]);
        Yo.AnadirMensaje(problem);
        //Yo.AnadirMensaje(new MensajeModel() { NoMensaje = _msg, CoTipoMensaje = EnuCommon.CoTipoMensaje.Exito });
    }



}