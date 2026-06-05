using Eleccion.Business.Eleccion;
using Eleccion.Implement.Api;
using Eleccion.Model.Eleccion;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Admin.Areas.Eleccion.Controllers.Api
{
    [Route("Eleccion/[controller]")]
    public class ListaApiController : BaseApiController
    {
        [HttpPost]
        [Route("[action]")]
        public IActionResult Insert([FromBody] ListaModel c)
        {
            ListaBusiness bLista = new();
            c.IDLISTA = bLista.Insert(c);
            return Created(Request.Path, c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Update([FromBody] ListaModel c)
        {
            ListaBusiness bLista = new();
            bLista.Update(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult UpdateState([FromBody] ListaModel c)
        {
            ListaBusiness bLista = new();
            bLista.UpdateState(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Delete([FromBody] ListaModel c)
        {
            ListaBusiness bLista = new();
            bLista.Delete(c);
            return Ok(c);
        }

     

    }
}
