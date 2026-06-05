using Eleccion.Business.Eleccion;
using Eleccion.Business.Maestro;
using Eleccion.Implement.Api;
using Eleccion.Model.Eleccion;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Admin.Areas.Eleccion.Controllers.Api
{
    [Route("Eleccion/[controller]")]
    public class EleccionApiController : BaseApiController
    {
        [HttpPost]
        [Route("[action]")]
        public IActionResult Insert([FromBody] EleccionModel c)
        {
            EleccionBusiness bEleccion = new();
            c.IDELECCION = bEleccion.Insert(c);
            return Created(Request.Path, c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Update([FromBody] EleccionModel c)
        {
            EleccionBusiness bEleccion = new();
            bEleccion.Update(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult UpdateState([FromBody] EleccionModel c)
        {
            EleccionBusiness bEleccion = new();
            bEleccion.UpdateState(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Delete([FromBody] EleccionModel c)
        {
            EleccionBusiness bEleccion = new();
            bEleccion.Delete(c);
            return Ok(c);
        }
        [HttpPost]
        [Route("[action]")]
        public IActionResult UpdateDefault([FromBody] EleccionModel c)
        {
            EleccionBusiness bEleccion = new();
            bEleccion.UpdateDefault(c);
            return Ok(c);
        }


    }
}
