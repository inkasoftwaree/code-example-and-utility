using Eleccion.Business.Eleccion;
using Eleccion.Implement.Api;
using Eleccion.Model.Eleccion;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Admin.Areas.Eleccion.Controllers.Api
{
    [Route("Eleccion/[controller]")]
    public class TachaApiController : BaseApiController
    {
        [HttpPost]
        [Route("[action]")]
        public IActionResult Insert([FromBody] TachaModel c)
        {
            TachaBusiness bTacha = new();
            c.IDTACHA = bTacha.Insert(c);
            return Created(Request.Path, c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Update([FromBody] TachaModel c)
        {
            TachaBusiness bTacha = new();
            bTacha.Update(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult UpdateState([FromBody] TachaModel c)
        {
            TachaBusiness bTacha = new();
            bTacha.UpdateState(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Delete([FromBody] TachaModel c)
        {
            TachaBusiness bTacha = new();
            bTacha.Delete(c);
            return Ok(c);
        }

     

    }
}
