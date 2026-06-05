using Eleccion.Business.Eleccion;
using Eleccion.Implement.Api;
using Eleccion.Model.Eleccion;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Admin.Areas.Eleccion.Controllers.Api
{
    [Route("Eleccion/[controller]")]
    public class PadronApiController : BaseApiController
    {
        [HttpPost]
        [Route("[action]")]
        public IActionResult Insert([FromBody] PadronModel c)
        {
            PadronBusiness bPadron = new();
            c.IDPADRON = bPadron.Insert(c);
            return Created(Request.Path, c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Update([FromBody] PadronModel c)
        {
            PadronBusiness bPadron = new();
            bPadron.Update(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult UpdateState([FromBody] PadronModel c)
        {
            PadronBusiness bPadron = new();
            bPadron.UpdateState(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Delete([FromBody] PadronModel c)
        {
            PadronBusiness bPadron = new();
            bPadron.Delete(c);
            return Ok(c);
        }



        [HttpGet]
        [Route("[action]")]
        public IActionResult GetByDocumento([FromQuery] PadronModel c)
        {
            PadronBusiness bPadron = new();
            c = bPadron.GetByDocumento(c);
            if (c == null)
                return NotFound2();
            return Ok(c);
        }

    }
}
