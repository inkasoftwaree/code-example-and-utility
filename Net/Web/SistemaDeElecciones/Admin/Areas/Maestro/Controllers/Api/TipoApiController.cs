using Eleccion.Business.Eleccion;
using Eleccion.Business.Maestro;
using Eleccion.Implement.Api;
using Eleccion.Model.Eleccion;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Admin.Areas.Maestro.Controllers.Api
{
    [Route("Maestro/[controller]")]
    public class TipoApiController : BaseApiController
    {
        [HttpPost]
        [Route("[action]")]
        public IActionResult Insert([FromBody] TipoModel c)
        {
            TipoBusiness bTipo = new();
            c.IDTIPO = bTipo.Insert(c);
            return Created(Request.Path, c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Update([FromBody] TipoModel c)
        {
            TipoBusiness bTipo = new();
            bTipo.Update(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult UpdateState([FromBody] TipoModel c)
        {
            TipoBusiness bTipo = new();
            bTipo.UpdateState(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Delete([FromBody] TipoModel c)
        {
            TipoBusiness bTipo = new();
            bTipo.Delete(c);
            return Ok(c);
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult UpdateDefault([FromBody] TipoModel c)
        {
            TipoBusiness bTipo = new();
            bTipo.UpdateDefault(c);
            return Ok(c);
        }


        [HttpGet]
        [Route("[action]")]
        public IActionResult GetAllActive([FromQuery] TipoModel c)
        {
            TipoBusiness bTipo = new();
            IEnumerable<TipoModel> r = bTipo.GetAllActive(c);
            return Ok(r);
        }

    }
}
