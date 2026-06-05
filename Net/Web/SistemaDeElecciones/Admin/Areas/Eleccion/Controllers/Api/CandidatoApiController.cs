using Eleccion.Business.Eleccion;
using Eleccion.Business.Maestro;
using Eleccion.Implement.Api;
using Eleccion.Model.Eleccion;
using Eleccion.Utility.Global;
using Microsoft.AspNetCore.Mvc;

namespace Eleccion.Admin.Areas.Eleccion.Controllers.Api
{
    [Route("Eleccion/[controller]")]
    public class CandidatoApiController : BaseApiController
    {
        [HttpPost]
        [Route("[action]")]
        public IActionResult Insert([FromBody] CandidatoModel c)
        {
            CandidatoBusiness bCandidato = new();
            c.IDCANDIDATO = bCandidato.Insert(c);
            return Created(Request.Path, c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Update([FromBody] CandidatoModel c)
        {
            CandidatoBusiness bCandidato = new();
            bCandidato.Update(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult UpdateState([FromBody] CandidatoModel c)
        {
            CandidatoBusiness bCandidato = new();
            bCandidato.UpdateState(c);
            return Ok(c.GetBasicAttr());
        }

        [HttpPost]
        [Route("[action]")]
        public IActionResult Delete([FromBody] CandidatoModel c)
        {
            CandidatoBusiness bCandidato = new();
            bCandidato.Delete(c);
            return Ok(c);
        }


        [HttpGet]
        [Route("[action]")]
        public IActionResult GetAllActive([FromQuery] CandidatoModel c)
        {
            CandidatoBusiness bCandidato = new();
            IEnumerable<CandidatoModel> r = bCandidato.GetAllActive(c);
            return Ok(r);
        }
    }
}
