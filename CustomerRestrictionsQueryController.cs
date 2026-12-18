using CAT.Net.Services.CustomTable;
using CAT.NET.DTOs;
using System;
using System.Threading.Tasks;
using System.Web.Http;

namespace CAT.Net.Controllers.CustomTable
{
    [RoutePrefix("api/CustomerRestrictionsQuery")]
    public class CustomerRestrictionsQueryController : ApiController
    {
        private readonly CustomerRestrictionsQueryService _service;

        public CustomerRestrictionsQueryController()
        {
            _service = new CustomerRestrictionsQueryService();
        }

        public CustomerRestrictionsQueryController(CustomerRestrictionsQueryService service)
        {
            _service = service;
        }

        [HttpPost, Route("InitData")]
        public async Task<IHttpActionResult> GetInitData()
        {
            try
            {
                var result = await _service.GetInitDataAsync();
                return Ok(new { success = true, data = result });
            }
            catch (Exception ex)
            {
                return Ok(new { success = false, message = ex.Message });
            }
        }

        [HttpPost, Route("Query")]
        public async Task<IHttpActionResult> Query([FromBody] CustomerRestrictionsQueryRequest req)
        {
            try
            {
                var result = await _service.QueryAsync(req);
                return Ok(new { success = true, data = result });
            }
            catch (Exception ex)
            {
                return Ok(new { success = false, message = ex.Message });
            }
        }

        [HttpPost, Route("Detail")]
        public async Task<IHttpActionResult> GetDetail([FromBody] CustomerRestrictionDetailRequest req)
        {
            try
            {
                var result = await _service.GetDetailAsync(req);
                return Ok(new { success = true, data = result });
            }
            catch (ArgumentException ex)
            {
                return Ok(new { success = false, message = ex.Message });
            }
            catch (Exception ex)
            {
                return Ok(new { success = false, message = ex.Message });
            }
        }
    }
}
