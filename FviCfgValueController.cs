using CAT.Net.Services.CustomTable;
using CAT.NET.DTOs;
using System;
using System.Threading.Tasks;
using System.Web.Http;

namespace CAT.Net.Controllers.CustomTable
{
    [RoutePrefix("api/FviCfgValue")]
    public class FviCfgValueController : ApiController
    {
        private readonly FviCfgValueService _service;

        public FviCfgValueController()
        {
            _service = new FviCfgValueService();
        }

        public FviCfgValueController(FviCfgValueService service)
        {
            _service = service;
        }

        [HttpPost, Route("EqType2")]
        public async Task<IHttpActionResult> GetEqType2([FromBody] FviCfgValueQueryRequest req)
        {
            try
            {
                var result = await _service.GetEqType2Async(req?.Stage);
                return Ok(new { success = true, data = result });
            }
            catch (Exception ex)
            {
                return Ok(new { success = false, message = ex.Message });
            }
        }

        [HttpPost, Route("EqIds")]
        public async Task<IHttpActionResult> GetEqIds([FromBody] FviCfgValueQueryRequest req)
        {
            try
            {
                var result = await _service.GetEqIdsAsync(req?.EqType2);
                return Ok(new { success = true, data = result });
            }
            catch (Exception ex)
            {
                return Ok(new { success = false, message = ex.Message });
            }
        }

        [HttpPost, Route("List")]
        public async Task<IHttpActionResult> GetList([FromBody] FviCfgValueQueryRequest req)
        {
            try
            {
                var result = await _service.GetCfgValuesAsync(req);
                return Ok(new { success = true, data = result });
            }
            catch (Exception ex)
            {
                return Ok(new { success = false, message = ex.Message });
            }
        }

        [HttpPost, Route("Save")]
        public async Task<IHttpActionResult> Save([FromBody] FviCfgValueUpdateRequest req)
        {
            try
            {
                int count = await _service.UpdateCfgValuesAsync(req);
                return Ok(new { success = true, message = count > 0 ? $"成功更新 {count} 筆資料。" : "資料無異動。" });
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
