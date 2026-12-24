using CAT.Net.Services.CustomTable;
using CAT.NET.DTOs;
using MES.Net.Web.Filters;
using System;
using System.Threading.Tasks;
using System.Web.Http;

namespace CAT.Net.Controllers.CustomTable
{
    [RoutePrefix("api/SubsysAllCfg")]
    public class SubsysAllCfgController : ApiController
    {
        private readonly SubsysAllCfgService _service;

        public SubsysAllCfgController()
        {
            _service = new SubsysAllCfgService();
        }

        public SubsysAllCfgController(SubsysAllCfgService service)
        {
            _service = service;
        }

        [HttpPost, Route("List")]
        public async Task<IHttpActionResult> GetList([FromBody] SubsysCfgSaveRequest req)
        {
            try
            {
                var result = await _service.GetCfgListAsync(req?.Stage);
                return Ok(new { success = true, data = result });
            }
            catch (Exception ex)
            {
                return Ok(new { success = false, message = ex.Message });
            }
        }

        [HttpPost, Route("Save")]
        public async Task<IHttpActionResult> Save([FromBody] SubsysCfgSaveRequest req)
        {
            try
            {
                int count = await _service.SaveCfgListAsync(req);
                return Ok(new { success = true, message = $"成功儲存 {count} 筆資料。" });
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

        [HttpPost, Route("Delete"), AuthorizeToken]
        public async Task<IHttpActionResult> Delete([FromBody] SubsysCfgDeleteRequest req)
        {
            try
            {
                int count = await _service.DeleteCfgListAsync(req);
                return Ok(new { success = true, message = $"成功刪除 {count} 筆資料。" });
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
