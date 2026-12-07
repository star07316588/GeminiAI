using Microsoft.AspNetCore.Mvc;
using System;
using System.Threading.Tasks;
using MES.Models.Dto.FviAllCfg;
using MES.Services;

namespace MES.Controllers.API
{
    [Route("api/[controller]")]
    [ApiController]
    public class FviAllCfgController : ControllerBase
    {
        private readonly FviAllCfgService _service;

        public FviAllCfgController(FviAllCfgService service)
        {
            _service = service;
        }

        [HttpGet("List")]
        public async Task<IActionResult> GetList([FromQuery] string stage)
        {
            try
            {
                var result = await _service.GetCfgListAsync(stage);
                return Ok(new { success = true, data = result });
            }
            catch (Exception ex)
            {
                return StatusCode(500, new { success = false, message = ex.Message });
            }
        }

        [HttpPost("Save")]
        public async Task<IActionResult> Save([FromBody] FviCfgSaveRequest req)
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
                return StatusCode(500, new { success = false, message = ex.Message });
            }
        }

        [HttpPost("Delete")]
        public async Task<IActionResult> Delete([FromBody] FviCfgDeleteRequest req)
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
                return StatusCode(500, new { success = false, message = ex.Message });
            }
        }
    }
}
