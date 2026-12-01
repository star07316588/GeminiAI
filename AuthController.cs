using System;
using System.Threading.Tasks;
using System.Web;
using System.Linq;
using System.Web.Http;
using MES.Net.Application.Services;
using MES.Net.Infrastructure.Data;
using MES.Net.Shared.DTOs;
using MES.Net.Web.Extensions;
using MES.Net.Web.Filters;
using MES.Net.Web.ViewModels;
using MES.Net.Infrastructure.Logging;
using System.Collections.Generic;

namespace MES.Net.Web.Controllers
{
    [RoutePrefix("api/auth")]
    public class AuthController : ApiController
    {
        private readonly AuthService _authService = new AuthService();

        /// <summary>
        /// 登入
        /// </summary>
        /// <param name="model"></param>
        /// <returns></returns>
        [HttpPost, Route("login"), AllowAnonymous]
        public async Task<IHttpActionResult> Login([FromBody] LoginViewModel model)
        {
            try
            {
                var user = await _authService.LoginAsync(model.UserName, model.Password, model.Device, model.ClientType);
                string id = Request.GetHeaderValue("X-User-ID");
                string ip = Request.GetHeaderValue("X-Forwarded-For");
                if (string.IsNullOrEmpty(ip))
                {
                    ip = (string)Request.Properties["ClientIP"];
                }

                // 直接呼叫靜態 GenerateToken
                string token = JwtTokenService.GenerateToken(user);
                AppLogger.Info(this, $"User [{model.UserName} / {id}] login from {model.Device} / {model.ClientType} / {ip}");
                string hostName = System.Net.Dns.GetHostName();
                return Ok(new { success = true, token, user, hostName });
            }
            catch (Exception ex)
            {
                return Ok(new { success = false, message = ex.Message });
            }
        }

        /// <summary>
        /// 登出
        /// </summary>
        [HttpPost, Route("logout"), AuthorizeToken]
        public async Task<IHttpActionResult> Logout()
        {
            var info = Request.Properties["TokenInfo"] as TokenInfo;
            if (info != null) await _authService.LogoutAsync(info.LoginId);
            return Ok(new { success = true, message = "已登出" });
        }
        /// <summary>
        /// 更改密碼
        /// </summary>
        /// <param name="model"></param>
        /// <returns></returns>
        [HttpPost, Route("change-password")]
        public async Task<IHttpActionResult> ChangePassword([FromBody] Dictionary<string, string> data)
        {
            try
            {
                Dictionary<string, string> dict = new Dictionary<string, string>(data, StringComparer.OrdinalIgnoreCase);
                var user = await _authService.GetUserAsync(dict["userName"]);
                if (user == null)
                    return Ok(new { Success = false, Message = $" {dict["userName"]} Not exist <br> 帳號不存在" });
                await _authService.ChangePasswordAsync(dict["userName"], dict["oldPassword"], dict["newPassword"]);
                return Ok(new { Success = true, Message = "Password changed successfully <br>密碼修改成功" });
            }
            catch (Exception ex)
            {
                if (ex is FormatException)
                {
                    return Ok(new { Success = false, Message = ex.Message });
                }
                string json = Newtonsoft.Json.JsonConvert.SerializeObject(data);
                AppLogger.Warn(this, $"ChangePassword fail: {json}");
                AppLogger.Warn(this, ex.Message, ex);
                return Ok(new { Success = false, Message = "Password change failed <br> 密碼修改失敗" });
            }
        }
        /// <summary>
        /// 取得現在登入帳號資料
        /// </summary>
        /// <returns></returns>
        [HttpGet, Route("user"), AuthorizeToken]
        public async Task<IHttpActionResult> GetCurrentUser()
        {
            var info = Request.Properties["TokenInfo"] as TokenInfo;
            var user = await _authService.GetUserAsync(info.UserName);
            if (user == null) return NotFound();
            return Ok(new { success = true, data = user });
        }
        /// <summary>
        /// 依使用者名取得帳號資料
        /// </summary>
        /// <param name="name"></param>
        /// <returns></returns>
        [HttpGet, Route("users/{name}")]
        //[AuthorizeToken]
        public async Task<IHttpActionResult> GetUser(string name)
        {
            var user = await _authService.GetUserAsync(name);
            if (user == null) return NotFound();
            return Ok(new { success = true, data = user });
        }
        [HttpGet, Route("show_ip")]
        public IHttpActionResult ShowClientIP()
        {
            string message = $@"
                HttpContext.Current.Request.UserHostAddress : {HttpContext.Current?.Request?.UserHostAddress}
                HttpContext.Current.Request.ServerVariables[""HTTP_X_FORWARDED_FOR""] : {HttpContext.Current.Request.ServerVariables["HTTP_X_FORWARDED_FOR"]}
                ";
            return Ok(new
            {
                message
            });
        }
        [HttpGet, Route("get-host-name")]
        public IHttpActionResult GetHostName()
        {
            return Ok(new { success = true, message = "", host = System.Net.Dns.GetHostName() });
        }
#if DEBUG
        //測試用 /api/auth/test
        [HttpGet]
        public IHttpActionResult Test()
        {
            var x = Request;
            var ip1 = HttpContext.Current.Request.UserHostAddress;
            Console.WriteLine(ip1);

            var ip2 = HttpContext.Current.Request.ServerVariables["HTTP_X_FORWARDED_FOR"];
            Console.WriteLine(ip2);

            var ip3 = HttpContext.Current.Request.Headers["X-Forwarded-For"]; //X-Forwarded-For
            Console.WriteLine(ip3);

            var ip4 = HttpContext.Current.Request.ServerVariables["REMOTE_ADDR"];
            Console.WriteLine(ip4);


            AppLogger.Info(this, "xxx");


            // sql 使用參數，以:開始命名變數
            string sql = "select * from FWUSERPROFILE where username = :name";

            // 呼叫泛型函數指定類別(強型別)
            Domain.Entities.FwUser user = DbFactory.QueryDatabase<Domain.Entities.FwUser>(sql, new { name = "04666" })?.FirstOrDefault();
            Console.WriteLine(user.Nickname);
            Console.WriteLine(user.UserGroup);

            // 呼叫泛型函數不指定類別(弱型別)
            var user2 = DbFactory.QueryDatabase<dynamic>(sql, new { name = "04666" })?.FirstOrDefault();
            Console.WriteLine(user2.NICKNAME); // 如果沒有 NICKNAME 欄位，執行時才會出錯
            Console.WriteLine(user2.USERNAME);

            return Ok(new { success = true, data = "ok" });
        }
#endif
        [HttpPost, Route("login"), AllowAnonymous]
        public async Task<IHttpActionResult> Login([FromBody] LoginViewModel model)
        {
            try
            {
                var user = await _authService.LoginAsync(model.UserName, model.Password, model.Device, model.ClientType);
                
                // 檢查密碼是否即將到期
                string warningMessage = await _authService.GetPasswordExpiryWarningAsync(model.UserName);
        
                string id = Request.GetHeaderValue("X-User-ID");
                string ip = Request.GetHeaderValue("X-Forwarded-For");
                if (string.IsNullOrEmpty(ip))
                {
                    ip = (string)Request.Properties["ClientIP"];
                }
        
                // 直接呼叫靜態 GenerateToken
                string token = JwtTokenService.GenerateToken(user);
                AppLogger.Info(this, $"User [{model.UserName} / {id}] login from {model.Device} / {model.ClientType} / {ip}");
                string hostName = System.Net.Dns.GetHostName();
        
                return Ok(new { success = true, token, user, hostName, warningMessage });
            }
            catch (Exception ex)
            {
                return Ok(new { success = false, message = ex.Message });
            }
        }
    }
}
