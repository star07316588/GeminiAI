using MES.Net.Domain.Entities;
using MES.Net.Infrastructure.Logging;
using MES.Net.Infrastructure.ExternalServices;
using System;
using System.Linq;
using System.Threading.Tasks;
using MES.Net.Infrastructure.Repository.Table;
using System.Text.RegularExpressions;

namespace MES.Net.Application.Services
{
    public class AuthService
    {
        /// <summary>
        /// 非同步執行登入驗證，並針對 1: Server Error 進行密碼過期判斷補足
        /// </summary>
        /// <param name="userName">帳號</param>
        /// <param name="password">密碼</param>
        /// <param name="clientType">Web/VB6</param>
        /// <returns></returns>
        public async Task<FwUser> LoginAsync(string userName, string password, string device, string clientType = null)
        {
            try
            {
                if (clientType == null || !clientType.ToUpper().StartsWith("AUTO"))
                {
                    if (await SysPlatformRepository.Instance.CheckExists(userName) == false)
                    {
                        throw new Exception("LOGIN_FAILED");
                    }
                }
                FwUser user = await OprServiceWrapper.Instance.LoginAsync(userName, password, device, clientType);
                return user;
            }
            catch (Exception ex)
            {
                // 因為所有無法登入問題 (userName 不存在，密碼錯誤，使用者非 Active，密碼過期) 都只會回傳 1:Server Error ，FW蠢斃了
                // 若是密碼過期問題，需提示
                // 2. 判斷是否為特定的 1: Server Error
                if (ex.Message.Contains("1:Server Error"))
                {
                    // 呼叫輔助方法檢查是否為密碼過期
                    if (await OprServiceWrapper.Instance.CheckIfPasswordExpired(userName))
                    {
                        throw new Exception("PASSWORD_EXPIRED"); // 拋出特定代碼供 Controller 識別
                    }
                    throw new Exception("LOGIN_FAILED"); // 一般登入失敗
                }
                throw;
            }
        }

        /// <summary>
        /// 登出
        /// </summary>
        /// <param name="loginId">SYSID</param>
        public async Task LogoutAsync(string loginId)
        {
            await OprServiceWrapper.Instance.LogoutAsync(loginId);
        }
        /// <summary>
        /// 更改密碼
        /// </summary>
        /// <param name="userName">帳號</param>
        /// <param name="oldPassword">舊密碼</param>
        /// <param name="newPassword">新密碼</param>
        public async Task ChangePasswordAsync(string userName, string oldPassword, string newPassword)
        {
            const string msg = @"<ol>密碼設定長度應為8碼(含8碼)以上，且包含數字、英文字母大、小寫與特殊字元任選3種之組合。 
<li> 包含小寫字母 [a-z]
<li> 包含大小字母 [A-Z]
<li> 包含數字 [0-9]
<li> 包含特殊字元(!,@,#,$,%,&,*)</ol><br>
<ol>Passwords must be at least 8 characters in length and contain at least 3 of the following 4 types of characters: 
<li> lower case letters (i.e. a-z)
<li> upper case letters (i.e. A-Z)
<li> numbers (i.e. 0-9)
<li> special characters (e.g. !@#$&*)</ol>";

            if (string.IsNullOrEmpty(newPassword) || newPassword.Length < 8)
                throw new FormatException(msg);

            int count = 0;
            if (Regex.IsMatch(newPassword, "[a-z]"))
                count++;
            if (Regex.IsMatch(newPassword, "[A-Z]"))
                count++;
            if (Regex.IsMatch(newPassword, "[0-9]"))
                count++;
            if (Regex.IsMatch(newPassword, @"[!@#$%&*]"))
                count++;
            if (count < 3)
                throw new FormatException(msg);

            await OprServiceWrapper.Instance.ChangePasswordAsync(userName, oldPassword, newPassword);
            _ = SysPlatformRepository.Instance.UpdateMesLoginAuth(userName);
        }
        /// <summary>
        /// 取得單一使用者詳細資訊
        /// </summary>
        public async Task<FwUser> GetUserAsync(string userName)
        {
            return await OprServiceWrapper.Instance.GetUserAsync(userName);
        }
        /// <summary>
        /// 取得多使用者詳細資訊
        /// </summary>
        public async Task<FwUser[]> GetUserAsync(string[] userNames)
        {
            return await OprServiceWrapper.Instance.GetUserAsync(userNames);
        }
        /// <summary>
        /// 檢查密碼是否即將到期 (小於 30 天)，若即將到期則回傳提醒訊息
        /// </summary>
        public async Task<string> GetPasswordExpiryWarningAsync(string userName)
        {
            int? remainingDays = await SysPlatformRepository.Instance.GetPasswordRemainingDaysAsync(userName);
        
            if (remainingDays.HasValue && remainingDays.Value < 30)
            {
                return $"您的密碼有效期限將於 {remainingDays.Value} 天後到期, 請變更您的密碼, 否則將無法使用本系統(請至MES File/Change Password執行)\n" +
                       $"Your password will be expired after {remainingDays.Value} days, Pls change your password in (MES File/Change Password function), or You can't use this system.";
            }
        
            return null;
        }
    }
}
