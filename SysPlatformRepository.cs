using MES.Net.Infrastructure.Data;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace MES.Net.Infrastructure.Repository.Table
{
    public class SysPlatformRepository : BaseRepository
    {
        // 採用 Singleton 模式，因不使用 DI，透過此方式提供全局訪問點
        private static readonly Lazy<SysPlatformRepository> _instance = new Lazy<SysPlatformRepository>(() => new SysPlatformRepository());
        public static SysPlatformRepository Instance => _instance.Value;

        public async Task<int> UpdateMesLoginAuth(string userId)
        {
            string sql = @"update SYS_PLATFORM 
set LOGIN_AUTH = 'Y', UPDATEUSERID = 'MES.Net', UPDATETIME = to_char(sysdate, 'yyyymmdd hh24miss')||'000'
where SYSTEMNAME = :sys and USERID = :userId";
            int result = await ExecuteAsync(sql, new { sys = "MES", userId });
            return result;
        }
        public async Task<bool> CheckExists(string userId)
        {
            string sql = @"select 1 from SYS_PLATFORM
where systemname = :sys
and userid = :userId
and userid in (select empno from tbl_mxic_emp)
and deleteflag = 'N'";
            IEnumerable<dynamic> sqlResult = await QueryAsync(sql, new { sys = "MES", userId });
            return sqlResult.Any();
        }

        public async Task<int?> GetPasswordRemainingDaysAsync(string userName)
        {
            string sql = @"select agingperiod - (to_date(to_char(sysdate, 'yyyymmdd'), 'yyyymmdd') - to_date(lastpasswordchange, 'yyyymmdd')) as REMAINING_DAYS
        from fwuserprofile
        where username = :userName";
        
            IEnumerable<dynamic> sqlResult = await QueryAsync(sql, new { userName });
            var row = sqlResult?.FirstOrDefault();
        
            if (row != null && row.REMAINING_DAYS != null)
            {
                return Convert.ToInt32(row.REMAINING_DAYS);
            }
        
            return null;
        }
    }
}
