using Dapper;
using Oracle.ManagedDataAccess.Client;
using System.Collections.Generic;
using System.Data;
using System.Threading.Tasks;
using MES.Models.Dto.FviAllCfg;

namespace MES.Repositories
{
    public class FviAllCfgRepository
    {
        private readonly string _connectionString;

        public FviAllCfgRepository(string connectionString)
        {
            _connectionString = connectionString;
        }

        public IDbConnection CreateConnection()
        {
            return new OracleConnection(_connectionString);
        }

        // 查詢指定 Stage 的設定清單 (對應原 VB6 GetCfgList)
        public async Task<IEnumerable<FviCfgItemDto>> GetCfgListAsync(string stage)
        {
            using (IDbConnection conn = new OracleConnection(_connectionString))
            {
                var sql = @"
                    SELECT UPPER(CONFI_NAME) AS ConfiName,
                           CONFI_DESC        AS ConfiDesc,
                           CREATEUSERID      AS CreateUser,
                           CREATETIME        AS CreateTime
                    FROM TBL_FVI_CONFI_LIST
                    WHERE STAGE = :Stage
                      AND DELETEFLAG = 'N'
                    ORDER BY CREATETIME";

                return await conn.QueryAsync<FviCfgItemDto>(sql, new { Stage = stage });
            }
        }

        // 新增設定 (對應原 VB6 InsertTblFviConfiList)
        public async Task InsertCfgAsync(
            IDbConnection conn,
            IDbTransaction trans,
            string stage,
            FviCfgItemDto item,
            string userId)
        {
            var sql = @"
                INSERT INTO TBL_FVI_CONFI_LIST (
                    STAGE,
                    CONFI_NAME,
                    CONFI_DESC,
                    CREATEUSERID,
                    CREATETIME,
                    DELETEFLAG
                ) VALUES (
                    :Stage,
                    :ConfiName,
                    :ConfiDesc,
                    :CreateUser,
                    TO_CHAR(SYSDATE, 'yyyymmdd hh24miss') || '000',
                    'N'
                )";

            await conn.ExecuteAsync(sql, new
            {
                Stage = stage,
                ConfiName = item.ConfiName,
                ConfiDesc = item.ConfiDesc ?? string.Empty,
                CreateUser = userId
            }, trans);
        }

        // 刪除設定：保留原 VB6 先 Update DELETEFLAG='Y' 再 Delete 的流程
        public async Task DeleteCfgAsync(
            IDbConnection conn,
            IDbTransaction trans,
            string stage,
            FviCfgItemDto item)
        {
            var param = new
            {
                Stage = stage,
                ConfiName = item.ConfiName?.ToUpper(),
                CreateUser = item.CreateUser,
                CreateTime = item.CreateTime
            };

            var updateSql = @"
                UPDATE TBL_FVI_CONFI_LIST
                SET DELETEFLAG = 'Y'
                WHERE STAGE = :Stage
                  AND UPPER(CONFI_NAME) = :ConfiName
                  AND CREATEUSERID = :CreateUser
                  AND CREATETIME = :CreateTime
                  AND DELETEFLAG = 'N'";

            await conn.ExecuteAsync(updateSql, param, trans);

            var deleteSql = @"
                DELETE FROM TBL_FVI_CONFI_LIST
                WHERE STAGE = :Stage
                  AND UPPER(CONFI_NAME) = :ConfiName
                  AND CREATEUSERID = :CreateUser
                  AND CREATETIME = :CreateTime
                  AND DELETEFLAG = 'Y'";

            await conn.ExecuteAsync(deleteSql, param, trans);
        }
    }
}
