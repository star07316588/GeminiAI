using CAT.NET.DTOs;
using Oracle.ManagedDataAccess.Client;
using System.Collections.Generic;
using System.Data;
using System.Threading.Tasks;
using Dapper;
using System.Configuration;

namespace CAT.Net.Repository.CustomTable
{
    public class FviAllCfgRepository
    {
        private readonly string _connectionString;

        private readonly IDbConnection _dbConnection;
        private static readonly string _connString = ConfigurationManager.ConnectionStrings["MESDB"]?.ConnectionString;
        public FviAllCfgRepository()
        {
            _dbConnection = new OracleConnection(_connString);
        }

        public IDbConnection CreateConnection()
        {
            return new OracleConnection(_connString);
        }

        // 查詢指定 Stage 的設定清單 (對應原 VB6 GetCfgList)
        public async Task<IEnumerable<FviCfgItemDto>> GetCfgListAsync(string stage)
        {
            var sql = @"
                SELECT UPPER(CONFINAME) AS ConfiName,
                        CONFIDESC        AS ConfiDesc,
                        CREATEUSERID      AS CreateUser,
                        CREATETIME        AS CreateTime
                FROM TBL_FVI_CONFI_LIST
                WHERE STAGE = :Stage
                    AND DELETEFLAG = 'N'
                ORDER BY CREATETIME";

            return await _dbConnection.QueryAsync<FviCfgItemDto>(sql, new { Stage = stage });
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
                    CONFINAME,
                    CONFIDESC,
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
                  AND UPPER(CONFINAME) = :ConfiName
                  AND DELETEFLAG = 'N'";

            if (!string.IsNullOrEmpty(param.CreateUser))
            {
                updateSql += "AND CREATEUSERID = :CreateUser";
            }

            if (!string.IsNullOrEmpty(param.CreateTime))
            {
                updateSql += "AND CREATETIME = :CreateTime";
            }

            int i = await conn.ExecuteAsync(updateSql, param, trans);

            var deleteSql = @"
                DELETE FROM TBL_FVI_CONFI_LIST
                WHERE STAGE = :Stage
                  AND UPPER(CONFINAME) = :ConfiName
                  AND DELETEFLAG = 'Y'";

            if (!string.IsNullOrEmpty(param.CreateUser))
            {
                deleteSql += "AND CREATEUSERID = :CreateUser";
            }

            if (!string.IsNullOrEmpty(param.CreateTime))
            {
                deleteSql += "AND CREATETIME = :CreateTime";
            }

            int j = await conn.ExecuteAsync(deleteSql, param, trans);
        }
    }
}
