using CAT.NET.DTOs;
using Dapper;
using Oracle.ManagedDataAccess.Client;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Threading.Tasks;

namespace CAT.Net.Repository.CustomTable
{
    public class FviCfgValueRepository
    {
        private readonly IDbConnection _dbConnection;
        private static readonly string _connString = ConfigurationManager.ConnectionStrings["MESDB"]?.ConnectionString;

        public FviCfgValueRepository()
        {
            _dbConnection = new OracleConnection(_connString);
        }

        public IDbConnection CreateConnection()
        {
            return new OracleConnection(_connString);
        }

        // 依 Stage 取得 EqType2 清單 (對應原 VB6 GetEqType2)
        public async Task<IEnumerable<string>> GetEqType2Async(string stage)
        {
            var sql = @"
                SELECT FEPM.VALDATA
                FROM FWSITEMODEL FSM,
                     FWFLATSITEMODELNODE FFSM1,
                     FWFLATSITEMODELNODE FFSM2,
                     FWFLATSITEMODELNODE FFSM3,
                     FWFLATSITEMODELNODE FFSM4,
                     FWFLATSITEMODELNODE FFSM5,
                     FWEQPEQUIPMENT FE,
                     FWEQPCURRENTSTATE_PN2M FEPM,
                     FWEQPGROUP_N2M FEGN,
                     FWEQPGROUP FEG
                WHERE FSM.REVSTATE = 'Active'
                  AND FSM.SYSID = FFSM1.SITEMODELID
                  AND FSM.SYSID = FFSM2.SITEMODELID
                  AND FSM.SYSID = FFSM3.SITEMODELID
                  AND FSM.SYSID = FFSM4.SITEMODELID
                  AND FSM.SYSID = FFSM5.SITEMODELID
                  AND FFSM1.CHILDNAME = FFSM2.PARENTNAME(+)
                  AND FFSM2.CHILDNAME = FFSM3.PARENTNAME(+)
                  AND FFSM3.CHILDNAME = FFSM4.PARENTNAME(+)
                  AND FFSM4.CHILDNAME = FFSM5.PARENTNAME(+)
                  AND FFSM5.CHILDNAME = FE.NAME(+)
                  AND FE.CURRENTSTATE = FEPM.FROMID
                  AND FEPM.KEYDATA = 'EqType2'
                  AND FE.SYSID = FEGN.TOID(+)
                  AND FEGN.LINKNAME(+) = 'equipments'
                  AND FEGN.FROMID = FEG.SYSID(+)
                  AND FFSM2.CHILDNAME = :Stage
                  AND FFSM5.EQPTYPE NOT LIKE '%HANDLER%'
                  AND FFSM5.EQPTYPE NOT LIKE '%TESTER%'
                  AND FFSM5.EQPTYPE NOT LIKE '%PROBER%'
                GROUP BY FEPM.VALDATA, FFSM2.CHILDNAME
                ORDER BY FEPM.VALDATA";

            return await _dbConnection.QueryAsync<string>(sql, new { Stage = stage });
        }

        // 依 EqType2 取得 EqId 清單 (對應原 VB6 GetEqIds)
        public async Task<IEnumerable<string>> GetEqIdsAsync(string eqType2)
        {
            var sql = @"
                SELECT DISTINCT A.EQUIPMENTNAME
                FROM FWEQPCURRENTSTATE A, FWEQPCURRENTSTATE_PN2M B
                WHERE A.SYSID = B.FROMID
                  AND A.ACTIVEVERSION >= 0
                  AND B.KEYDATA = 'EqType2'
                  AND B.LINKNAME = 'attributes'
                  AND B.VALDATA = :EqType2
                ORDER BY A.EQUIPMENTNAME";

            return await _dbConnection.QueryAsync<string>(sql, new { EqType2 = eqType2 });
        }

        // 找出存在於 TBL_FVI_CONFI_LINK 但尚未寫入 TBL_FVI_CONFI_VALUE 的 ConfiName (對應原 VB6 GetCfgList)
        public async Task<IEnumerable<string>> GetMissingCfgNamesAsync(
            IDbConnection conn,
            IDbTransaction trans,
            string stage,
            string eqType2,
            string eqId)
        {
            var sql = @"
                SELECT C.CONFINAME
                FROM TBL_FVI_CONFI_LINK C
                WHERE C.STAGE = :Stage
                  AND C.EQTYPE2 = :EqType2
                  AND C.DELETEFLAG = 'N'
                MINUS
                SELECT A.CONFINAME
                FROM TBL_FVI_CONFI_VALUE A
                INNER JOIN TBL_FVI_CONFI_LINK B
                    ON B.STAGE = A.STAGE
                   AND B.EQTYPE2 = A.EQTYPE2
                   AND B.CONFINAME = A.CONFINAME
                   AND B.DELETEFLAG = 'N'
                WHERE A.STAGE = :Stage
                  AND A.EQTYPE2 = :EqType2
                  AND A.EQID = :EqId
                  AND A.DELETEFLAG = 'N'";

            return await conn.QueryAsync<string>(sql, new { Stage = stage, EqType2 = eqType2, EqId = eqId }, trans);
        }

        // 補齊尚未存在的 ConfiName (對應原 VB6 InsertCfgName)
        public async Task InsertMissingCfgNameAsync(
            IDbConnection conn,
            IDbTransaction trans,
            string stage,
            string eqType2,
            string eqId,
            string confiName,
            string userId)
        {
            var sql = @"
                INSERT INTO TBL_FVI_CONFI_VALUE (
                    STAGE,
                    EQTYPE2,
                    EQID,
                    CONFINAME,
                    CREATETIME,
                    CREATEUSERID,
                    DELETEFLAG
                ) VALUES (
                    :Stage,
                    :EqType2,
                    :EqId,
                    :ConfiName,
                    TO_CHAR(SYSDATE, 'YYYYMMDD HH24MISS') || '000',
                    :CreateUser,
                    'N'
                )";

            await conn.ExecuteAsync(sql, new
            {
                Stage = stage,
                EqType2 = eqType2,
                EqId = eqId,
                ConfiName = confiName,
                CreateUser = userId
            }, trans);
        }

        // 取得機台設定值清單 (對應原 VB6 GetCfgValue)
        public async Task<IEnumerable<FviCfgValueItemDto>> GetCfgValuesAsync(
            IDbConnection conn,
            IDbTransaction trans,
            string stage,
            string eqType2,
            string eqId)
        {
            var sql = @"
                SELECT A.CONFINAME                              AS ConfiName,
                       A.CONFIVALUE                             AS ConfiValue,
                       A.CONFIVALUE                             AS OriginalValue,
                       NVL(TRIM(A.UPDATEUSERID), A.CREATEUSERID) AS UpdateUser,
                       NVL(TRIM(A.UPDATETIME), A.CREATETIME)     AS UpdateTime
                FROM TBL_FVI_CONFI_VALUE A
                INNER JOIN TBL_FVI_CONFI_LINK B
                    ON B.STAGE = A.STAGE
                   AND B.EQTYPE2 = A.EQTYPE2
                   AND B.CONFINAME = A.CONFINAME
                   AND B.DELETEFLAG = 'N'
                WHERE A.STAGE = :Stage
                  AND A.EQTYPE2 = :EqType2
                  AND A.EQID = :EqId
                  AND A.DELETEFLAG = 'N'
                ORDER BY A.CONFINAME";

            return await conn.QueryAsync<FviCfgValueItemDto>(sql, new { Stage = stage, EqType2 = eqType2, EqId = eqId }, trans);
        }

        // 更新異動的 ConfiValue (對應原 VB6 UpdateTblFviConfiValue)
        public async Task UpdateCfgValueAsync(
            IDbConnection conn,
            IDbTransaction trans,
            string stage,
            string eqType2,
            string eqId,
            string confiName,
            string confiValue,
            string userId)
        {
            var sql = @"
                UPDATE TBL_FVI_CONFI_VALUE
                SET CONFIVALUE = :ConfiValue,
                    UPDATETIME = TO_CHAR(SYSDATE, 'YYYYMMDD HH24MISS') || '000',
                    UPDATEUSERID = :UpdateUser
                WHERE STAGE = :Stage
                  AND EQTYPE2 = :EqType2
                  AND EQID = :EqId
                  AND CONFINAME = :ConfiName
                  AND DELETEFLAG = 'N'";

            await conn.ExecuteAsync(sql, new
            {
                Stage = stage,
                EqType2 = eqType2,
                EqId = eqId,
                ConfiName = confiName,
                ConfiValue = confiValue ?? string.Empty,
                UpdateUser = userId
            }, trans);
        }
    }
}
