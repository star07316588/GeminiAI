using CAT.NET.DTOs;
using Dapper;
using Oracle.ManagedDataAccess.Client;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;

namespace CAT.Net.Repository.CustomTable
{
    public class CustomerRestrictionsQueryRepository
    {
        private readonly IDbConnection _dbConnection;
        private static readonly string _connString = ConfigurationManager.ConnectionStrings["MESDB"]?.ConnectionString;
        private static readonly Regex _safeIdentifier = new Regex(@"^[A-Za-z0-9_]+$", RegexOptions.Compiled);

        public CustomerRestrictionsQueryRepository()
        {
            _dbConnection = new OracleConnection(_connString);
        }

        public IDbConnection CreateConnection()
        {
            return new OracleConnection(_connString);
        }

        // 取得下拉選單資料 (對應原 VB6 InitSpdCriteria)
        public async Task<CustomerRestrictionsInitDto> GetInitDataAsync()
        {
            var descSql = @"
                SELECT DISTINCT RESTRICTIONS_DESC
                FROM TBL_CUSTOMER_RESTRICTIONS_SUM
                WHERE DELETEFLAG = 'N'
                ORDER BY RESTRICTIONS_DESC";

            var resSql = @"
                SELECT DISTINCT SETUP_RESOUCE
                FROM TBL_CUSTOMER_RESTRICTIONS_SUM
                WHERE DELETEFLAG = 'N'
                ORDER BY SETUP_RESOUCE";

            var descs = await _dbConnection.QueryAsync<string>(descSql);
            var resources = await _dbConnection.QueryAsync<string>(resSql);

            return new CustomerRestrictionsInitDto
            {
                RestrictionsDescs = descs,
                SetupResources = resources
            };
        }

        // 查詢摘要清單 (IPN 為空時使用)
        public async Task<IEnumerable<RestrictionSumRawDto>> GetRestrictionSummaryAsync(string restDesc, string setupResource, bool includeMappingTable)
        {
            var sql = new StringBuilder();
            var p = new DynamicParameters();

            sql.Append(@"
                SELECT DISTINCT
                       a.RESTRICTIONS_DESC              AS RestrictionsDesc,
                       a.SETUP_RESOUCE                  AS SetupResource,
                       a.PARAMETER_MAINTAIN_LOCATION    AS MaintainLocation,
                       a.PARAMETER_SETUP_TABLE          AS ParameterSetupTable,
                       a.RESTRICTIONS_PROCESS           AS RestrictionsProcess,
                       a.OWNER                          AS Owner");

            if (includeMappingTable)
            {
                sql.Append(", c.MAPPING_TABLE AS MappingTable ");
            }

            sql.Append(@"
                FROM TBL_CUSTOMER_RESTRICTIONS_SUM a
                LEFT JOIN TBL_CUSTOMER_RESTRICTIONS b
                    ON UPPER(a.PARAMETER_SETUP_TABLE) = UPPER(b.TABLE_NAME)");

            if (includeMappingTable)
            {
                sql.Append(@"
                LEFT JOIN TBL_PROD_RESTRICTIONS_MAPPING c
                    ON UPPER(a.RESTRICTIONS_DESC) = UPPER(c.RESTRICTIONS_DESC)
                   AND UPPER(a.PARAMETER_SETUP_TABLE) = UPPER(c.PARAMETER_SETUP_TABLE)");
            }

            sql.Append(" WHERE a.DELETEFLAG = 'N' ");

            if (!string.IsNullOrWhiteSpace(restDesc) && !string.Equals(restDesc, "ALL", StringComparison.OrdinalIgnoreCase))
            {
                sql.Append(" AND a.RESTRICTIONS_DESC = :RestDesc ");
                p.Add("RestDesc", restDesc.Trim());
            }

            if (!string.IsNullOrWhiteSpace(setupResource) && !string.Equals(setupResource, "ALL", StringComparison.OrdinalIgnoreCase))
            {
                sql.Append(" AND a.SETUP_RESOUCE = :SetupResource ");
                p.Add("SetupResource", setupResource.Trim());
            }

            return await _dbConnection.QueryAsync<RestrictionSumRawDto>(sql.ToString(), p);
        }

        // 計算符合條件的 IPN 數量 (防呆 > 1000 筆)
        public async Task<int> CountIpnMasterAsync(string ipnPattern)
        {
            var sql = @"
                SELECT COUNT(1)
                FROM TBL_IPN_MASTER
                WHERE DELETE_FLAG = 'N'
                  AND IPN LIKE :IpnPattern";

            return await _dbConnection.ExecuteScalarAsync<int>(sql, new { IpnPattern = ipnPattern });
        }

        // 撈取符合條件的 IPN Master 資料 (轉為不分大小寫 Dictionary 供動態欄位取值)
        public async Task<List<Dictionary<string, object>>> GetIpnMasterRowsAsync(string ipnPattern)
        {
            var sql = @"
                SELECT *
                FROM TBL_IPN_MASTER
                WHERE DELETE_FLAG = 'N'
                  AND IPN LIKE :IpnPattern";

            var rows = await _dbConnection.QueryAsync(sql, new { IpnPattern = ipnPattern });
            return rows.Select(r => new Dictionary<string, object>((IDictionary<string, object>)r, StringComparer.OrdinalIgnoreCase)).ToList();
        }

        // 取得單一 IPN 的指定欄位組合值 (對應 Detail 查詢)
        public async Task<Dictionary<string, object>> GetSingleIpnMasterRowAsync(string ipn)
        {
            var sql = @"
                SELECT *
                FROM TBL_IPN_MASTER
                WHERE DELETE_FLAG = 'N'
                  AND IPN = :Ipn";

            var row = await _dbConnection.QueryFirstOrDefaultAsync(sql, new { Ipn = ipn });
            if (row == null) return null;
            return new Dictionary<string, object>((IDictionary<string, object>)row, StringComparer.OrdinalIgnoreCase);
        }

        // 查詢 Mapping 規則 (對應 TBL_PROD_RESTRICTIONS_MAPPING)
        public async Task<IEnumerable<RestrictionMappingRuleDto>> GetMappingRulesAsync(string restDesc, string setupTable, string mappingTable = null)
        {
            var sql = new StringBuilder(@"
                SELECT PARAMETER_SETUP_TABLE        AS ParameterSetupTable,
                       PARAMETER_SETUP_COL_1_NAME   AS Col1Name,
                       PARAMETER_SETUP_COL_1_VALUE  AS Col1Value,
                       PARAMETER_SETUP_COL_2_NAME   AS Col2Name,
                       PARAMETER_SETUP_COL_2_VALUE  AS Col2Value,
                       MAPPING_TABLE                AS MappingTable,
                       MAPPING_COLUMN               AS MappingColumn,
                       COMPARE_CRITERIA             AS CompareCriteria
                FROM TBL_PROD_RESTRICTIONS_MAPPING
                WHERE DELETEFLAG = 'N'
                  AND UPPER(RESTRICTIONS_DESC) = UPPER(:RestDesc)
                  AND UPPER(PARAMETER_SETUP_TABLE) = UPPER(:SetupTable)");

            var p = new DynamicParameters();
            p.Add("RestDesc", restDesc);
            p.Add("SetupTable", setupTable);

            if (!string.IsNullOrWhiteSpace(mappingTable))
            {
                sql.Append(" AND UPPER(MAPPING_TABLE) = UPPER(:MappingTable) ");
                p.Add("MappingTable", mappingTable);
            }

            return await _dbConnection.QueryAsync<RestrictionMappingRuleDto>(sql.ToString(), p);
        }

        // 動態查詢參數表筆數 (判斷是否有客戶生產限制 Y/N)
        public async Task<int> CountDynamicRestrictionAsync(string tableName, string whereClause, DynamicParameters parameters)
        {
            ValidateIdentifier(tableName);
            var sql = $"SELECT COUNT(1) FROM {tableName} WHERE DELETEFLAG = 'N' {whereClause}";
            return await _dbConnection.ExecuteScalarAsync<int>(sql, parameters);
        }

        // 動態查詢參數表明細 (對應原 VB6 frmConfirmList)
        public async Task<List<Dictionary<string, object>>> QueryDynamicRestrictionRowsAsync(string tableName, string whereClause, DynamicParameters parameters)
        {
            ValidateIdentifier(tableName);
            var sql = $"SELECT * FROM {tableName} WHERE DELETEFLAG = 'N' {whereClause}";
            var rows = await _dbConnection.QueryAsync(sql, parameters);
            return rows.Select(r => new Dictionary<string, object>((IDictionary<string, object>)r, StringComparer.OrdinalIgnoreCase)).ToList();
        }

        public static void ValidateIdentifier(string name)
        {
            if (string.IsNullOrWhiteSpace(name) || !_safeIdentifier.IsMatch(name.Trim()))
                throw new ArgumentException($"不合法的資料表或欄位名稱: {name}");
        }
    }
}
