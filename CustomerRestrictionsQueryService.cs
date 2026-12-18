using CAT.Net.Repository.CustomTable;
using CAT.NET.DTOs;
using Dapper;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace CAT.Net.Services.CustomTable
{
    public class CustomerRestrictionsQueryService
    {
        private readonly CustomerRestrictionsQueryRepository _repository;
        private const string IPN_MASTER_TABLE = "TBL_IPN_MASTER";

        public CustomerRestrictionsQueryService(CustomerRestrictionsQueryRepository repository)
        {
            _repository = repository;
        }

        public CustomerRestrictionsQueryService()
        {
            _repository = new CustomerRestrictionsQueryRepository();
        }

        public Task<CustomerRestrictionsInitDto> GetInitDataAsync()
        {
            return _repository.GetInitDataAsync();
        }

        // 主查詢 (對應原 VB6 cmdQuery_Click)
        public async Task<CustomerRestrictionsQueryResponse> QueryAsync(CustomerRestrictionsQueryRequest req)
        {
            var response = new CustomerRestrictionsQueryResponse();
            if (req?.CriteriaList == null || !req.CriteriaList.Any())
                return response;

            foreach (var criteria in req.CriteriaList)
            {
                string ipn = criteria.IPN?.Trim() ?? string.Empty;
                string restDesc = criteria.RestrictionsDesc?.Trim() ?? string.Empty;
                string setupRes = criteria.SetupResource?.Trim() ?? string.Empty;

                if (string.IsNullOrEmpty(restDesc) && string.IsNullOrEmpty(setupRes))
                    continue;

                // 情境 A：未輸入 IPN，直接列出符合的限制規則摘要
                if (string.IsNullOrEmpty(ipn))
                {
                    var sumList = await _repository.GetRestrictionSummaryAsync(restDesc, setupRes, includeMappingTable: false);
                    foreach (var s in sumList)
                    {
                        response.Items.Add(new CustomerRestrictionResultDto
                        {
                            IPN = "*",
                            RestrictionsDesc = s.RestrictionsDesc,
                            CustomLimit = string.Empty,
                            SetupResource = s.SetupResource,
                            MaintainLocation = s.MaintainLocation,
                            ParameterSetupTable = s.ParameterSetupTable,
                            RestrictionsProcess = s.RestrictionsProcess,
                            Owner = s.Owner,
                            CanEdit = !string.IsNullOrWhiteSpace(s.ParameterSetupTable),
                            CanQuery = false
                        });
                    }
                    continue;
                }

                // 情境 B：有輸入 IPN，先檢查 TBL_IPN_MASTER 筆數是否超過 1000
                string ipnPattern = ipn.Replace("*", "%");
                int ipnCount = await _repository.CountIpnMasterAsync(ipnPattern);
                if (ipnCount > 1000)
                {
                    response.Warnings.Add($"IPN:{ipn} 資料超過1000個IPN,請增加過濾條件!");
                    continue;
                }

                if (ipnCount == 0) continue;

                var ipnRows = await _repository.GetIpnMasterRowsAsync(ipnPattern);
                var sumWithMapList = await _repository.GetRestrictionSummaryAsync(restDesc, setupRes, includeMappingTable: true);

                foreach (var s in sumWithMapList)
                {
                    if (!string.Equals(s.MappingTable, IPN_MASTER_TABLE, StringComparison.OrdinalIgnoreCase))
                        continue;

                    if (string.IsNullOrWhiteSpace(s.ParameterSetupTable))
                        continue;

                    var rules = (await _repository.GetMappingRulesAsync(s.RestrictionsDesc, s.ParameterSetupTable, s.MappingTable)).ToList();
                    if (!rules.Any()) continue;

                    foreach (var ipnRow in ipnRows)
                    {
                        try
                        {
                            var (whereClause, parameters) = BuildDynamicWhereClause(rules, ipnRow);
                            int matchCount = await _repository.CountDynamicRestrictionAsync(s.ParameterSetupTable, whereClause, parameters);
                            bool hasLimit = matchCount > 0;
                            string currentIpn = ipnRow.TryGetValue("IPN", out var ipnVal) ? ipnVal?.ToString() : string.Empty;

                            response.Items.Add(new CustomerRestrictionResultDto
                            {
                                IPN = currentIpn,
                                RestrictionsDesc = s.RestrictionsDesc,
                                CustomLimit = hasLimit ? "Y" : "N",
                                SetupResource = s.SetupResource,
                                MaintainLocation = s.MaintainLocation,
                                ParameterSetupTable = s.ParameterSetupTable,
                                RestrictionsProcess = s.RestrictionsProcess,
                                Owner = s.Owner,
                                CanEdit = !string.IsNullOrWhiteSpace(s.ParameterSetupTable),
                                CanQuery = hasLimit && !string.IsNullOrWhiteSpace(s.ParameterSetupTable)
                            });
                        }
                        catch
                        {
                            // 對應原 VB6 On Error Resume Next，單筆參數表查詢異常時略過不中斷整體查詢
                        }
                    }
                }
            }

            return response;
        }

        // 點擊「查詢」明細 (對應原 VB6 spdList_ButtonClicked -> miSpdList_Query)
        public async Task<CustomerRestrictionDetailResponse> GetDetailAsync(CustomerRestrictionDetailRequest req)
        {
            if (req == null || string.IsNullOrWhiteSpace(req.IPN) ||
                string.IsNullOrWhiteSpace(req.RestrictionsDesc) ||
                string.IsNullOrWhiteSpace(req.ParameterSetupTable))
            {
                throw new ArgumentException("查詢參數不完整。");
            }

            var result = new CustomerRestrictionDetailResponse
            {
                SourceTable = req.ParameterSetupTable.Trim()
            };

            var rules = (await _repository.GetMappingRulesAsync(req.RestrictionsDesc.Trim(), req.ParameterSetupTable.Trim()))
                .Where(r => string.Equals(r.MappingTable, IPN_MASTER_TABLE, StringComparison.OrdinalIgnoreCase))
                .ToList();

            if (!rules.Any()) return result;

            var ipnRow = await _repository.GetSingleIpnMasterRowAsync(req.IPN.Trim());
            if (ipnRow == null) return result;

            var (whereClause, parameters) = BuildDynamicWhereClause(rules, ipnRow);
            if (string.IsNullOrWhiteSpace(whereClause)) return result;

            var rows = await _repository.QueryDynamicRestrictionRowsAsync(req.ParameterSetupTable.Trim(), whereClause, parameters);
            result.Rows = rows;
            if (rows.Any())
            {
                result.Columns = rows.First().Keys.ToList();
            }

            return result;
        }

        // 依 TBL_PROD_RESTRICTIONS_MAPPING 動態組裝 WHERE 條件與參數
        private (string WhereClause, DynamicParameters Parameters) BuildDynamicWhereClause(
            List<RestrictionMappingRuleDto> rules,
            Dictionary<string, object> ipnRow)
        {
            var sb = new StringBuilder();
            var p = new DynamicParameters();
            int idx = 0;

            foreach (var rule in rules)
            {
                // 組合 MappingColumn 的值 (支援以 & 或 + 串接多個欄位)
                string mappedValue = string.Empty;
                if (!string.IsNullOrWhiteSpace(rule.MappingColumn))
                {
                    var cols = rule.MappingColumn.Replace("&", "+").Split('+');
                    foreach (var col in cols)
                    {
                        string key = col.Trim();
                        if (!string.IsNullOrEmpty(key) && ipnRow.TryGetValue(key, out var val) && val != null)
                        {
                            mappedValue += val.ToString();
                        }
                    }
                }

                bool isLike = string.Equals(rule.CompareCriteria?.Trim(), "like", StringComparison.OrdinalIgnoreCase);

                // 條件 1
                if (!string.IsNullOrWhiteSpace(rule.Col1Name))
                {
                    CustomerRestrictionsQueryRepository.ValidateIdentifier(rule.Col1Name);
                    string targetVal = rule.Col1Value == "*" ? mappedValue : (rule.Col1Value ?? string.Empty);
                    string pName = $"p_{idx++}";
                    p.Add(pName, targetVal);

                    if (isLike)
                        sb.Append($" AND :{pName} LIKE REPLACE({rule.Col1Name.Trim()}, '*', '%') ");
                    else
                        sb.Append($" AND {rule.Col1Name.Trim()} = :{pName} ");
                }

                // 條件 2 (選填)
                if (!string.IsNullOrWhiteSpace(rule.Col2Name) && !string.IsNullOrWhiteSpace(rule.Col2Name.Replace("*", "")))
                {
                    CustomerRestrictionsQueryRepository.ValidateIdentifier(rule.Col2Name);
                    string targetVal2 = rule.Col2Value == "*" ? mappedValue : (rule.Col2Value ?? string.Empty);
                    string pName2 = $"p_{idx++}";
                    p.Add(pName2, targetVal2);

                    if (isLike)
                        sb.Append($" AND :{pName2} LIKE REPLACE({rule.Col2Name.Trim()}, '*', '%') ");
                    else
                        sb.Append($" AND {rule.Col2Name.Trim()} = :{pName2} ");
                }
            }

            return (sb.ToString(), p);
        }
    }
}
