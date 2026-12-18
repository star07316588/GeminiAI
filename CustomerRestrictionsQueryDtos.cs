using System.Collections.Generic;

namespace CAT.NET.DTOs
{
    // 下拉選單初始資料
    public class CustomerRestrictionsInitDto
    {
        public IEnumerable<string> RestrictionsDescs { get; set; }
        public IEnumerable<string> SetupResources { get; set; }
    }

    // 單列篩選條件 (對應 spdCriteria)
    public class CustomerRestrictionCriteriaDto
    {
        public string IPN { get; set; }
        public string RestrictionsDesc { get; set; }
        public string SetupResource { get; set; }
    }

    // 主查詢請求
    public class CustomerRestrictionsQueryRequest
    {
        public List<CustomerRestrictionCriteriaDto> CriteriaList { get; set; }
    }

    // 主查詢結果 (對應 spdList)
    public class CustomerRestrictionResultDto
    {
        public string IPN { get; set; }
        public string RestrictionsDesc { get; set; }
        public string CustomLimit { get; set; } // "", "Y", "N"
        public string SetupResource { get; set; }
        public string MaintainLocation { get; set; }
        public string ParameterSetupTable { get; set; }
        public string RestrictionsProcess { get; set; }
        public string Owner { get; set; }
        public bool CanEdit { get; set; }
        public bool CanQuery { get; set; }
    }

    // 主查詢回應 (含超過 1000 筆 IPN 的警告訊息)
    public class CustomerRestrictionsQueryResponse
    {
        public List<CustomerRestrictionResultDto> Items { get; set; } = new List<CustomerRestrictionResultDto>();
        public List<string> Warnings { get; set; } = new List<string>();
    }

    // 點擊「查詢」明細請求
    public class CustomerRestrictionDetailRequest
    {
        public string IPN { get; set; }
        public string RestrictionsDesc { get; set; }
        public string ParameterSetupTable { get; set; }
    }

    // 明細回應 (動態欄位 + 資料列，對應原 frmConfirmList)
    public class CustomerRestrictionDetailResponse
    {
        public string SourceTable { get; set; }
        public List<string> Columns { get; set; } = new List<string>();
        public List<Dictionary<string, object>> Rows { get; set; } = new List<Dictionary<string, object>>();
    }

    // 內部使用：承接 SUM + MAPPING 查詢結果
    public class RestrictionSumRawDto
    {
        public string RestrictionsDesc { get; set; }
        public string SetupResource { get; set; }
        public string MaintainLocation { get; set; }
        public string ParameterSetupTable { get; set; }
        public string RestrictionsProcess { get; set; }
        public string Owner { get; set; }
        public string MappingTable { get; set; }
    }

    // 內部使用：承接 TBL_PROD_RESTRICTIONS_MAPPING 規則
    public class RestrictionMappingRuleDto
    {
        public string ParameterSetupTable { get; set; }
        public string Col1Name { get; set; }
        public string Col1Value { get; set; }
        public string Col2Name { get; set; }
        public string Col2Value { get; set; }
        public string MappingTable { get; set; }
        public string MappingColumn { get; set; }
        public string CompareCriteria { get; set; }
    }
}
