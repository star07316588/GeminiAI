using System.Collections.Generic;

namespace CAT.NET.DTOs
{
    public class FviCfgValueQueryRequest
    {
        public string Stage { get; set; }
        public string EqType2 { get; set; }
        public string EqId { get; set; }
        public string UserId { get; set; }
    }

    public class FviCfgValueItemDto
    {
        public string ConfiName { get; set; }
        public string ConfiValue { get; set; }
        public string OriginalValue { get; set; }
        public string UpdateUser { get; set; }
        public string UpdateTime { get; set; }
    }

    public class FviCfgValueUpdateRequest
    {
        public string Stage { get; set; }
        public string EqType2 { get; set; }
        public string EqId { get; set; }
        public string UserId { get; set; }
        public List<FviCfgValueItemDto> Items { get; set; }
    }
}
