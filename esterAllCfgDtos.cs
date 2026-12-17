using System;
using System.Collections.Generic;

namespace CAT.NET.DTOs
{
    public class TesterCfgItemDto
    {
        public string ConfiName { get; set; }
        public string ConfiDesc { get; set; }
        public string CreateUser { get; set; }
        public string CreateTime { get; set; }
    }

    public class TesterCfgSaveRequest
    {
        public string Stage { get; set; }
        public string UserId { get; set; }
        public List<TesterCfgItemDto> Items { get; set; }
    }

    public class TesterCfgDeleteRequest
    {
        public string Stage { get; set; }
        public List<TesterCfgItemDto> Items { get; set; }
    }
}
