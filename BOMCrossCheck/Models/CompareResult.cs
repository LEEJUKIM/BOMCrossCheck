using System.Data;

namespace BOMCrossCheck.Models
{
    public class CompareResult
    {
        public DataTable ResultTable { get; set; }  // mismatch or ALLPASS table
        public int PassCount { get; set; }
        public int FailCount { get; set; }
        public int TotalCount { get; set; }
        public bool IsAllPass { get { return FailCount == 0; } }
    }
}
