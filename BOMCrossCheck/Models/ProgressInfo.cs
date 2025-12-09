using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace BOMCrossCheck.Models
{
    public class ProgressInfo
    {
        public string Message { get; set; }
        public int Current { get; set; }
        public int Total { get; set; }
    }
}
