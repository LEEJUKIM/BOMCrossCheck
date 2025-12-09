using BOMCrossCheck.Models;
using System.Data;

namespace BOMCrossCheck.Services
{
    public static class CompareService
    {
        /// <summary>
        /// HEX(DataTable: Byte, Value (Hex)) vs Excel(DataTable: Byte, Description, Value (Hex), Detail)
        /// → mismatch 테이블 생성. 모두 같으면 ALLPASS 테이블 반환.
        /// </summary>
        public static CompareResult BuildMismatchOrAllPass(DataTable original, DataTable sap, DataTable mes, DataTable smt)
        {
            int pass, fail, total;
            var table = TableComparer.BuildMismatchTable(
                            original,
                            sap,
                            mes,
                            smt,
                            out pass,
                            out fail,
                            out total);

            return new CompareResult
            {
                ResultTable = table,
                PassCount = pass,
                FailCount = fail,
                TotalCount = total
            };
        }
    }
}
