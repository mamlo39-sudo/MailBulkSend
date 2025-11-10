using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Cost_Calculation
{
    #region<dtclsOrderList>
    public class dtclsOrderList
    {
        public string 納期 { get; set; }
        public string 注文番号 { get; set; }
        public string 部品コード { get; set; }
        public string 部品名 { get; set; }
        public decimal 発注数 { get; set; }
        public decimal 未納品数 { get; set; }
        public string 発注日 { get; set; }
        public string 業者CD { get; set; }
        public string 業者名 { get; set; }
        public string コメント { get; set; }
        public string 行番 { get; set; }
    }

    #endregion

    #region<dtclsVender>
    public class dtclsVender
    {
        public string 業者CD { get; set; }
        public string 業者名 { get; set; }
    }
    #endregion
}
