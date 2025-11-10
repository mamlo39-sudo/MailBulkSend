using DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Spreadsheet;
using Oracle.ManagedDataAccess.Client;
using Oracle.ManagedDataAccess.Types;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using static Microsoft.WindowsAPICodePack.Shell.PropertySystem.SystemProperties.System;

namespace Cost_Calculation
{
    public partial class DBAccess
    {
        #region フィールド変数

        #region DB接続情報
        //static string strhost = "XXXXXXXXXX"; //接続先(テスト)
        static string strhost = "XXXXXXXXXX"; //接続先(本番)
        //static string strSName = "XXXXXXXXX"; //サービス名（テスト）
        static string strSName = "XXXXXXXXX"; //サービス名（本番）
        public OracleConnection myCon = null;
        #endregion

        #endregion

        #region コンストラクタ
        public DBAccess()
        {
            string conStr = "User Id=XX;Password=XX;Data Source=(DESCRIPTION=(ADDRESS=(PROTOCOL=tcp)(HOST=" + strhost + ")(PORT=1521))(CONNECT_DATA=(SERVICE_NAME=" + strSName + ")))";
            myCon = new OracleConnection(conStr);
        }
        #endregion

        #region 注残データを取得 <getRestOrder>
        public List<dtclsOrderList> getRestOrder(string strFromDate, string strEndDate, string strFromGcd, string strEndGcd)
        {
            string strSql;

            strSql = "select * from ( " +
                     //国内システム納期確認SQL
                     "select a.納期 , CONCAT(b.識別CD, a.ユーザCD) || '-' || a.注文番号 as 注文番号, " +
                     "c.優先部品CD2 , c.固有部品名2 , nvl(a.発注数,0) , nvl(a.発注数,0) - nvl(a.納入合計数, 0) as 未納品数 , " +
                     "b.発注日 , b.業者CD , d.業者名 , e.コメント , a.行番 " +
                     "from 部品発注明細FIL a " +
                     "inner join 部品発注FIL b on b.注文番号 = a.注文番号 " +
                     "inner join 部品名MST c on c.部品ID = a.部品ID " +
                     "left join 回答日FIL e on a.注文番号 = e.注文番号 and a.行番 = e.行番 " +
                     "left join 業者MST d on b.業者CD = d.業者CD " +
                     "where a.納期 >= '" + strFromDate + "' and a.納期 <= '" + strEndDate + "' " +
                     "and b.業者CD >= " + strFromGcd + " and b.業者CD <= " + strEndGcd +
                     " and nvl(a.削除F,' ')<> '*' and nvl(a.支給F,' ')<> '*' and nvl(b.削除F,' ')<> '*' " +
                     "and a.発注数 > nvl(a.納入合計数, 0) " +

                     "union all " +

                     //国際システム納期確認SQL
                     "select a.納期 , CONCAT(b.識別CD, a.ユーザCD) || '-' || a.注文番号 as 注文番号, " +
                     "c.優先部品CD2 , c.固有部品名2 , nvl(a.発注数,0) , nvl(a.発注数,0) - nvl(a.納入合計数, 0) as 未納品数 , " +
                     "b.発注日 , b.業者CD , d.業者名 , e.コメント , a.行番 " +
                     "from KOKUSAI.部品発注明細FIL a " +
                     "inner join KOKUSAI.部品発注FIL b on b.注文番号 = a.注文番号 " +
                     "inner join KOKUSAI.部品名MST c on c.部品ID = a.部品ID " +
                     "left join KOKUSAI.業者MST d on b.業者CD = d.業者CD " +
                     "left join KOKUSAI.回答日FIL e on a.注文番号 = e.注文番号 and a.行番 = e.行番 " +
                     "where a.納期 >= '" + strFromDate + "' and a.納期 <= '" + strEndDate + "' " +
                     "and b.業者CD >= " + strFromGcd + " and b.業者CD <= " + strEndGcd +
                     " and nvl(a.削除F,' ')<> '*' and nvl(a.支給F,' ')<> '*' and nvl(b.削除F,' ')<> '*' " +
                     "and a.発注数 > nvl(a.納入合計数, 0) " +
                     ") order by 業者CD";

            List<dtclsOrderList> lOrderList = new List<dtclsOrderList>();

            myCon.Open();

            OracleDataAdapter adp = new OracleDataAdapter(strSql, myCon);

            System.Data.DataTable dt = new System.Data.DataTable();
            adp.Fill(dt);

            for (int i = 0; i < dt.Rows.Count; i++)
            {
                lOrderList.Add(new dtclsOrderList
                {
                    納期 = (dt.Rows[i][0] == System.DBNull.Value ? "" : dt.Rows[i][0].ToString().Replace(" 0:00:00","")),
                    注文番号 = (dt.Rows[i][1] == System.DBNull.Value ? "" : dt.Rows[i][1].ToString()),
                    部品コード = (dt.Rows[i][2] == System.DBNull.Value ? "" : dt.Rows[i][2].ToString()),
                    部品名 = (dt.Rows[i][3] == System.DBNull.Value ? "" : dt.Rows[i][3].ToString()),
                    発注数 = (decimal)dt.Rows[i][4],
                    未納品数 = (decimal)dt.Rows[i][5],
                    発注日 = (dt.Rows[i][6] == System.DBNull.Value ? "" : dt.Rows[i][6].ToString().Replace(" 0:00:00", "")),
                    業者CD = (dt.Rows[i][7] == System.DBNull.Value ? "" : dt.Rows[i][7].ToString()),
                    業者名 = (dt.Rows[i][8] == System.DBNull.Value ? "" : dt.Rows[i][8].ToString()),
                    コメント = (dt.Rows[i][9] == System.DBNull.Value ? "" : dt.Rows[i][9].ToString()),
                    行番 = (dt.Rows[i][10] == System.DBNull.Value ? "" : dt.Rows[i][10].ToString())
                });
            }

            myCon.Close();

            return lOrderList;
        }
        #endregion

        #region 業者MSTから業者CDと業者名の取得 <getVender>
        public List<dtclsVender> getVender()
        {
            string strSql;

            strSql = "SELECT 業者CD,業者名 FROM 業者MST ORDER BY 業者CD";

            List<dtclsVender> lvender = new List<dtclsVender>();

            myCon.Open();

            OracleDataAdapter adp = new OracleDataAdapter(strSql, myCon);

            System.Data.DataTable dt = new System.Data.DataTable();
            adp.Fill(dt);

            for (int i = 0; i < dt.Rows.Count; i++)
            {
                string strGcd = (dt.Rows[i][0] == System.DBNull.Value ? "" : dt.Rows[i][0].ToString().Trim());

                lvender.Add(new dtclsVender
                {
                    業者CD = strGcd,
                    業者名 = strGcd + ":" + (dt.Rows[i][1] == System.DBNull.Value ? "" : dt.Rows[i][1].ToString().Trim())

                });
            }

            myCon.Close();

            return lvender;
        }
        #endregion
    }
}
