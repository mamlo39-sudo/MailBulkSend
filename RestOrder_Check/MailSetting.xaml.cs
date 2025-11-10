using DocumentFormat.OpenXml.Office2010.Excel;
using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;

namespace RestOrder_Check
{
    /// <summary>
    /// MailSetting.xaml の相互作用ロジック
    /// </summary>
    public partial class MailSetting : Window
    {
        #region SQliteDB接続情報
        static string connectionString = $"Data Source=mailsetting.db;Version=3;";
        #endregion

        #region コンストラクタ
        public MailSetting()
        {
            InitializeComponent();
        }
        #endregion

        #region 画面ロードイベント
        private void WinMnt_Loaded(object sender, RoutedEventArgs e)
        {
            // SQLiteからデータを取得
            get_sqlite();
        }
        #endregion

        #region 設定更新ボタンクリックイベント
        private void btnUpdate_Click(object sender, RoutedEventArgs e)
        {
            int iPort = 0;

            // ポートが数値で入力されているか確認
            if(int.TryParse(txtPort.Text , out iPort) == false)
            {
                MessageBox.Show("ポートが数値で入力されていません。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            if (txtMailText.Text.Contains("@宛名") == false)
            {
                MessageBox.Show("メール文に@宛名が入力されていません。\n変更を元に戻します。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                get_sqlite();
                return;
            }

            // 一括送信機能用にチェックを無効化
            //if (txtMailText.Text.Contains("@回答期限") == false)
            //{
            //    MessageBox.Show("メール文に@回答期限が入力されていません。\n変更を元に戻します。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
            //    get_sqlite();
            //    return;
            //}

            // 確認メッセージを表示
            MessageBoxResult result = MessageBox.Show(
               "設定を更新します、よろしいですか？",
               "確認",
               MessageBoxButton.YesNo,
               MessageBoxImage.Question
            );

            if (result == MessageBoxResult.Yes)
            {
                using (var connection = new SQLiteConnection(connectionString))
                {

                    string sql = "update mailsetting set sendname = @sendname, sendaddress = @sendaddress , title = @title , " +
                                 "smtp = @smtp , userid = @userid , port = @port , password = @password , mailtext = @mailtext";
                    connection.Open();

                    using (var command = new SQLiteCommand(sql, connection))
                    {
                        // パラメータを追加
                        command.Parameters.AddWithValue("@sendname", txtSendUser.Text);
                        command.Parameters.AddWithValue("@sendaddress", txtSendAddress.Text);
                        command.Parameters.AddWithValue("@title", txtTitle.Text);
                        command.Parameters.AddWithValue("@smtp", txtSmtp.Text);
                        command.Parameters.AddWithValue("@port", txtPort.Text);
                        command.Parameters.AddWithValue("@userid", txtUserID.Text);
                        command.Parameters.AddWithValue("@password", txtPassword.Text);
                        command.Parameters.AddWithValue("@mailtext", txtMailText.Text);

                        // 実行
                        int rowsAffected = command.ExecuteNonQuery();


                        if (rowsAffected > 0)
                        {
                            MessageBox.Show("設定を更新しました。", "情報", MessageBoxButton.OK, MessageBoxImage.Information);
                        }
                    }
                }
            }
        }
        #endregion

        #region データ取得メソッド
        private void get_sqlite()
        {
            using (var connection = new SQLiteConnection(connectionString))
            {

                string selectSql = "SELECT sendname , sendaddress , title , smtp , port , userid , password , mailtext FROM mailsetting;";
                connection.Open();

                using (var cmd = new SQLiteCommand(selectSql, connection))
                {
                    using (var reader = cmd.ExecuteReader())
                    {
                        // 結果をテキストボックスに反映
                        if (reader.Read())
                        {
                            txtSendUser.Text = reader["sendname"].ToString();
                            txtSendAddress.Text = reader["sendaddress"].ToString();
                            txtTitle.Text = reader["title"].ToString();
                            txtSmtp.Text = reader["smtp"].ToString();
                            txtPort.Text = reader["port"].ToString();
                            txtUserID.Text = reader["userid"].ToString();
                            txtPassword.Text = reader["password"].ToString();
                            txtMailText.Text = reader["mailtext"].ToString();
                        }
                    }
                }

                connection.Close();
            }
        }
        #endregion
    }
}
