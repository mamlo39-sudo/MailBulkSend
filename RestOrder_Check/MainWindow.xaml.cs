using ClosedXML.Excel;
using Cost_Calculation;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Wordprocessing;
using MailKit.Security;
using Microsoft.Win32;
using Microsoft.WindowsAPICodePack.Dialogs;
using MimeKit;
using MimeKit.Text;
using MS.WindowsAPICodePack.Internal;
using Org.BouncyCastle.Asn1.X509;
using System.Data.SQLite;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using System.Linq;

namespace RestOrder_Check
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        #region SQliteDB接続情報
        static string connectionString = $"Data Source=mailsetting.db;Version=3;";
        #endregion

        #region フィールド変数
        DBAccess dbAObj = null;
        // メール設定情報
        string strSendname = string.Empty;
        string strSendaddress = string.Empty;
        string strTitle = string.Empty;
        string strSmtp = string.Empty;
        string strPort = string.Empty;
        string strUserid = string.Empty;
        string strPassword = string.Empty;
        string strMailtext = string.Empty;
        #endregion

        #region コンストラクタ
        public MainWindow()
        {
            InitializeComponent();

            // DB接続オブジェクト作成
            dbAObj = new DBAccess();
        }
        #endregion

        #region 画面ロードイベント
        private void WinMain_Loaded(object sender, RoutedEventArgs e)
        {
            // メール送信設定を取得
            get_sqlite();

            // 納期開始は固定値
            dtpFrom.Text = "2022/01/01";

            // 納期終了は当月+6カ月の月末
            DateTime dNokiEnd = DateTime.Today.AddMonths(6);
            int ilastDay = DateTime.DaysInMonth(dNokiEnd.Year, dNokiEnd.Month);
            DateTime dEndDate = new DateTime(dNokiEnd.Year, dNokiEnd.Month, ilastDay);
            dtpEnd.Text = dEndDate.ToString("yyyy/MM/dd");

            //業者CDコンボボックスの設定
            List<dtclsVender> lVender = dbAObj.getVender();
            cmbVender_From.ItemsSource = lVender;
            cmbVender_End.ItemsSource = lVender;
            cmbVender_From.DisplayMemberPath = "業者名";
            cmbVender_From.SelectedValuePath = "業者CD";
            cmbVender_End.DisplayMemberPath = "業者名";
            cmbVender_End.SelectedValuePath = "業者CD";

            // 開始業者CDを設定
            cmbVender_From.SelectedValue = "106";

            //// 終了業者CDを設定
            cmbVender_End.SelectedValue = "907";

            // 回答期限を取得 当日+2日してその日が土日or祝日ならさらに追加
            DateTime dAnsLim = DateTime.Today.AddDays(2);

            while (true)
            {
                if (dAnsLim.DayOfWeek == DayOfWeek.Saturday || dAnsLim.DayOfWeek == DayOfWeek.Sunday || JapanHoliday.JapanHoliday.IsHoliday(dAnsLim))
                {
                    dAnsLim = dAnsLim.AddDays(1);
                }
                else
                {
                    break;
                }
            }
            // 回答期限を設定
            txtAnswerlimit.Text = dAnsLim.ToString("M/d(ddd)");
        }
        #endregion

        #region ファイル指定ボタンクリックイベント
        private void btnMailTo_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog ofd = new OpenFileDialog();
            ofd.Title = "読み込みファイル選択";
            ofd.FilterIndex = 1;
            ofd.Filter = "xlsxファイル(.xlsx)|*.xlsx";
            ofd.Multiselect = false;
            bool bResult = (bool)ofd.ShowDialog();

            if (bResult)
            {
                txtGList.Text = ofd.FileName;
            }
        }
        #endregion

        #region フォルダ指定ボタンクリックイベント
        private void btnOutFolder_Click(object sender, RoutedEventArgs e)
        {
            CommonOpenFileDialog sfd = new CommonOpenFileDialog();
            sfd.Title = "注残データファイル出力先フォルダを選択してください";
            sfd.IsFolderPicker = true;

            if (sfd.ShowDialog() == CommonFileDialogResult.Ok)
            {
                txtOutFolder.Text = sfd.FileName;
            }
        }
        #endregion

        #region 注残データ作成ボタンクリックイベント
        private void btnCal_Click(object sender, RoutedEventArgs e)
        {
            if (txtOutFolder.Text == "")
            {
                MessageBox.Show("ファイル出力先が指定されていません。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            if (dtpFrom.Text == "")
            {
                MessageBox.Show("納期開始日が入力されていません。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            if (dtpEnd.Text == "")
            {
                MessageBox.Show("納期終了日が入力されていません。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            // 指定フォルダ内にファイルが存在する場合は確認を実施
            string[] strfiles = Directory.GetFiles(txtOutFolder.Text);
            if(strfiles.Length > 0)
            {
                //確認メッセージを表示
                MessageBoxResult result = MessageBox.Show(
                   "指定フォルダ内にすでにファイルが存在します。\nファイル名が同じ場合ファイルは上書きされます。\n注残データを出力してよろしいですか？",
                   "確認",
                   MessageBoxButton.YesNo,
                   MessageBoxImage.Question
                );

                if (result == MessageBoxResult.No)
                {
                    return;
                }
            }

            try
            {
                // カーソルを待機状態に変更
                Mouse.OverrideCursor = Cursors.Wait;

                // ファイルパス格納リストを初期化
                // lFilePass = new List<dtclsFilePassList>();

                // ファイル名用に日付取得
                string strdate = DateTime.Now.ToString("yyyyMMdd");

                // 注残データを取得
                List<dtclsOrderList> lRestOrder = dbAObj.getRestOrder(dtpFrom.Text, dtpEnd.Text, cmbVender_From.SelectedValue.ToString(), cmbVender_End.SelectedValue.ToString());

                // 出力用WorkBookを作成
                XLWorkbook RO_wb = new XLWorkbook();

                // 新規シートを作成
                RO_wb.Worksheets.Add();
                IXLWorksheet RO_ws = RO_wb.Worksheet(1);

                // 出力行数を保持
                int icnt_row = 2;

                // 業者CDごとにデータを出力
                for (int i = 0; i < lRestOrder.Count; i++)
                {
                    if (i == 0)
                    {
                        // ヘッダー出力
                        RO_ws.Cell(1, 1).Value = "納期";
                        RO_ws.Cell(1, 2).Value = "注文番号";
                        RO_ws.Cell(1, 3).Value = "部品コード";
                        RO_ws.Cell(1, 4).Value = "部品名";
                        RO_ws.Cell(1, 5).Value = "発注数";
                        RO_ws.Cell(1, 6).Value = "未納品数";
                        RO_ws.Cell(1, 7).Value = "発注日";
                        RO_ws.Cell(1, 8).Value = "業者CD";
                        RO_ws.Cell(1, 9).Value = "業者名";
                        RO_ws.Cell(1, 10).Value = "納期回答";
                        // 赤文字に変更
                        RO_ws.Cell(1, 10).Style.Font.FontColor = XLColor.Red;
                        RO_ws.Cell(1, 11).Value = "コメント";
                        RO_ws.Cell(1, 12).Value = "行番";
                        // 太字に変更
                        RO_ws.Range("A1:L1").Style.Font.Bold = true;
                        // 罫線を設定
                        RO_ws.Range("A1:L1").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                        RO_ws.Range("A1:L1").Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                    }
                    else if (i > 0)
                    {
                        // 業者CDが変わったら異なるファイルを作成
                        if (lRestOrder[i - 1].業者CD != lRestOrder[i].業者CD)
                        {
                            RO_wb.SaveAs(txtOutFolder.Text + "\\" + lRestOrder[i - 1].業者CD + "_納期確認依頼_" + strdate + ".xlsx");

                            // WorkBookを初期化
                            RO_wb = new XLWorkbook();

                            // 新規シートを作成
                            RO_wb.Worksheets.Add();
                            RO_ws = RO_wb.Worksheet(1);

                            // 出力行数初期化
                            icnt_row = 2;

                            // ヘッダー出力
                            RO_ws.Cell(1, 1).Value = "納期";
                            RO_ws.Cell(1, 2).Value = "注文番号";
                            RO_ws.Cell(1, 3).Value = "部品コード";
                            RO_ws.Cell(1, 4).Value = "部品名";
                            RO_ws.Cell(1, 5).Value = "発注数";
                            RO_ws.Cell(1, 6).Value = "未納品数";
                            RO_ws.Cell(1, 7).Value = "発注日";
                            RO_ws.Cell(1, 8).Value = "業者CD";
                            RO_ws.Cell(1, 9).Value = "業者名";
                            RO_ws.Cell(1, 10).Value = "納期回答";
                            // 赤文字に変更
                            RO_ws.Cell(1, 10).Style.Font.FontColor = XLColor.Red;
                            RO_ws.Cell(1, 11).Value = "コメント";
                            RO_ws.Cell(1, 12).Value = "行番";
                            // 太字に変更
                            RO_ws.Range("A1:L1").Style.Font.Bold = true;
                            // 罫線を設定
                            RO_ws.Range("A1:L1").Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                            RO_ws.Range("A1:L1").Style.Border.InsideBorder = XLBorderStyleValues.Thin;
                        }
                    }

                    // 結果出力
                    RO_ws.Cell(icnt_row, 1).Value = lRestOrder[i].納期;
                    RO_ws.Cell(icnt_row, 2).Value = lRestOrder[i].注文番号;
                    RO_ws.Cell(icnt_row, 3).Value = lRestOrder[i].部品コード;
                    RO_ws.Cell(icnt_row, 4).Value = lRestOrder[i].部品名;
                    RO_ws.Cell(icnt_row, 5).Value = lRestOrder[i].発注数;
                    RO_ws.Cell(icnt_row, 6).Value = lRestOrder[i].未納品数;
                    RO_ws.Cell(icnt_row, 7).Value = lRestOrder[i].発注日;
                    RO_ws.Cell(icnt_row, 8).Value = lRestOrder[i].業者CD;
                    RO_ws.Cell(icnt_row, 9).Value = lRestOrder[i].業者名;
                    RO_ws.Cell(icnt_row, 11).Value = lRestOrder[i].コメント;
                    RO_ws.Cell(icnt_row, 12).Value = lRestOrder[i].行番;
                    // 罫線を設定
                    RO_ws.Range(icnt_row, 1, icnt_row, 12).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
                    RO_ws.Range(icnt_row, 1, icnt_row, 12).Style.Border.InsideBorder = XLBorderStyleValues.Thin;

                    icnt_row++;

                }

                // 最終ファイルを保存
                RO_wb.SaveAs(txtOutFolder.Text + "\\" + lRestOrder[lRestOrder.Count - 1].業者CD + "_納期確認依頼_" + strdate + ".xlsx");

                // カーソルを通常状態に戻す
                Mouse.OverrideCursor = null;

                MessageBox.Show("注残データを出力しました。", "情報", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                Mouse.OverrideCursor = null;
            }
        }

        #endregion

        #region メール送信設定ボタンクリックイベント
        private void btnMailSetting_Click(object sender, RoutedEventArgs e)
        {
            //メール設定画面をインスタンス化
            MailSetting WinMst = new MailSetting();

            WinMst.ShowDialog();

            //更新されていた時用に再取得
            get_sqlite();
        }
        #endregion

        #region メール送信ボタンクリックイベント
        private void btnMailSend_Click(object sender, RoutedEventArgs e)
        {
            // 別ファイルパス用に配列を宣言
            string[] strAnoPaths = null;

            // 業者リストが未入力なら処理中断
            if (txtGList.Text == "")
            {
                MessageBox.Show("宛先リストが指定されていません。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            // 注残データの出力先が指定されていない場合処理中断
            if ((bool)chkNottmp.IsChecked == false && (bool)chkAnothertmp.IsChecked == false)
            {
                if (txtOutFolder.Text == "")
                {
                    MessageBox.Show("注残リストの出力先が指定されていません。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
            }

            else if ((bool)chkAnothertmp.IsChecked)
            {
                OpenFileDialog ofd = new OpenFileDialog();
                ofd.Title = "添付ファイル選択";
                ofd.FilterIndex = 1;
                ofd.Filter = "添付ファイル (*.xls;*.xlsx;*.pdf)|*.xls;*.xlsx;*.pdf";
                ofd.Multiselect = true;
                bool bResult = (bool)ofd.ShowDialog();

                if (bResult == false)
                {
                    MessageBox.Show("添付ファイルが指定されていません。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }
                else
                {
                    strAnoPaths = ofd.FileNames;
                }
            }

            //回答期限が未入力なら処理中断
            if (txtAnswerlimit.Text == "")
            {
                MessageBox.Show("回答期限が入力されていません。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            try
            {
                string msg = string.Empty;

                if ((bool)chkNottmp.IsChecked)
                {
                    msg = "添付ファイルなしでメールを送信します、よろしいですか？";
                }
                else if ((bool)chkAnothertmp.IsChecked)
                {
                    msg = "別ファイルを添付してメールを送信します、よろしいですか？";
                }
                else
                {
                    msg = "注残データを添付してメールを送信します、よろしいですか？";
                }

                //確認メッセージを表示
                MessageBoxResult result = MessageBox.Show(
                    msg,
                    "確認",
                    MessageBoxButton.YesNo,
                    MessageBoxImage.Question
                );

                if (result == MessageBoxResult.Yes)
                {
                    //送信リストを読み込み
                    XLWorkbook GL_wb = new XLWorkbook(txtGList.Text);
                    IXLWorksheet GL_ws = GL_wb.Worksheet(1);
                    int GL_lr = GL_ws.LastRowUsed().RowNumber();

                    // メール本体のListを作成
                    List<MimeKit.MimeMessage> messages = new List<MimeMessage>();

                    //宛先リストがフォーマット通りか確認
                    if (GL_ws.Cell(2, 1).Value.ToString().Replace("\r\n", "") == "コード" &&
                        GL_ws.Cell(2, 2).Value.ToString().Replace("\r\n", "") == "社名" &&
                        GL_ws.Cell(2, 3).Value.ToString().Replace("\r\n", "") == "宛名(To)" &&
                        GL_ws.Cell(2, 4).Value.ToString().Replace("\r\n", "") == "宛名(CC)" &&
                        GL_ws.Cell(2, 5).Value.ToString().Replace("\r\n", "") == "メールアドレス(To)" &&
                        GL_ws.Cell(2, 6).Value.ToString().Replace("\r\n", "") == "メールアドレス(CC)")
                    {

                        for (int i = 3; i <= GL_lr; i++)
                        {
                            string strfpath = string.Empty;
                            
                            // 注残データを添付するときは指定したフォルダ内のファイル名の頭から3文字で業者コードを判定
                            if ((bool)chkNottmp.IsChecked == false && (bool)chkAnothertmp.IsChecked == false)
                            {
                                string[] strfiles = Directory.GetFiles(txtOutFolder.Text);
                                foreach (string strfile in strfiles)
                                {
                                    if (System.IO.Path.GetFileName(strfile).Substring(0, 3) == GL_ws.Cell(i, 1).Value.ToString().Replace("\r\n", ""))
                                    {
                                        strfpath = strfile;
                                        break;
                                    }
                                }
                            }
                            //件名作成
                            string strSubject = GL_ws.Cell(i, 1).Value.ToString().Replace("\r\n", "") + " " + strTitle;
                            //宛名(To) 取得
                            string[] strDstNames = GL_ws.Cell(i, 3).Value.ToString().Replace("\r\n", "").Split(",");
                            //宛名(CC) 取得
                            string[] strDstCCNames = GL_ws.Cell(i, 4).Value.ToString().Replace("\r\n", "").Split(",");
                            //メールアドレス(To) 取得
                            string[] strDstAddress = GL_ws.Cell(i, 5).Value.ToString().Replace("\r\n", "").Split(",");
                            //メールアドレス(CC) 取得
                            string[] strDstCCAddress = GL_ws.Cell(i, 6).Value.ToString().Replace("\r\n", "").Split(",");

                            //本文中の宛名を作成
                            string strDstName_body = GL_ws.Cell(i, 2).Value.ToString().Replace("\r\n", "") + "\n" +
                                                        GL_ws.Cell(i, 3).Value.ToString().Replace("\r\n", "");
                            //CCに入力がある場合はCCも追加
                            if (GL_ws.Cell(i, 4).Value.ToString().Replace("\r\n", "").Length > 0)
                            {
                                strDstName_body += "\nCC " + GL_ws.Cell(i, 4).Value.ToString().Replace("\r\n", "");
                            }

                            //宛名とアドレスの数が異なる場合、メールアドレスに宛名はつけない
                            if (strDstNames.Length != strDstAddress.Length)
                            {
                                //宛名の配列を初期化して空文字を入れる
                                strDstNames = new string[strDstAddress.Length];
                                for (int j = 0; j < strDstAddress.Length; j++)
                                {
                                    strDstNames[j] = "";
                                }
                            }

                            //CCも同様に処理
                            if (strDstCCNames.Length != strDstCCAddress.Length)
                            {
                                //宛名の配列を初期化して空文字を入れる
                                strDstCCNames = new string[strDstCCAddress.Length];
                                for (int j = 0; j < strDstCCAddress.Length; j++)
                                {
                                    strDstCCNames[j] = "";
                                }
                            }

                            //CCにアドレスがない場合は宛名配列を初期化しておく
                            //※初期化しておかないと空文字が入っていて送信先に設定されてしまうため
                            if (strDstCCAddress[0].Length == 0)
                            {
                                strDstCCNames = Array.Empty<string>();
                            }

                            // 宛先アドレスがある場合はメール本文を作成
                            if (strDstAddress[0].Length > 0)
                            {

                                var message = new MimeKit.MimeMessage();
                                message.From.Add(new MimeKit.MailboxAddress(strSendname, strSendaddress));
                                for (int j = 0; j < strDstNames.Length; j++)
                                {
                                    message.To.Add(new MimeKit.MailboxAddress(strDstNames[j], strDstAddress[j]));
                                }
                                for (int j = 0; j < strDstCCNames.Length; j++)
                                {
                                    message.Cc.Add(new MimeKit.MailboxAddress(strDstCCNames[j], strDstCCAddress[j]));
                                }
                                message.Subject = strSubject;
                                var Body = new MimeKit.TextPart(MimeKit.Text.TextFormat.Plain)
                                {
                                    Text = strMailtext.Replace("@宛名", strDstName_body).Replace("@回答期限", txtAnswerlimit.Text)
                                };

                                // 添付ファイルを追加
                                var attachment = new MimePart();
                                List<MimePart> lattachment = new List<MimePart>();
                                if ((bool)chkNottmp.IsChecked == false && (bool)chkAnothertmp.IsChecked == false && strfpath.Length != 0)
                                {
                                    attachment = new MimePart("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                                    {
                                        Content = new MimeContent(File.OpenRead(strfpath)),
                                        ContentDisposition = new ContentDisposition(ContentDisposition.Attachment),
                                        ContentTransferEncoding = ContentEncoding.Base64,
                                        FileName = System.IO.Path.GetFileName(strfpath)
                                    };
                                }
                                else if ((bool)chkAnothertmp.IsChecked)
                                {
                                    foreach (string strPath in strAnoPaths)
                                    {
                                        if (strPath.Contains("xls"))
                                        {
                                            attachment = new MimePart("application", "vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                                            {
                                                Content = new MimeContent(File.OpenRead(strPath)),
                                                ContentDisposition = new ContentDisposition(ContentDisposition.Attachment),
                                                ContentTransferEncoding = ContentEncoding.Base64,
                                                FileName = System.IO.Path.GetFileName(strPath)
                                            };

                                            lattachment.Add(attachment);
                                        }
                                        else if (strPath.Contains("pdf"))
                                        {
                                            attachment = new MimePart("application", "pdf")
                                            {
                                                Content = new MimeContent(File.OpenRead(strPath)),
                                                ContentDisposition = new ContentDisposition(ContentDisposition.Attachment),
                                                ContentTransferEncoding = ContentEncoding.Base64,
                                                FileName = System.IO.Path.GetFileName(strPath)
                                            };

                                            lattachment.Add(attachment);
                                        }
                                    }
                                }

                                // 本文と添付ファイルを一緒にする
                                var multipart = new Multipart("mixed");
                                multipart.Add(Body);
                                if ((bool)chkNottmp.IsChecked == false && (bool)chkAnothertmp.IsChecked == false && strfpath.Length != 0)
                                {
                                    multipart.Add(attachment);

                                    message.Body = multipart;
                                    messages.Add(message);
                                }
                                // 別ファイルを添付する場合
                                else if((bool)chkAnothertmp.IsChecked)
                                {
                                    foreach (var t_attachment in lattachment)
                                    {
                                        multipart.Add(t_attachment);
                                    }

                                    message.Body = multipart;
                                    messages.Add(message);
                                }
                                // 添付ファイルなしの場合
                                else if((bool)chkNottmp.IsChecked)
                                {
                                    message.Body = multipart;
                                    messages.Add(message);
                                }
                            }
                        }

                        // メール本体があったら送信
                        if(messages.Count > 0)
                        {
                            // カーソルを待機状態に変更
                            Mouse.OverrideCursor = Cursors.Wait;

                            // 1セッションで多すぎるとエラーになるので分割して送る
                            IEnumerable<MimeKit.MimeMessage[]> messages_list = messages.Chunk(10);
                            foreach(MimeKit.MimeMessage[]  messages_p in messages_list)
                            {
                                MailSend(messages_p);
                                // 10件以上送る場合はメール攻撃と判定されないよう1分間待機させる
                                if (messages_list.Count() > 1)
                                {
                                    Thread.Sleep(60);
                                }
                            }

                            // カーソルを通常状態に戻す
                            Mouse.OverrideCursor = null;
                        }

                        MessageBox.Show("メール送信処理が終了しました。", "情報", MessageBoxButton.OK, MessageBoxImage.Information);

                    }
                    else
                    {
                        MessageBox.Show("宛先リストが想定フォーマットと異なるため\nメールは送信できませんでした。", "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                    }
                }
            }
            catch (IOException ex)
            {
                // カーソルを通常状態に戻す
                Mouse.OverrideCursor = null;

                MessageBox.Show("指定したファイルが開かれているか、見つかりません。\n\n" + ex.Message, "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }
            catch (Exception ex)
            {
                // カーソルを通常状態に戻す
                Mouse.OverrideCursor = null;

                MessageBox.Show("メール送信処理でエラーが発生しました。\n\n" + ex.Message, "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }
        }
        #endregion

        #region メール送信メソッド
        private void MailSend(MimeKit.MimeMessage[] messages)
        {
            // エラー発生時の宛先表示用
            string strTo = string.Empty;

            try
            {
                using (var client = new MailKit.Net.Smtp.SmtpClient())
                {
                    System.Net.ServicePointManager.SecurityProtocol =
                    System.Net.SecurityProtocolType.Tls12 | System.Net.SecurityProtocolType.Tls11;

                    client.Connect(strSmtp, int.Parse(strPort), SecureSocketOptions.SslOnConnect);
                    client.Authenticate(strUserid, strPassword);
                    foreach (var message in messages)
                    {
                        strTo = message.To.ToString();
                        client.Send(message);
                        Task.Delay(1000);
                    }
                    client.DisconnectAsync(true);
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show("メール送信でエラーが発生しました。\n" +
                                "宛先：" + strTo + "\n" +
                                "\nエラー内容：" + ex.Message,
                                "エラー", MessageBoxButton.OK, MessageBoxImage.Error);

                // カーソルを通常状態に戻す
                Mouse.OverrideCursor = null;
            }
        }
        #endregion

        #region メール設定取得メソッド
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
                            strSendname = reader["sendname"].ToString();
                            strSendaddress = reader["sendaddress"].ToString();
                            strTitle = reader["title"].ToString();
                            strSmtp = reader["smtp"].ToString();
                            strPort = reader["port"].ToString();
                            strUserid = reader["userid"].ToString();
                            strPassword = reader["password"].ToString();
                            strMailtext = reader["mailtext"].ToString();
                        }
                    }
                }

                connection.Close();
            }
        }
        #endregion

        #region 添付なしチェックボックスチェックイベント
        private void chkNottmp_Checked(object sender, RoutedEventArgs e)
        {
            if((bool)chkAnothertmp.IsChecked)
            {
                chkAnothertmp.IsChecked = false;
            }
        }
        #endregion

        #region 別ファイル添付チェックボックスチェックイベント
        private void chkAnothertmp_Checked(object sender, RoutedEventArgs e)
        {
            if ((bool)chkNottmp.IsChecked)
            {
                chkNottmp.IsChecked = false;
            }
        }
        #endregion
    }
}