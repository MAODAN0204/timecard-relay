using System;
using System.Text;
using System.Windows.Forms;

using System.IO;
using System.Data.SqlClient;
using System.Data;

using NPOI.HSSF.UserModel;
using NPOI.HSSF.Util;
using NPOI.SS.UserModel;
using System.Collections.Generic;


namespace Attendance
{
    public partial class Form1 : Form
    {
        private string cs = "Data Source = it1; Initial Catalog = neotecdb; User ID = neotec; Password = 8G43kgh";
        private string exportPath = Path.Combine(Application.StartupPath, "export");
        private string year = "";
        private string month = "";
        private int workday = 0;
        private DateTime StartDate = new DateTime(2000, 1, 1);
        private DateTime EndDate = new DateTime(2000, 1, 1);

        public Form1()
        {
            InitializeComponent();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            OpenFileDialog OpenFileDialog1 = new OpenFileDialog();
            OpenFileDialog1.Multiselect = false;//不可複選檔案
            OpenFileDialog1.Filter = "TXT Files|*.txt;";
            year = "";
            month = "";
            workday = 0;
            StartDate = new DateTime(2000, 1, 1);
            EndDate = new DateTime(2000, 1, 1);

            if (OpenFileDialog1.ShowDialog() == DialogResult.OK)
            {
                textBox1.Text = "";

                textBox1.Text = OpenFileDialog1.FileName;
                button2.Enabled = button3.Enabled = true;
                //textBox2.Text= Path.GetFileNameWithoutExtension(OpenFileDialog1.FileName).Substring(5,4)+ Path.GetFileNameWithoutExtension(OpenFileDialog1.FileName).Substring(9, 2);
                year = Path.GetFileNameWithoutExtension(OpenFileDialog1.FileName).Substring(5, 4);
                month = Path.GetFileNameWithoutExtension(OpenFileDialog1.FileName).Substring(9, 2);
                StartDate = StartDate.AddYears(Int32.Parse(year) - 2000).AddMonths(Int32.Parse(month) - 1);
                EndDate = EndDate.AddYears(Int32.Parse(year) - 2000).AddMonths(Int32.Parse(month)).AddDays(-1);
            }
            //計算工作日
            for (int i = 1; i <= DateTime.DaysInMonth(Int32.Parse(year), Int32.Parse(month)); i++)
            {
                DateTime dt = new DateTime(Int32.Parse(year), Int32.Parse(month), i);
                if (dt.DayOfWeek.GetHashCode() > 0 & dt.DayOfWeek.GetHashCode() < 6)
                    workday += 1;
            }

            //sql
            SqlConnection Conn = new SqlConnection(cs);
            SqlDataReader dr = null;
            String sqlstr = null;
            Conn.Open();//連結DB

            //查出節日
            sqlstr = "SELECT COUNT(sn)holidays FROM[hr_holiday] where year([holiday_date]) = " + year + " and month([holiday_date]) = " + month;
            SqlCommand cmd = new SqlCommand(sqlstr, Conn);
            try     //==== 以下程式，只放「執行期間」的指令！===================
            {

                dr = cmd.ExecuteReader();//執行SQL，取出資料
                if (dr.HasRows)//如果有資料
                {
                    dr.Read();
                    //textBox1.Text += dr["personid"].ToString() + "\r\n" + dr["email"].ToString() + "\r\n";
                    workday -= Int32.Parse(dr["holidays"].ToString());
                }
            }
            catch (Exception ex)
            {   //---- 如果程式有錯誤或是例外狀況，將執行這一段
                Console.WriteLine("Error Message----  " + ex.ToString());
            }
            finally
            {
                if (dr != null)
                {
                    cmd.Cancel();
                    dr.Close();
                }
            }
        }
        private void button2_Click(object sender, EventArgs e)
        {
            String line = "";
            //讀取檔案
            FileStream fs = new FileStream(textBox1.Text, FileMode.Open);
            using (StreamReader ADEF = new StreamReader(fs, Encoding.Default))
            {
                //string temp;
                string[] ReadLine_Array = ADEF.ReadLine().Split(',');
                year = "20" + ReadLine_Array[1].Substring(0, 2);
                month = ReadLine_Array[1].Substring(2, 2);

                SqlConnection Conn = new SqlConnection(cs);
                //刪除該月舊資料
                string strMsgDelete = @"DELETE FROM [dutty_rec] WHERE year(rcdate) = " + year + " and month(rcdate) = " + month + " ";
                Conn.Open();//連結DB
                SqlCommand cmd = new SqlCommand(strMsgDelete, Conn);
                cmd.ExecuteNonQuery();//執行

                //回到檔案開頭位置
                ADEF.DiscardBufferedData();
                ADEF.BaseStream.Seek(0, SeekOrigin.Begin);
                ADEF.BaseStream.Position = 0;
                //新增資料至SQL
                string strMsgInsert = @"INSERT INTO [dutty_rec] "
                                    + "([dept],[rcdate],[week],[empname],[nickname],[cardno],[rctime],[empno],[hostno]) "
                                    + "VALUES(@value0, @value1, @value2, @value3,@value4, @value5, @value6, @value7, @value8) ";
                cmd = new SqlCommand(strMsgInsert, Conn);
                //cmd.Parameters.Clear();
                //塞C#參數到SQL語法中的參數
                cmd.Parameters.Add("@value0", SqlDbType.VarChar);
                cmd.Parameters.Add("@value1", SqlDbType.VarChar);
                cmd.Parameters.Add("@value2", SqlDbType.Int);
                cmd.Parameters.Add("@value3", SqlDbType.VarChar);
                cmd.Parameters.Add("@value4", SqlDbType.VarChar);
                cmd.Parameters.Add("@value5", SqlDbType.VarChar);
                cmd.Parameters.Add("@value6", SqlDbType.DateTime);
                cmd.Parameters.Add("@value7", SqlDbType.VarChar);
                cmd.Parameters.Add("@value8", SqlDbType.VarChar);

                try
                {
                    line = ADEF.ReadLine();
                    while (line != null)
                    {
                        ReadLine_Array = line.Split(',');

                        cmd.Parameters["@value0"].Value = ReadLine_Array[0];//dept 部門英文代號
                        cmd.Parameters["@value1"].Value = "20" + ReadLine_Array[1];//rcdate 打卡日期
                        cmd.Parameters["@value2"].Value = ReadLine_Array[2];//week    星期幾，周一=1，周日=7
                        cmd.Parameters["@value3"].Value = ReadLine_Array[3];//empname 中文名字
                        cmd.Parameters["@value4"].Value = ReadLine_Array[4];//nickname    英文名字
                        cmd.Parameters["@value5"].Value = ReadLine_Array[5];//cardno  卡片編號
                        //cmd.Parameters["@value6"].Value = DateTime.ParseExact("20" + ReadLine_Array[1] + ReadLine_Array[6], "yyyyMMddHH:mm:ss", null);//rctime  打卡時間
                        cmd.Parameters["@value6"].Value = DateTime.ParseExact("19000101" + ReadLine_Array[6], "yyyyMMddHH:mm:ss", null);//rctime  打卡時間
                        cmd.Parameters["@value7"].Value = ReadLine_Array[7];//empno   工號
                        cmd.Parameters["@value8"].Value = ReadLine_Array[8];//hostno  打卡地點
                        cmd.ExecuteNonQuery();
                        line = ADEF.ReadLine();
                    }
                }
                catch (IOException e1)
                {
                    Console.WriteLine("Exception caught: {0}", e1);
                }
                catch (NullReferenceException e2)
                {
                    Console.WriteLine("Exception caught: {0}", e2);
                }
                catch (FormatException e3)
                {
                    Console.WriteLine("Exception caught: {0}", e3);
                }

                //修正部門名稱
                string strMsgUpdate = @"update dutty_rec " +
                                "set dept=(select d.edeptname from dept d,employee e where e.dept_id=d.dept_id and e.empid= empno) " +
                                "where year(rcdate) = " + year + " and month(rcdate) = " + month + " ";
                cmd = new SqlCommand(strMsgUpdate, Conn);
                cmd.ExecuteNonQuery();
                //刪除該月舊資料
                strMsgDelete = @"DELETE FROM [dutty_daily] WHERE year(rcdate) = " + year + " and month(rcdate) = " + month + " ";
                cmd = new SqlCommand(strMsgDelete, Conn);
                cmd.ExecuteNonQuery();//執行

                //寫入
                strMsgInsert = @"INSERT INTO [dutty_daily] "
                                    + "([empno],[dept],[empname],[nickname],[rcdate],[week],[rtime],[ltime],[r_status],[r_latetime],[l_status],[l_earlytime],[normaltime],[holidaytime]) "
                                    + "select empno, dept, empname, nickname, rcdate, week, min(rctime)rtime, max(rctime) ltime, "
                                    + "case when(week between 1 and 5) then(case when  min(rctime) > '08:30:00' then 'late' else 'ok' end) else '' end  r_status, "
                                    + "case when(week between 1 and 5) then(case when  min(rctime) > '08:30:00' then min(rctime) - convert(datetime, '08:30:00') else '' end) else '' end r_latetime, "
                                    + "case when(week between 1 and 5) then(case when(max(rctime) < '17:30:00')then 'early' else (case when max(rctime) > '18:00:00' then 'overtime' else '' end) end ) else '' end l_status, "
                                    + "case when(week between 1 and 5) then(case when(max(rctime) < '17:30:00')then(convert(datetime, '17:30:00') - max(rctime)) else '' end) else '' end l_earlytime, "
                                    + "case when(week between 1 and 5) then(case when max(rctime) > '18:00:00' then(max(rctime) - convert(datetime, '18:00:00')) else '' end)  else '' end normaltime, "
                                    + "case when(week between 6 and 7) then max(rctime) - min(rctime) else '' end holidaytime "
                                    + "from dutty_rec "
                                    + "where year(rcdate) = " + year + " and month(rcdate) = " + month + " "
                                    + "GROUP BY empno, dept, empname, nickname, rcdate, week "
                                    + "order by rcdate, dept, empno ";
                cmd = new SqlCommand(strMsgInsert, Conn);
                cmd.ExecuteNonQuery();

                //修正遲到和早退 - 合併邏輯避免覆蓋
                //處理請假和外出扣除遲到問題（合併判斷，避免邏輯覆蓋）
                strMsgUpdate = @"update dutty_daily "//遲到扣掉請假和外出
                                + "set r_status = (CASE "
                                + "    WHEN EXISTS (SELECT 1 FROM [dbo].[hr_absence] "
                                + "                 WHERE applicant = empno "
                                + "                 AND ([hr_absence].[status]='Approve' OR [hr_absence].[status]='Processing1' OR [hr_absence].[status]='Processing2') "
                                + "                 AND CONVERT(datetime, rcdate, 112) BETWEEN CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, CONVERT(char, end_time, 112), 112) "
                                + "                 AND ( "
                                + "                     (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(char, start_time, 108) <= '08:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, end_time, 112), 112) AND CONVERT(char, end_time, 108) >= '08:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) > CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, rcdate, 112) < CONVERT(datetime, CONVERT(char, end_time, 112), 112)) "
                                + "                 )) "
                                + "    THEN 'ok' "
                                + "    WHEN EXISTS (SELECT 1 FROM [dbo].[hr_leave] "
                                + "                 LEFT JOIN [hr_leave_member] ON [hr_leave].sn = [hr_leave_member].leave_sn "
                                + "                 WHERE ([hr_leave].applicant = empno OR [hr_leave_member].empid = empno) "
                                + "                 AND ([hr_leave].[status]='Approve' OR [hr_leave].[status]='Processing1' OR [hr_leave].[status]='Processing2' OR [hr_leave].[status]='NoCard') "
                                + "                 AND CONVERT(datetime, rcdate, 112) BETWEEN CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, CONVERT(char, end_time, 112), 112) "
                                + "                 AND ( "
                                + "                     (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(char, start_time, 108) <= '08:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, end_time, 112), 112) AND CONVERT(char, end_time, 108) >= '08:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) > CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, rcdate, 112) < CONVERT(datetime, CONVERT(char, end_time, 112), 112)) "
                                + "                 )) "
                                + "    THEN 'ok' "
                                + "    WHEN rtime > '08:30:00' THEN 'late' "
                                + "    ELSE 'ok' "
                                + "END), "
                                + "r_latetime = (CASE "
                                + "    WHEN EXISTS (SELECT 1 FROM [dbo].[hr_absence] "
                                + "                 WHERE applicant = empno "
                                + "                 AND ([hr_absence].[status]='Approve' OR [hr_absence].[status]='Processing1' OR [hr_absence].[status]='Processing2') "
                                + "                 AND CONVERT(datetime, rcdate, 112) BETWEEN CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, CONVERT(char, end_time, 112), 112) "
                                + "                 AND ( "
                                + "                     (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(char, start_time, 108) <= '08:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, end_time, 112), 112) AND CONVERT(char, end_time, 108) >= '08:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) > CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, rcdate, 112) < CONVERT(datetime, CONVERT(char, end_time, 112), 112)) "
                                + "                 )) "
                                + "    THEN '' "
                                + "    WHEN EXISTS (SELECT 1 FROM [dbo].[hr_leave] "
                                + "                 LEFT JOIN [hr_leave_member] ON [hr_leave].sn = [hr_leave_member].leave_sn "
                                + "                 WHERE ([hr_leave].applicant = empno OR [hr_leave_member].empid = empno) "
                                + "                 AND ([hr_leave].[status]='Approve' OR [hr_leave].[status]='Processing1' OR [hr_leave].[status]='Processing2' OR [hr_leave].[status]='NoCard') "
                                + "                 AND CONVERT(datetime, rcdate, 112) BETWEEN CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, CONVERT(char, end_time, 112), 112) "
                                + "                 AND ( "
                                + "                     (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(char, start_time, 108) <= '08:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, end_time, 112), 112) AND CONVERT(char, end_time, 108) >= '08:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) > CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, rcdate, 112) < CONVERT(datetime, CONVERT(char, end_time, 112), 112)) "
                                + "                 )) "
                                + "    THEN '' "
                                + "    WHEN rtime > '08:30:00' THEN rtime - CONVERT(datetime, '08:30:00') "
                                + "    ELSE '' "
                                + "END) "
                                + "WHERE year(rcdate) = " + year + " AND month(rcdate) = " + month + " AND week BETWEEN 1 AND 5 "
                                //早退扣掉請假和外出（合併判斷，避免邏輯覆蓋）
                                + "update dutty_daily "
                                + "set l_status = (CASE "
                                + "    WHEN EXISTS (SELECT 1 FROM [dbo].[hr_absence] "
                                + "                 WHERE applicant = empno "
                                + "                 AND ([hr_absence].[status]='Approve' OR [hr_absence].[status]='Processing1' OR [hr_absence].[status]='Processing2') "
                                + "                 AND CONVERT(datetime, rcdate, 112) BETWEEN CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, CONVERT(char, end_time, 112), 112) "
                                + "                 AND ( "
                                + "                     (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(char, start_time, 108) <= '17:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, end_time, 112), 112) AND CONVERT(char, end_time, 108) >= '17:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) > CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, rcdate, 112) < CONVERT(datetime, CONVERT(char, end_time, 112), 112)) "
                                + "                 )) "
                                + "    THEN (CASE WHEN ltime > '18:00:00' THEN 'overtime' ELSE '' END) "
                                + "    WHEN EXISTS (SELECT 1 FROM [dbo].[hr_leave] "
                                + "                 LEFT JOIN [hr_leave_member] ON [hr_leave].sn = [hr_leave_member].leave_sn "
                                + "                 WHERE ([hr_leave].applicant = empno OR [hr_leave_member].empid = empno) "
                                + "                 AND ([hr_leave].[status]='Approve' OR [hr_leave].[status]='Processing1' OR [hr_leave].[status]='Processing2' OR [hr_leave].[status]='NoCard') "
                                + "                 AND CONVERT(datetime, rcdate, 112) BETWEEN CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, CONVERT(char, end_time, 112), 112) "
                                + "                 AND ( "
                                + "                     (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(char, start_time, 108) <= '17:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, end_time, 112), 112) AND CONVERT(char, end_time, 108) >= '17:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) > CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, rcdate, 112) < CONVERT(datetime, CONVERT(char, end_time, 112), 112)) "
                                + "                 )) "
                                + "    THEN (CASE WHEN ltime > '18:00:00' THEN 'overtime' ELSE '' END) "
                                + "    WHEN ltime < '17:30:00' THEN 'early' "
                                + "    WHEN ltime > '18:00:00' THEN 'overtime' "
                                + "    ELSE '' "
                                + "END), "
                                + "l_earlytime = (CASE "
                                + "    WHEN EXISTS (SELECT 1 FROM [dbo].[hr_absence] "
                                + "                 WHERE applicant = empno "
                                + "                 AND ([hr_absence].[status]='Approve' OR [hr_absence].[status]='Processing1' OR [hr_absence].[status]='Processing2') "
                                + "                 AND CONVERT(datetime, rcdate, 112) BETWEEN CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, CONVERT(char, end_time, 112), 112) "
                                + "                 AND ( "
                                + "                     (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(char, start_time, 108) <= '17:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, end_time, 112), 112) AND CONVERT(char, end_time, 108) >= '17:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) > CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, rcdate, 112) < CONVERT(datetime, CONVERT(char, end_time, 112), 112)) "
                                + "                 )) "
                                + "    THEN '' "
                                + "    WHEN EXISTS (SELECT 1 FROM [dbo].[hr_leave] "
                                + "                 LEFT JOIN [hr_leave_member] ON [hr_leave].sn = [hr_leave_member].leave_sn "
                                + "                 WHERE ([hr_leave].applicant = empno OR [hr_leave_member].empid = empno) "
                                + "                 AND ([hr_leave].[status]='Approve' OR [hr_leave].[status]='Processing1' OR [hr_leave].[status]='Processing2' OR [hr_leave].[status]='NoCard') "
                                + "                 AND CONVERT(datetime, rcdate, 112) BETWEEN CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, CONVERT(char, end_time, 112), 112) "
                                + "                 AND ( "
                                + "                     (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(char, start_time, 108) <= '17:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) = CONVERT(datetime, CONVERT(char, end_time, 112), 112) AND CONVERT(char, end_time, 108) >= '17:30:00') "
                                + "                     OR (CONVERT(datetime, rcdate, 112) > CONVERT(datetime, CONVERT(char, start_time, 112), 112) AND CONVERT(datetime, rcdate, 112) < CONVERT(datetime, CONVERT(char, end_time, 112), 112)) "
                                + "                 )) "
                                + "    THEN '' "
                                + "    WHEN ltime < '17:30:00' THEN CONVERT(datetime, '17:30:00') - ltime "
                                + "    ELSE '' "
                                + "END) "
                                + "WHERE year(rcdate) = " + year + " AND month(rcdate) = " + month + " AND week BETWEEN 1 AND 5 "
                                //修正節日加班
                                + "update dutty_daily "
                                + "set r_status = '', r_latetime = 0, l_status = '', l_earlytime = 0, normaltime = 0, holidaytime = ltime - rtime "
                                + "from [dbo].[hr_holiday] "
                                + "INNER JOIN[dbo].[dutty_daily] ON holiday_date = convert(datetime, rcdate, 112) "
                                + "where year(holiday_date) = " + year + " and month(holiday_date) = " + month + " ";


                cmd = new SqlCommand(strMsgUpdate, Conn);
                cmd.ExecuteNonQuery();

                //修正遲到、早退
                //若請假只有一天時



                //刪除該月舊資料
                strMsgDelete = @"DELETE FROM [dutty_mon] WHERE yyyymm = '" + year + month + "' ";
                cmd = new SqlCommand(strMsgDelete, Conn);
                cmd.ExecuteNonQuery();//執行
                //寫入
                strMsgInsert = "insert into dutty_mon "
                    + "(empno,dept,empname,nickname,realworkday,needworkday,latetimes,lateMinute,earlytimes,earlyMinute,n_overtimes,n_overMinute,h_overtimes,h_overMinute,yyyymm) "
                    + "select empno,dept,empname,nickname,count(sn) realworkday, "
                    + workday + ", "
                    + "sum( case when r_status='late' then 1 else 0 end) latetimes, "
                    + "sum( datediff(minute,0,r_latetime )) lateMinute, "
                    + "sum( case when l_status='early' then 1 else 0 end) earlytimes, "
                    + "sum( datediff(minute,0,l_earlytime )) earlyMinute, "
                    + "sum( case when l_status='overtime' then 1 else 0 end) n_overtimes, "
                    + "sum( datediff(minute,0,normaltime )) n_overMinute, "
                    //+ "sum( case when week between 6 and 7 then 1 else 0 end) h_overtimes, "
                    + "sum( case when holidaytime > 0 then 1 else 0 end) h_overtimes, "
                    + "sum( datediff(minute,0,holidaytime )) h_overMinute , "
                    + "substring(rcdate,1,6) yyyymm "
                    + "from dutty_daily "
                    + "where year(rcdate) = " + year + " and month(rcdate) = " + month + " "
                    + "group by empno,dept,empname,nickname,substring(rcdate,1,6)";
                cmd = new SqlCommand(strMsgInsert, Conn);
                cmd.ExecuteNonQuery();

                //關閉資料庫
                Conn.Close();
                Conn.Dispose();

                ADEF.Close();
                fs.Close();

                MessageBox.Show(year + month + "匯入完成！");
            }


        }

        private void button3_Click(object sender, EventArgs e)
        {
            /*
            SaveFileDialog sfd = new SaveFileDialog();//彈出另存視窗
            sfd.Filter = "Excel 97-2003活頁簿|*.xls";
            //sfd.FileName = DateTime.Now.ToString("yyyyMMdd");
            sfd.FileName = year.ToString() + month.ToString() + "_all";
            if (sfd.ShowDialog() == DialogResult.OK)
            {
                string filename = sfd.FileName;
            }
            */
            ExportDept("all");
            ExportDept("ENG");
            ExportDept("QA");
            ExportDept("RD1");
            ExportDept("RD2");
            ExportDept("Sales");
            ExportDept("Marketing");

            MessageBox.Show("匯出完成！");
        }
        Dictionary<string, int> nologs = new Dictionary<string, int>();
        private void ExportDept(string dept)
        {
            string filename = System.Windows.Forms.Application.StartupPath + "\\" + year.ToString() + month.ToString();
            //建立物件  

            // 智能查找模板檔案
            string templatePath = "";

            // 嘗試多個可能的路徑
            string[] possiblePaths = {
                Path.Combine(Application.StartupPath, "template.xls"),
                Path.Combine(Path.GetDirectoryName(Path.GetDirectoryName(Application.StartupPath)), "template.xls"),
                @"C:\Users\chuanhsu\Desktop\workspace\workspace\C#\Attendance\Attendance\template.xls"
            };

            foreach (string path in possiblePaths)
            {
                if (File.Exists(path))
                {
                    templatePath = path;
                    break;
                }
            }

            if (string.IsNullOrEmpty(templatePath))
                throw new FileNotFoundException("找不到 template.xls 檔案！");

            FileStream fs2 = new FileStream(templatePath, FileMode.Open);
            HSSFWorkbook workbook = new HSSFWorkbook(fs2);
            HSSFSheet sheet1 = (HSSFSheet)workbook.GetSheet("Daily");
            HSSFSheet sheet2 = (HSSFSheet)workbook.GetSheet("Summary");
            //workbook.CreateSheet("試算表A");



            SqlConnection Conn = new SqlConnection(cs);
            SqlDataReader dr = null;
            String sqlstr = null;
            //打卡紀錄查詢
            sqlstr = "declare @StartDate datetime, @EndDate datetime"
                    + " select @StartDate='" + StartDate.ToShortDateString() + "',@EndDate ='" + EndDate.ToShortDateString() + "'"

                    + " ;with workdays as (select workdays=@StartDate union all select workdays+1 from workdays where workdays<@EndDate)"
                    + "SELECT c.empid,edeptname,c.enamc,nickname,convert(varchar(10),c.workdays,112) [UserDate],DATEPART(WEEKDAY, c.workdays-1) week,"
                    + "convert(varchar(12), rtime, 108) rtime,convert(varchar(12), ltime, 108) ltime,"
                    + "r_status,convert(varchar(12), r_latetime, 108) r_latetime,l_status,"
                    + "case when l_status = 'early' then convert(varchar(12), l_earlytime, 108) else '' end l_earlytime,"
                    + "case when l_status = 'overtime' then convert(varchar(12), normaltime, 108) else '' end normaltime,"
                    + "case when week in (6,7) OR holidaytime>0 then convert(varchar(12), holidaytime, 108) else '' end holidaytime"
                    //節日+請假時數欄位
                    + " ,isnull(STUFF((select ',\n' + absence_type + ' ' + SUBSTRING(convert(varchar, start_time, 120), 6, 11) + ' ~ ' + SUBSTRING(convert(varchar, end_time, 120), 6, 11)"
                    + " from[dbo].[hr_absence]"
                    + " where[hr_absence].applicant =c.empid"
                    + " and([hr_absence].[status] = 'Approve' or [hr_absence].[status] = 'Processing1' or [hr_absence].[status] = 'Processing2')"
                    + " and(convert(varchar(12), [hr_absence].start_time, 112) =convert(varchar(10),c.workdays,112)"
                    + " or c.workdays BETWEEN [hr_absence].start_time AND [hr_absence].end_time)"
                    + " FOR XML PATH('')),1,1,''),isnull([hr_holiday].note,'')) absence"
                    //外出時數欄位
                    + " ,isnull(STUFF((select ',\n' + [hr_leave].[target] + ' ' + SUBSTRING(convert(varchar, start_time, 120), 6, 11) + ' ~ ' + SUBSTRING(convert(varchar, end_time, 120), 6, 11)"
                    + " from[dbo].[hr_leave]"
                    + " left join [hr_leave_member] ON [hr_leave].sn=[hr_leave_member].leave_sn"
                    + " where([hr_leave].applicant =c.empid or [hr_leave_member].empid=c.empid)"
                    + " and([hr_leave].[status] = 'Approve' or [hr_leave].[status] = 'Processing1' or [hr_leave].[status] = 'Processing2' or [hr_leave].[status]='NoCard')"
                    + " and(convert(varchar(12), [hr_leave].start_time, 112) =convert(varchar(10),c.workdays,112)"
                    + " or c.workdays BETWEEN [hr_leave].start_time AND [hr_leave].end_time)"
                    + " FOR XML PATH('')),1,1,''),'') leave"

                    + " from (Select a.workdays,empid,enamc,edeptname from workdays a,[employee]"
                    + " INNER JOIN [dept] ON [employee].dept_id=[dept].dept_id"
                    + " where [employee].leavedate='' AND (emptype='0' OR emptype='2')";
            if (dept != "all")
            {
                sqlstr += " and edeptname='" + dept + "'";
            }
            sqlstr += " )c left join [dutty_daily] on c.empid=[dutty_daily].empno and c.workdays=CONVERT(datetime ,[dutty_daily].rcdate ,112 )"
                 + " left join [hr_holiday] on c.workdays=holiday_date"
                 + " where DATEPART(WEEKDAY, c.workdays-1)< 6 OR(DATEPART(WEEKDAY, c.workdays - 1) >= 6 and rtime > 0)"
                 + " ORDER BY edeptname,c.empid+0,workdays";


            //+ " where year(rcdate) = " + year + " and month(rcdate) = " + month

            SqlCommand cmd = new SqlCommand(sqlstr, Conn);

            try     //==== 以下程式，只放「執行期間」的指令！===================
            {
                Conn.Open();//連結DB
                dr = cmd.ExecuteReader();//執行SQL，取出資料

                if (dr.HasRows)//如果有資料
                {
                    HSSFCellStyle style_red = (HSSFCellStyle)workbook.CreateCellStyle();
                    HSSFFont font_red = (HSSFFont)workbook.CreateFont();
                    font_red.Color = NPOI.HSSF.Util.HSSFColor.Red.Index;    //字的顏色
                    style_red.SetFont(font_red);
                    style_red.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Center;//置中
                    style_red.BorderBottom = NPOI.SS.UserModel.BorderStyle.Thin;//框線
                    style_red.BorderLeft = NPOI.SS.UserModel.BorderStyle.Thin;
                    style_red.BorderRight = NPOI.SS.UserModel.BorderStyle.Thin;
                    style_red.BorderTop = NPOI.SS.UserModel.BorderStyle.Thin;
                    style_red.WrapText = true;

                    HSSFCellStyle style_blue = (HSSFCellStyle)workbook.CreateCellStyle();
                    HSSFFont font_blue = (HSSFFont)workbook.CreateFont();
                    font_blue.Color = NPOI.HSSF.Util.HSSFColor.Blue.Index;    //字的顏色
                    style_blue.SetFont(font_blue);
                    style_blue.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Center;//置中
                    style_blue.BorderBottom = NPOI.SS.UserModel.BorderStyle.Thin;//框線
                    style_blue.BorderLeft = NPOI.SS.UserModel.BorderStyle.Thin;
                    style_blue.BorderRight = NPOI.SS.UserModel.BorderStyle.Thin;
                    style_blue.BorderTop = NPOI.SS.UserModel.BorderStyle.Thin;

                    HSSFCellStyle style_blackY = (HSSFCellStyle)workbook.CreateCellStyle();
                    HSSFFont font_blackY = (HSSFFont)workbook.CreateFont();
                    font_blackY.Color = NPOI.HSSF.Util.HSSFColor.Blue.Index;    //字的顏色
                    style_blackY.SetFont(font_blackY);
                    style_blackY.FillForegroundColor = NPOI.HSSF.Util.HSSFColor.Yellow.Index;//設定背景色
                    style_blackY.FillPattern = NPOI.SS.UserModel.FillPattern.SolidForeground;
                    style_blackY.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Center;//置中
                    style_blackY.BorderBottom = NPOI.SS.UserModel.BorderStyle.Thin;//框線
                    style_blackY.BorderLeft = NPOI.SS.UserModel.BorderStyle.Thin;
                    style_blackY.BorderRight = NPOI.SS.UserModel.BorderStyle.Thin;
                    style_blackY.BorderTop = NPOI.SS.UserModel.BorderStyle.Thin;

                    int rowIndex = 2;
                    string temp1 = "";
                    int nolog = 0;

                    while (dr.Read())
                    {
                        for (int i = 0; i < dr.FieldCount; i++)//橫的每一格
                        {
                            sheet1.GetRow(rowIndex).GetCell(i).SetCellValue(dr.GetValue(i).ToString());
                            if (i == 8)
                            {
                                if (dr.GetValue(i).ToString() == "late")
                                {
                                    sheet1.GetRow(rowIndex).GetCell(i).CellStyle = style_red;
                                    sheet1.GetRow(rowIndex).GetCell(i + 1).CellStyle = style_red;
                                }
                                else if (dr.GetValue(i).ToString() == "")
                                {
                                    sheet1.GetRow(rowIndex).GetCell(i + 5).CellStyle = style_blue;
                                }
                            }
                            else if (i == 10)
                            {
                                if (dr.GetValue(i).ToString() == "early")
                                {
                                    sheet1.GetRow(rowIndex).GetCell(i).CellStyle = style_red;
                                    sheet1.GetRow(rowIndex).GetCell(i + 1).CellStyle = style_red;
                                }
                                else if (dr.GetValue(i).ToString() == "overtime")
                                {
                                    sheet1.GetRow(rowIndex).GetCell(i).CellStyle = style_blue;
                                    sheet1.GetRow(rowIndex).GetCell(i + 2).CellStyle = style_blue;
                                }
                            }
                            if (i == 14 || i == 15)
                                if (dr.GetValue(i).ToString() != "")
                                {
                                    sheet1.GetRow(rowIndex).GetCell(i).CellStyle = style_red;
                                    string[] temp = dr.GetValue(i).ToString().Split(",".ToCharArray());//用','切割看出現幾個string
                                    sheet1.GetRow(rowIndex).HeightInPoints = temp.Length * (float)19.5;
                                }
                            if (i == 6)//上班時間&請假&外出 都是空值時無紀錄天數(nolog)+1
                                if (dr.GetValue(i).ToString() == "" && dr.GetValue(i + 8).ToString() == "" && dr.GetValue(i + 9).ToString() == "")
                                {

                                    if (dept == "all")
                                    {
                                        if (dr.GetValue(0).ToString() == temp1)
                                            nolog += 1;
                                        else
                                        {
                                            if (temp1 != "")
                                            {
                                                //textBox2.Text += temp1 + "次數" + nolog.ToString() + "\r\n";
                                                nologs.Add(temp1, nolog);
                                            }
                                            nolog = 1;
                                            temp1 = dr.GetValue(0).ToString();
                                        }
                                    }
                                    sheet1.GetRow(rowIndex).GetCell(i - 2).CellStyle = style_blackY;
                                    sheet1.GetRow(rowIndex).GetCell(i - 3).CellStyle = style_blackY;
                                    sheet1.GetRow(rowIndex).GetCell(i - 4).CellStyle = style_blackY;
                                    sheet1.GetRow(rowIndex).GetCell(i - 5).CellStyle = style_blackY;
                                    sheet1.GetRow(rowIndex).GetCell(i - 6).CellStyle = style_blackY;
                                }


                        }
                        rowIndex++;
                    }
                    if (dept == "all" && temp1 != "")
                    {
                        nologs.Add(temp1, nolog);
                    }
                    //sheet1.AutoSizeColumn(0);//自動調整欄寬   好像沒用
                    //sheet1.ShiftRows(3, sheet1.LastRowNum, -1);
                }
            }
            catch (Exception ex)
            {   //---- 如果程式有錯誤或是例外狀況，將執行這一段
                Console.WriteLine("Error Message----  " + ex.ToString());
            }
            finally
            {
                if (dr != null)
                {
                    cmd.Cancel();
                    dr.Close();
                }
                /*
                if (Conn.State == ConnectionState.Open)
                {
                    Conn.Close();
                    Conn.Dispose();
                }*/
            }
            if (dept == "all")
            {
                //更新曠職天數
                string strMsgUpdate = @"update dutty_mon set nolog=0 where yyyymm = '" + year + month + "' ";
                cmd = new SqlCommand(strMsgUpdate, Conn);
                cmd.ExecuteNonQuery();

                foreach (var OneItem in nologs)
                {
                    //更新曠職天數
                    strMsgUpdate = @"update dutty_mon set nolog=" + OneItem.Value + " " +
                                    "where empno='" + OneItem.Key + "' and yyyymm = '" + year + month + "' ";
                    cmd = new SqlCommand(strMsgUpdate, Conn);
                    cmd.ExecuteNonQuery();
                    textBox2.Text += OneItem.Key + "次數" + OneItem.Value + "test=" + year + month + "\r\n";
                }
            }

            dr = null;
            sqlstr = null;
            //所有人月份統計
            sqlstr = "select empno,dept,empname,nickname,needworkday,realworkday,"
                    + " latetimes, convert(varchar, lateMinute / 60) + ':' + convert(varchar, lateMinute % 60) lateMinute,"
                    + " earlytimes, convert(varchar, earlyMinute / 60) + ':' + convert(varchar, earlyMinute % 60) earlyMinute,"
                    + " n_overtimes,convert(varchar, n_overMinute / 60) + ':' + convert(varchar, n_overMinute % 60) n_overMinute,"
                    + " h_overtimes, convert(varchar, h_overMinute / 60) + ':' + convert(varchar, h_overMinute % 60) h_overMinute"
                    + " ,isnull((select sum(off_hour) from[hr_absence]"
                    + " where[hr_absence].applicant = dutty_mon.empno and year(start_time) = " + year + " and month(start_time) = " + month
                    + " and([hr_absence].[status] = 'Approve' or [hr_absence].[status] = 'Processing1' or [hr_absence].[status] = 'Processing2')"
                    + " group by applicant),0)absence_h"
                    + " ,isnull((select sum(Off_hour) from[hr_leave]"
                    + " where[hr_leave].applicant = dutty_mon.empno and year(start_time) = " + year + " and month(start_time) = " + month
                    + " and([hr_leave].[status] = 'Approve' or [hr_leave].[status] = 'Processing1' or [hr_leave].[status] = 'Processing2')"
                    + " group by applicant),0)leave_h"
                    + " ,isnull(nolog,0) nolog"
                    + " from dutty_mon where empno > 0 and dept<>'' and yyyymm = '" + year + month + "'";
            if (dept != "all")
            {
                sqlstr += " and dept='" + dept + "'";
                if (dept == "Sales")
                    sqlstr += " and empno!='106306'";
            }
            sqlstr += " ORDER BY dept,empno + 0 ASC";
            cmd = new SqlCommand(sqlstr, Conn);
            try     //==== 以下程式，只放「執行期間」的指令！===================
            {
                //Conn.Open();//連結DB
                dr = cmd.ExecuteReader();//執行SQL，取出資料

                if (dr.HasRows)//如果有資料
                {
                    int rowIndex = 3;
                    while (dr.Read())
                    {
                        for (int i = 0; i < dr.FieldCount; i++)
                        {
                            //textBox2.Text += dr.GetValue(i + 1).ToString() + " ";
                            sheet2.GetRow(rowIndex).GetCell(i).SetCellValue(dr.GetValue(i).ToString());
                        }
                        //textBox2.Text += "\r\n";
                        rowIndex++;
                    }
                    //sheet1.RemoveRow(sheet1.GetRow(2));
                    sheet2.ShiftRows(3, sheet2.LastRowNum, -1);
                    sheet2.AutoSizeColumn(0);
                }
            }
            catch (Exception ex)
            {   //---- 如果程式有錯誤或是例外狀況，將執行這一段
                Console.WriteLine("Error Message----  " + ex.ToString());
            }
            finally
            {
                if (dr != null)
                {
                    cmd.Cancel();
                    dr.Close();
                }
                if (Conn.State == ConnectionState.Open)
                {
                    Conn.Close();
                    Conn.Dispose();
                }
            }
            //如果匯出路徑不存在就建立資料夾
            if (!Directory.Exists(exportPath))
                Directory.CreateDirectory(exportPath);
            //寫入檔案
            using (FileStream fs3 = new FileStream(
                Path.Combine(exportPath, year.ToString() + month.ToString() + "_" + dept + ".xls"),
                FileMode.OpenOrCreate))
            {
                workbook.Write(fs3);
            }
            //textBox2.Text = AppDomain.CurrentDomain.BaseDirectory + "\r\n";
        }
    }
}
