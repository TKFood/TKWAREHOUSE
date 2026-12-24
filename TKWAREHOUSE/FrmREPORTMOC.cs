using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using NPOI;
using NPOI.HPSF;
using NPOI.HSSF;
using NPOI.HSSF.UserModel;
using NPOI.POIFS;
using NPOI.Util;
using NPOI.HSSF.Util;
using NPOI.HSSF.Extractor;
using System.IO;
using System.Data.SqlClient;
using NPOI.SS.UserModel;
using System.Configuration;
using NPOI.XSSF.UserModel;
using System.Text.RegularExpressions;
using FastReport;
using FastReport.Data;
using TKITDLL;


namespace TKWAREHOUSE
{
    public partial class FrmREPORTMOC : Form
    {
        SqlConnection sqlConn = new SqlConnection();
        SqlCommand sqlComm = new SqlCommand();
        string connectionString;
        StringBuilder sbSql = new StringBuilder();
        StringBuilder sbSqlQuery = new StringBuilder();
        SqlDataAdapter adapter = new SqlDataAdapter();
        SqlCommandBuilder sqlCmdBuilder = new SqlCommandBuilder();
        SqlTransaction tran;
        SqlCommand cmd = new SqlCommand();
        DataSet ds = new DataSet();
        DataSet ds2 = new DataSet();
        string tablename = null;
        int rownum = 0;
        DataGridViewRow row;
        string SALSESID = null;
        int result;

        public Report report1 { get; private set; }
        public Report report2 { get; private set; }

        //設定品號合併桶數：目前選取的資料(修改/刪除用原值找資料)
        DataRow MERGEMB001_ROW = null;
        //設定品號合併桶數：最後一次帶過品名的品號，避免重複查詢
        string LAST_MB001 = "";
        string LAST_MERGEMB001 = "";
        //設定品號的包重量：目前選取的資料(修改/刪除用原值找資料)
        DataRow PACKAGEMB001_ROW = null;
        //設定品號的包重量：最後一次帶過品名的品號，避免重複查詢
        string LAST_PACKAGE_MB001 = "";

        public FrmREPORTMOC()
        {
            InitializeComponent();

            combobox2load();
        }

        #region FUNCTION
        public void combobox2load()
        {

            //connectionString = ConfigurationManager.ConnectionStrings["dberp"].ConnectionString;
            //sqlConn = new SqlConnection(connectionString);
            //String Sequel = "SELECT MD002,MD001 FROM [TK].dbo.CMSMD WHERE MD002 LIKE '新%' ORDER BY MD001";
            //SqlDataAdapter da = new SqlDataAdapter(Sequel, sqlConn);
            //DataTable dt = new DataTable();
            //sqlConn.Open();

            //dt.Columns.Add("MD001", typeof(string));
            //dt.Columns.Add("MD002", typeof(string));
            //da.Fill(dt);
            //comboBox2.DataSource = dt.DefaultView;
            //comboBox2.ValueMember = "MD001";
            //comboBox2.DisplayMember = "MD002";
            //sqlConn.Close();



        }

        public void SETFASTREPORT()
        { 
            string SQL;  
            string SQL1;
            report1 = new Report();
            report1.Load(@"REPORT\製令領用量.frx");

            //20210902密
            Class1 TKID = new Class1();//用new 建立類別實體
            SqlConnectionStringBuilder sqlsb = new SqlConnectionStringBuilder(ConfigurationManager.ConnectionStrings["dbconn"].ConnectionString);

            //資料庫使用者密碼解密
            sqlsb.Password = TKID.Decryption(sqlsb.Password);
            sqlsb.UserID = TKID.Decryption(sqlsb.UserID);

            String connectionString;
            sqlConn = new SqlConnection(sqlsb.ConnectionString);

            report1.Dictionary.Connections[0].ConnectionString = sqlsb.ConnectionString;

            TableDataSource Table = report1.GetDataSource("Table") as TableDataSource;
            TableDataSource Table1 = report1.GetDataSource("Table1") as TableDataSource;
            SQL = SETFASETSQL();
            SQL1 = SETFASETSQL2();
            Table.SelectCommand = SQL;
            Table1.SelectCommand = SQL1;
            report1.Preview = previewControl1;
            report1.Show();

        }

        public string SETFASETSQL()
        {
            StringBuilder FASTSQL = new StringBuilder();
            StringBuilder STRQUERY = new StringBuilder();
            StringBuilder STRQUERYNOTIN = new StringBuilder();

            //限定品號
            DataTable DT = FIND_FrmREPORTMOC();
            if(DT!=null && DT.Rows.Count>=1)
            {
                // 組合 SQL 條件字串              
                STRQUERY.Append("AND (");

                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    string TB003 = DT.Rows[i]["TB003"].ToString();
                    STRQUERY.AppendFormat("TB003 LIKE '{0}%'", TB003);

                    if (i < DT.Rows.Count - 1)
                    {
                        STRQUERY.Append(" OR ");
                    }
                }

                STRQUERY.Append(")");
            }
            //NOT IN 品號
            DataTable DTNOTIN = FIND_FrmREPORTMOCNOTIN();
            if (DTNOTIN != null && DTNOTIN.Rows.Count >= 1)
            {
                STRQUERYNOTIN.Append("AND TB003 NOT IN (");

                for (int i = 0; i < DTNOTIN.Rows.Count; i++)
                {
                    string TB003 = DTNOTIN.Rows[i]["TB003"].ToString();
                    STRQUERYNOTIN.AppendFormat("'{0}'", TB003);

                    if (i < DTNOTIN.Rows.Count - 1)
                    {
                        STRQUERYNOTIN.Append(", ");
                    }
                }

                STRQUERYNOTIN.Append(")");
            }

            FASTSQL.AppendFormat(@"    
                                SELECT 線別,製令單別,製令單號,開單日期,產品品號,產品品名,預計產量,單位1,材料品號,材料品名,單位2,需領用量,標準批量,總桶數,整桶數,最後桶數,整桶用量,最後桶用量,標準用量
                                ,ISNULL(BOMMD.MD004,'') AS '材料單位',ISNULL(BOMMD.MD006,0) AS '組成用量',ISNULL(BOMMD.MD007,0) AS '底數',ISNULL(BOMMD.MD008,0) AS '損耗率%'
                                ,CASE WHEN ISNULL(BOMMD.MD006,0)>0 THEN ISNULL(BOMMD.MD006,0)/ISNULL(BOMMD.MD007,0)*(1+ISNULL(BOMMD.MD008,0)) ELSE 0 END AS 'BOM用量'
                                FROM (
                                SELECT CMSMD.MD002 AS '線別',TA001 AS '製令單別',TA002 AS '製令單號',TA003 AS '開單日期',TA006 AS '產品品號',TA034 AS '產品品名',TA015 AS '預計產量',TA007 AS '單位1',TB003 AS '材料品號',TB012 AS '材料品名',TB007 AS '單位2',TB004 AS '需領用量',MC004 AS '標準批量',ROUND(TA015/MC004,3) AS '總桶數'
                                ,(CASE WHEN TA015>0 AND MC004>0 THEN  FLOOR(ROUND(TA015/MC004,3)) ELSE 0 END) AS '整桶數'
                                ,(CASE WHEN TA015>0 AND MC004>0 THEN (ROUND(TA015/MC004,3)-FLOOR(ROUND(TA015/MC004,3)))   ELSE 0 END) AS '最後桶數'
                                ,(CASE WHEN TA015>0 AND MC004>0 THEN (CASE WHEN FLOOR(ROUND(TA015/MC004,3)) = ROUND(TA015/MC004,3) THEN ROUND(TB004/ROUND(TA015/MC004,3),3) ELSE CASE WHEN (ROUND(TA015/MC004,3)-1)>0 THEN ROUND(TB004/ROUND(TA015/MC004,3),3) ELSE 0 END  END )  ELSE 0 END)  AS '整桶用量'
                                ,(CASE WHEN TA015>0 AND MC004>0 THEN (TB004-(ROUND(TB004/ROUND(TA015/MC004,3),3)*(CASE WHEN FLOOR(ROUND(TA015/MC004,3)) = ROUND(TA015/MC004,3) THEN ROUND(TA015/MC004,3) ELSE CASE WHEN (ROUND(TA015/MC004,3)-1)>0 THEN FLOOR(ROUND(TA015/MC004,3)) ELSE 0 END  END)))  ELSE 0 END)   AS '最後桶用量'
                                ,(CASE WHEN TA015>0 AND MC004>0 THEN ROUND(TB004/ROUND(TA015/MC004,3),3) ELSE 0 END )  AS '標準用量'
                                FROM [TK].dbo.MOCTA,[TK].dbo.MOCTB,[TK].dbo.BOMMC,[TK].dbo.CMSMD
                                WHERE TA001=TB001 AND TA002=TB002
                                AND TA006=MC001
                                AND TA021=CMSMD.MD001
                                {2}
                                {3}
                                AND CMSMD.MD002  IN ('製一線','製二線 ','手工線') 
                                    AND TA003>='{0}' AND TA003<='{1}'
                                ) AS TEMP
                                LEFT JOIN  [TK].dbo.BOMMD ON 產品品號=MD001 AND 材料品號=MD003
                                ORDER BY 線別,製令單別,製令單號   "
                            , dateTimePicker1.Value.ToString("yyyyMMdd"), dateTimePicker2.Value.ToString("yyyyMMdd"), STRQUERY.ToString(), STRQUERYNOTIN.ToString());
         

            return FASTSQL.ToString();
        }

        

        public string SETFASETSQL2()
        {
            StringBuilder FASTSQL = new StringBuilder();
            StringBuilder STRQUERY = new StringBuilder();
            StringBuilder STRQUERYIN = new StringBuilder();

            //限定品號
            DataTable DT = FIND_FrmREPORTMOC();
            if (DT != null && DT.Rows.Count >= 1)
            {
                // 組合 SQL 條件字串             
                STRQUERY.Append("AND (");

                for (int i = 0; i < DT.Rows.Count; i++)
                {
                    string TB003 = DT.Rows[i]["TB003"].ToString();
                    STRQUERY.AppendFormat("TB003 LIKE '{0}%'", TB003);

                    if (i < DT.Rows.Count - 1)
                    {
                        STRQUERY.Append(" OR ");
                    }
                }

                STRQUERY.Append(")");
            }
            //NOT IN 品號
            DataTable DTIN = FIND_FrmREPORTMOCNOTIN();
            if (DTIN != null && DTIN.Rows.Count >= 1)
            {
                STRQUERYIN.Append("AND TB003  IN (");

                for (int i = 0; i < DTIN.Rows.Count; i++)
                {
                    string TB003 = DTIN.Rows[i]["TB003"].ToString();
                    STRQUERYIN.AppendFormat("'{0}'", TB003);

                    if (i < DTIN.Rows.Count - 1)
                    {
                        STRQUERYIN.Append(", ");
                    }
                }

                STRQUERYIN.Append(")");
            }

            FASTSQL.AppendFormat(@"  
                                 SELECT MD002 AS '線別',TA003 AS '開單日期',TB003 AS '材料品號',TB012 AS '材料品名',TB007 AS '單位2',SUM(TB004) AS '需領用量',CEILING(SUM(TB004)/22) AS '包數'
                                 FROM [TK].dbo.MOCTA,[TK].dbo.MOCTB,[TK].dbo.BOMMC,[TK].dbo.CMSMD
                                 WHERE TA001=TB001 AND TA002=TB002
                                 AND TA006=MC001
                                 AND TA021=MD001
                                 {2}
                                    {3}
                                 AND MD002  IN ('製一線','製二線 ','手工線') 
                                 AND TA003>='{0}' AND TA003<='{1}'
                                 GROUP BY MD002,TA003,TB003,TB012,TB007
                                 ORDER BY MD002,TA003,TB003,TB012,TB007  
                                ", dateTimePicker1.Value.ToString("yyyyMMdd"), dateTimePicker2.Value.ToString("yyyyMMdd"), STRQUERY.ToString(), STRQUERYIN.ToString());

            return FASTSQL.ToString();
        }


        public DataTable FIND_FrmREPORTMOC()
        {
            DataSet DS1 = new DataSet();
            SqlDataAdapter adapter1 = new SqlDataAdapter();
            SqlCommandBuilder sqlCmdBuilder1 = new SqlCommandBuilder();

            try
            {
                //20210902密
                Class1 TKID = new Class1();//用new 建立類別實體
                SqlConnectionStringBuilder sqlsb = new SqlConnectionStringBuilder(ConfigurationManager.ConnectionStrings["dbconn"].ConnectionString);

                //資料庫使用者密碼解密
                sqlsb.Password = TKID.Decryption(sqlsb.Password);
                sqlsb.UserID = TKID.Decryption(sqlsb.UserID);

                String connectionString;
                sqlConn = new SqlConnection(sqlsb.ConnectionString);

                sbSql.Clear();
                sbSqlQuery.Clear();


                sbSql.AppendFormat(@" 
                                   SELECT [TB003]
                                    FROM [TKWAREHOUSE].[dbo].[FrmREPORTMOC]
                                    ");

                adapter1 = new SqlDataAdapter(@"" + sbSql, sqlConn);

                sqlCmdBuilder1 = new SqlCommandBuilder(adapter1);
                sqlConn.Open();
                DS1.Clear();
                adapter1.Fill(DS1, "DS1");
                sqlConn.Close();


                if (DS1.Tables["DS1"].Rows.Count >= 1)
                {
                    return DS1.Tables["DS1"];
                }
                else
                {
                    return null;
                }
            }
            catch(Exception EX)
            {
                return null;
            }
            finally
            {

            }
        }

        public DataTable FIND_FrmREPORTMOCNOTIN()
        {
            DataSet DS1 = new DataSet();
            SqlDataAdapter adapter1 = new SqlDataAdapter();
            SqlCommandBuilder sqlCmdBuilder1 = new SqlCommandBuilder();

            try
            {
                //20210902密
                Class1 TKID = new Class1();//用new 建立類別實體
                SqlConnectionStringBuilder sqlsb = new SqlConnectionStringBuilder(ConfigurationManager.ConnectionStrings["dbconn"].ConnectionString);

                //資料庫使用者密碼解密
                sqlsb.Password = TKID.Decryption(sqlsb.Password);
                sqlsb.UserID = TKID.Decryption(sqlsb.UserID);

                String connectionString;
                sqlConn = new SqlConnection(sqlsb.ConnectionString);

                sbSql.Clear();
                sbSqlQuery.Clear();


                sbSql.AppendFormat(@" 
                                   SELECT [TB003]
                                    FROM [TKWAREHOUSE].[dbo].[FrmREPORTMOCNOTIN]
                                    ");

                adapter1 = new SqlDataAdapter(@"" + sbSql, sqlConn);

                sqlCmdBuilder1 = new SqlCommandBuilder(adapter1);
                sqlConn.Open();
                DS1.Clear();
                adapter1.Fill(DS1, "DS1");
                sqlConn.Close();


                if (DS1.Tables["DS1"].Rows.Count >= 1)
                {
                    return DS1.Tables["DS1"];
                }
                else
                {
                    return null;
                }
            }
            catch (Exception EX)
            {
                return null;
            }
            finally
            {

            }
        }

        public void SETFASTREPORT2()
        {
            string SQL;
            string SQL1;
            report1 = new Report();
            report1.Load(@"REPORT\製令領用量-合併線別.frx");

            //20210902密
            Class1 TKID = new Class1();//用new 建立類別實體
            SqlConnectionStringBuilder sqlsb = new SqlConnectionStringBuilder(ConfigurationManager.ConnectionStrings["dbconn"].ConnectionString);

            //資料庫使用者密碼解密
            sqlsb.Password = TKID.Decryption(sqlsb.Password);
            sqlsb.UserID = TKID.Decryption(sqlsb.UserID);

            String connectionString;
            sqlConn = new SqlConnection(sqlsb.ConnectionString);

            report1.Dictionary.Connections[0].ConnectionString = sqlsb.ConnectionString;

            TableDataSource Table = report1.GetDataSource("Table") as TableDataSource;
            TableDataSource Table1 = report1.GetDataSource("Table1") as TableDataSource;
            SQL = SETFASETSQL3();
            SQL1 = SETFASETSQL4();
            Table.SelectCommand = SQL;
            Table1.SelectCommand = SQL1;
            report1.Preview = previewControl2;
            report1.Show();

        }

        public string SETFASETSQL3()
        {
            StringBuilder FASTSQL = new StringBuilder();
            StringBuilder STRQUERY = new StringBuilder();
            StringBuilder STRQUERYIN = new StringBuilder();


            FASTSQL.AppendFormat(@"  
                                  --20261222桶數要依口味加總，手粉、低筋、中筋、二砂、細砂、特砂、糖粉算當日總數量kg
                                  --20261223改加總製令需領用量TB004(原本只算每張製令1桶)，欄位名稱沿用BOM用量給報表綁定

                                DECLARE @SDATE VARCHAR(8) = '{0}';
                                DECLARE @EDATE VARCHAR(8) = '{1}';

                                WITH MAT AS
                                (
                                    SELECT
                                         MOCTB.TB003                             AS 材料品號
                                        ,INVMB.MB002                             AS 材料品名
                                        ,MOCTB.TB007                             AS 材料單位
                                        ,CAST(SUM(MOCTB.TB004) AS DECIMAL(18,4)) AS 用量
                                    FROM [TK].dbo.MOCTA
                                    INNER JOIN [TK].dbo.CMSMD
                                            ON CMSMD.MD001 = MOCTA.TA021
                                    INNER JOIN [TK].dbo.MOCTB
                                            ON MOCTB.TB001 = MOCTA.TA001
                                           AND MOCTB.TB002 = MOCTA.TA002
                                    INNER JOIN [TK].dbo.BOMMC
                                            ON BOMMC.MC001 = MOCTA.TA006
                                    INNER JOIN [TK].dbo.INVMB
                                            ON INVMB.MB001 = MOCTB.TB003
                                    WHERE MOCTA.TA003 >= @SDATE
                                      AND MOCTA.TA003 <= @EDATE
                                      AND CMSMD.MD002 IN ('製一線', '製二線', '手工線')
                                      AND MOCTB.TB003 LIKE '1%'
                                      AND INVMB.MB002 NOT LIKE '%暫停%'
                                      AND INVMB.MB002 NOT LIKE '%奶粉%'
                                      AND (   INVMB.MB002 LIKE '%手粉%'
                                           OR INVMB.MB002 LIKE '%低筋%'
                                           OR INVMB.MB002 LIKE '%中筋%'
                                           OR INVMB.MB002 LIKE '%二砂%'
                                           OR INVMB.MB002 LIKE '%細砂%'
                                           OR INVMB.MB002 LIKE '%特砂%'
                                           OR INVMB.MB002 LIKE '%糖粉%'
                                           OR INVMB.MB002 LIKE '%葵花油%')
                                    GROUP BY
                                         MOCTB.TB003
                                        ,INVMB.MB002
                                        ,MOCTB.TB007
                                )
                                SELECT
                                     MAT.材料品號
                                    ,MAT.材料品名
                                    ,MAT.用量      AS BOM用量
                                    ,MAT.材料單位
                                    ,CASE WHEN P.PACKAGENUMS > 0 AND MAT.用量 > 0
                                          THEN CEILING(MAT.用量 / CAST(P.PACKAGENUMS AS DECIMAL(18,4)))
                                               + CASE WHEN MAT.材料品名 LIKE '%中筋麵粉%' THEN 5 ELSE 0 END
                                          ELSE 0 END AS 包數
                                FROM MAT
                                LEFT JOIN [TKWAREHOUSE].dbo.[PACKAGEMB001] AS P
                                        ON P.MB001 = MAT.材料品號
                                ORDER BY
                                     MAT.材料品號;
                                ", dateTimePicker3.Value.ToString("yyyyMMdd"), dateTimePicker4.Value.ToString("yyyyMMdd"), STRQUERY.ToString(), STRQUERYIN.ToString());

            return FASTSQL.ToString();
        }

        public string SETFASETSQL4()
        {
            StringBuilder FASTSQL = new StringBuilder();
            StringBuilder STRQUERY = new StringBuilder();
            StringBuilder STRQUERYIN = new StringBuilder();


            FASTSQL.AppendFormat(@"  
                                  --20261222桶數要依口味加總

                                    DECLARE @SDATE VARCHAR(8);
                                    DECLARE @EDATE VARCHAR(8);
                                    SET @SDATE = '{0}';
                                    SET @EDATE = '{1}';

                                    SELECT
                                         CMSMD.MD002      AS 線別
                                        ,P.產品品號
                                        ,P.產品品名
                                        ,SUM(ISNULL(ROUND(MOCTA.TA015 / NULLIF(BOMMC.MC004, 0), 3), 0)) AS 總桶數
                                    FROM [TK].dbo.MOCTA
                                    INNER JOIN [TK].dbo.CMSMD
                                            ON CMSMD.MD001 = MOCTA.TA021
                                    INNER JOIN [TK].dbo.BOMMC
                                            ON BOMMC.MC001 = MOCTA.TA006
                                    LEFT JOIN [TKWAREHOUSE].dbo.[MERGEMB001] AS M
                                            ON M.MB001 = MOCTA.TA006
                                    CROSS APPLY (
                                        SELECT
                                             CASE WHEN M.MERGEMB001 <> '' THEN M.MERGEMB001 ELSE MOCTA.TA006 END AS 產品品號
                                            ,CASE WHEN M.MERGEMB002 <> '' THEN M.MERGEMB002 ELSE MOCTA.TA034 END AS 產品品名
                                    ) AS P
                                    WHERE MOCTA.TA003 >= @SDATE
                                      AND MOCTA.TA003 <= @EDATE
                                      AND (    CMSMD.MD002 = '製一線'
                                           OR (CMSMD.MD002 = '製二線' AND MOCTA.TA034 LIKE '%半%'))
                                      AND P.產品品名 NOT LIKE '%水麵%'
                                    GROUP BY
                                         CMSMD.MD002
                                        ,P.產品品號
                                        ,P.產品品名
                                    ORDER BY
                                         線別
                                        ,產品品號
                                        ,產品品名;
                                ", dateTimePicker3.Value.ToString("yyyyMMdd"), dateTimePicker4.Value.ToString("yyyyMMdd"), STRQUERY.ToString(), STRQUERYIN.ToString());

            return FASTSQL.ToString();
        }

        /// <summary>
        /// 取得解密後的連線字串
        /// </summary>
        private string GET_CONNECTIONSTRING()
        {
            //20210902密
            Class1 TKID = new Class1();//用new 建立類別實體
            SqlConnectionStringBuilder sqlsb = new SqlConnectionStringBuilder(ConfigurationManager.ConnectionStrings["dbconn"].ConnectionString);

            //資料庫使用者密碼解密
            sqlsb.Password = TKID.Decryption(sqlsb.Password);
            sqlsb.UserID = TKID.Decryption(sqlsb.UserID);

            return sqlsb.ConnectionString;
        }

        private static void ADD_NVARCHAR(SqlCommand CMD, string NAME, string VALUE)
        {
            CMD.Parameters.Add(NAME, SqlDbType.NVarChar, 4000).Value = VALUE;
        }

        /// <summary>
        /// 查詢 MERGEMB001，KEYWORD 空白時查全部
        /// </summary>
        public void SEARCH_MERGEMB001(string KEYWORD)
        {
            DataTable DT = new DataTable();

            using (SqlConnection CONN = new SqlConnection(GET_CONNECTIONSTRING()))
            using (SqlCommand CMD = new SqlCommand(@"
                                SELECT
                                [MB001] AS '來源品號'
                                ,[MB002] AS '來源品名'
                                ,[MERGEMB001] AS '合併品號'
                                ,[MERGEMB002] AS '合併品名'
                                FROM [TKWAREHOUSE].[dbo].[MERGEMB001]
                                WHERE @KEYWORD=''
                                OR CHARINDEX(@KEYWORD,[MB001])>0
                                OR CHARINDEX(@KEYWORD,[MB002])>0
                                OR CHARINDEX(@KEYWORD,[MERGEMB001])>0
                                OR CHARINDEX(@KEYWORD,[MERGEMB002])>0
                                ORDER BY [MERGEMB001],[MB001]
                                ", CONN))
            using (SqlDataAdapter DA = new SqlDataAdapter(CMD))
            {
                ADD_NVARCHAR(CMD, "@KEYWORD", KEYWORD);
                DA.Fill(DT);
            }

            dataGridView1.DataSource = DT;
            CLEAR_MERGEMB001();
        }

        /// <summary>
        /// 清空輸入欄位，並取消選取
        /// </summary>
        public void CLEAR_MERGEMB001()
        {
            dataGridView1.ClearSelection();
            SET_MERGEMB001(null);
        }

        private void SET_MERGEMB001(DataRow DR)
        {
            MERGEMB001_ROW = DR;

            textBox2.Text = DR == null ? "" : DR["來源品號"].ToString().Trim();
            textBox3.Text = DR == null ? "" : DR["來源品名"].ToString().Trim();
            textBox4.Text = DR == null ? "" : DR["合併品號"].ToString().Trim();
            textBox5.Text = DR == null ? "" : DR["合併品名"].ToString().Trim();

            LAST_MB001 = textBox2.Text;
            LAST_MERGEMB001 = textBox4.Text;
        }

        /// <summary>
        /// 重新查詢後，選取指定的來源品號
        /// </summary>
        private void SELECT_MERGEMB001(string MB001)
        {
            foreach (DataGridViewRow DGVR in dataGridView1.Rows)
            {
                if (DGVR.Cells["來源品號"].Value.ToString().Trim().Equals(MB001, StringComparison.OrdinalIgnoreCase))
                {
                    dataGridView1.CurrentCell = DGVR.Cells["來源品號"];
                    DGVR.Selected = true;
                    return;
                }
            }
        }

        /// <summary>
        /// 查 ERP 品名，查不到回傳空白
        /// </summary>
        public string FIND_INVMB_MB002(string MB001)
        {
            return FIND_ONE(@"SELECT TOP 1 [MB002] FROM [TK].[dbo].[INVMB] WHERE [MB001]=@CODE", MB001);
        }

        /// <summary>
        /// 查已設定過的合併品名，查不到回傳空白
        /// </summary>
        public string FIND_MERGEMB002(string MERGEMB001)
        {
            return FIND_ONE(@"SELECT TOP 1 [MERGEMB002] FROM [TKWAREHOUSE].[dbo].[MERGEMB001] WHERE [MERGEMB001]=@CODE AND [MERGEMB002]<>''", MERGEMB001);
        }

        private string FIND_ONE(string SQL, string CODE)
        {
            using (SqlConnection CONN = new SqlConnection(GET_CONNECTIONSTRING()))
            using (SqlCommand CMD = new SqlCommand(SQL, CONN))
            {
                ADD_NVARCHAR(CMD, "@CODE", CODE);
                CONN.Open();
                object VALUE = CMD.ExecuteScalar();

                return VALUE == null ? "" : VALUE.ToString().Trim();
            }
        }

        /// <summary>
        /// 檢查輸入欄位，新增及修改共用
        /// </summary>
        private bool CHECK_MERGEMB001()
        {
            if (string.IsNullOrEmpty(textBox2.Text.Trim()) || string.IsNullOrEmpty(textBox3.Text.Trim())
                || string.IsNullOrEmpty(textBox4.Text.Trim()) || string.IsNullOrEmpty(textBox5.Text.Trim()))
            {
                MessageBox.Show("來源品號、來源品名、合併品號、合併品名都要填寫");
                return false;
            }

            return true;
        }

        /// <summary>
        /// 新增，來源品號已存在時不新增，回傳新增筆數
        /// </summary>
        public int ADD_MERGEMB001(string MB001, string MB002, string MERGEMB001, string MERGEMB002)
        {
            using (SqlConnection CONN = new SqlConnection(GET_CONNECTIONSTRING()))
            using (SqlCommand CMD = new SqlCommand(@"
                                INSERT INTO [TKWAREHOUSE].[dbo].[MERGEMB001]
                                ([MB001],[MB002],[MERGEMB001],[MERGEMB002])
                                SELECT @MB001,@MB002,@MERGEMB001,@MERGEMB002
                                WHERE NOT EXISTS
                                (
                                SELECT 1 FROM [TKWAREHOUSE].[dbo].[MERGEMB001] WITH (UPDLOCK,HOLDLOCK)
                                WHERE [MB001]=@MB001
                                )
                                ", CONN))
            {
                ADD_NVARCHAR(CMD, "@MB001", MB001);
                ADD_NVARCHAR(CMD, "@MB002", MB002);
                ADD_NVARCHAR(CMD, "@MERGEMB001", MERGEMB001);
                ADD_NVARCHAR(CMD, "@MERGEMB002", MERGEMB002);
                CONN.Open();

                return CMD.ExecuteNonQuery();
            }
        }

        //用選取時的原值找資料，只處理選取的那一筆
        private const string WHERE_OLD_MERGEMB001 = @"
                                WHERE ISNULL([MB001],'')=@OLD_MB001
                                AND ISNULL([MB002],'')=@OLD_MB002
                                AND ISNULL([MERGEMB001],'')=@OLD_MERGEMB001
                                AND ISNULL([MERGEMB002],'')=@OLD_MERGEMB002
                                ";

        private static void ADD_OLD_MERGEMB001(SqlCommand CMD, DataRow OLD)
        {
            ADD_NVARCHAR(CMD, "@OLD_MB001", OLD["來源品號"].ToString());
            ADD_NVARCHAR(CMD, "@OLD_MB002", OLD["來源品名"].ToString());
            ADD_NVARCHAR(CMD, "@OLD_MERGEMB001", OLD["合併品號"].ToString());
            ADD_NVARCHAR(CMD, "@OLD_MERGEMB002", OLD["合併品名"].ToString());
        }

        /// <summary>
        /// 修改，改成別筆已使用的來源品號時不修改，回傳修改筆數
        /// </summary>
        public int UPDATE_MERGEMB001(DataRow OLD, string MB001, string MB002, string MERGEMB001, string MERGEMB002)
        {
            using (SqlConnection CONN = new SqlConnection(GET_CONNECTIONSTRING()))
            using (SqlCommand CMD = new SqlCommand(@"
                                UPDATE TOP (1) [TKWAREHOUSE].[dbo].[MERGEMB001]
                                SET [MB001]=@MB001
                                ,[MB002]=@MB002
                                ,[MERGEMB001]=@MERGEMB001
                                ,[MERGEMB002]=@MERGEMB002
                                " + WHERE_OLD_MERGEMB001 + @"
                                AND (@MB001=@OLD_MB001 OR NOT EXISTS
                                (
                                SELECT 1 FROM [TKWAREHOUSE].[dbo].[MERGEMB001] AS M WITH (UPDLOCK,HOLDLOCK)
                                WHERE M.[MB001]=@MB001
                                ))
                                ", CONN))
            {
                ADD_NVARCHAR(CMD, "@MB001", MB001);
                ADD_NVARCHAR(CMD, "@MB002", MB002);
                ADD_NVARCHAR(CMD, "@MERGEMB001", MERGEMB001);
                ADD_NVARCHAR(CMD, "@MERGEMB002", MERGEMB002);
                ADD_OLD_MERGEMB001(CMD, OLD);
                CONN.Open();

                return CMD.ExecuteNonQuery();
            }
        }

        /// <summary>
        /// 刪除選取的那一筆，回傳刪除筆數
        /// </summary>
        public int DELETE_MERGEMB001(DataRow OLD)
        {
            using (SqlConnection CONN = new SqlConnection(GET_CONNECTIONSTRING()))
            using (SqlCommand CMD = new SqlCommand(@"
                                DELETE TOP (1) FROM [TKWAREHOUSE].[dbo].[MERGEMB001]
                                " + WHERE_OLD_MERGEMB001, CONN))
            {
                ADD_OLD_MERGEMB001(CMD, OLD);
                CONN.Open();

                return CMD.ExecuteNonQuery();
            }
        }

        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            //第一次切到「設定品號合併桶數」時才查詢
            if (tabControl1.SelectedTab == tabPage3 && dataGridView1.DataSource == null)
            {
                button3_Click(sender, e);
            }

            //第一次切到「設定品號的包重量」時才查詢
            if (tabControl1.SelectedTab == tabPage4 && dataGridView2.DataSource == null)
            {
                button8_Click(sender, e);
            }
        }

        private void dataGridView1_SelectionChanged(object sender, EventArgs e)
        {
            DataRowView DRV = dataGridView1.SelectedRows.Count > 0 ? dataGridView1.SelectedRows[0].DataBoundItem as DataRowView : null;

            SET_MERGEMB001(DRV == null ? null : DRV.Row);
        }

        private void textBox2_Leave(object sender, EventArgs e)
        {
            //來源品號有改才帶品名
            string MB001 = textBox2.Text.Trim();
            if (MB001 == LAST_MB001)
            {
                return;
            }

            try
            {
                textBox3.Text = MB001 == "" ? "" : FIND_INVMB_MB002(MB001);
                LAST_MB001 = MB001;
            }
            catch (Exception EX)
            {
                MessageBox.Show("查詢品名失敗：" + EX.Message);
            }
        }

        private void textBox4_Leave(object sender, EventArgs e)
        {
            //合併品號有改才帶品名，先用已設定過的合併品名，沒有再用 ERP 品名
            string MERGEMB001 = textBox4.Text.Trim();
            if (MERGEMB001 == LAST_MERGEMB001)
            {
                return;
            }

            try
            {
                string MERGEMB002 = MERGEMB001 == "" ? "" : FIND_MERGEMB002(MERGEMB001);
                if (MERGEMB001 != "" && MERGEMB002 == "")
                {
                    MERGEMB002 = FIND_INVMB_MB002(MERGEMB001);
                }

                textBox5.Text = MERGEMB002;
                LAST_MERGEMB001 = MERGEMB001;
            }
            catch (Exception EX)
            {
                MessageBox.Show("查詢品名失敗：" + EX.Message);
            }
        }

        /// <summary>
        /// 查詢 PACKAGEMB001，KEYWORD 空白時查全部
        /// </summary>
        public void SEARCH_PACKAGEMB001(string KEYWORD)
        {
            DataTable DT = new DataTable();

            using (SqlConnection CONN = new SqlConnection(GET_CONNECTIONSTRING()))
            using (SqlCommand CMD = new SqlCommand(@"
                                SELECT
                                [MB001] AS '品號'
                                ,[MB002] AS '品名'
                                ,[PACKAGENUMS] AS '包重量'
                                FROM [TKWAREHOUSE].[dbo].[PACKAGEMB001]
                                WHERE @KEYWORD=''
                                OR CHARINDEX(@KEYWORD,[MB001])>0
                                OR CHARINDEX(@KEYWORD,[MB002])>0
                                ORDER BY [MB001]
                                ", CONN))
            using (SqlDataAdapter DA = new SqlDataAdapter(CMD))
            {
                ADD_NVARCHAR(CMD, "@KEYWORD", KEYWORD);
                DA.Fill(DT);
            }

            dataGridView2.DataSource = DT;
            CLEAR_PACKAGEMB001();
        }

        /// <summary>
        /// 清空輸入欄位，並取消選取
        /// </summary>
        public void CLEAR_PACKAGEMB001()
        {
            dataGridView2.ClearSelection();
            SET_PACKAGEMB001(null);
        }

        private void SET_PACKAGEMB001(DataRow DR)
        {
            PACKAGEMB001_ROW = DR;

            textBox7.Text = DR == null ? "" : DR["品號"].ToString().Trim();
            textBox8.Text = DR == null ? "" : DR["品名"].ToString().Trim();
            textBox9.Text = DR == null ? "" : FORMAT_PACKAGENUMS(DR["包重量"]);

            LAST_PACKAGE_MB001 = textBox7.Text;
        }

        //去掉小數後面多餘的 0，例如 22.0000 顯示 22
        private static string FORMAT_PACKAGENUMS(object VALUE)
        {
            decimal NUMS;
            string TEXT = VALUE.ToString().Trim();

            return decimal.TryParse(TEXT, out NUMS) ? NUMS.ToString("0.####") : TEXT;
        }

        /// <summary>
        /// 重新查詢後，選取指定的品號
        /// </summary>
        private void SELECT_PACKAGEMB001(string MB001)
        {
            foreach (DataGridViewRow DGVR in dataGridView2.Rows)
            {
                if (DGVR.Cells["品號"].Value.ToString().Trim().Equals(MB001, StringComparison.OrdinalIgnoreCase))
                {
                    dataGridView2.CurrentCell = DGVR.Cells["品號"];
                    DGVR.Selected = true;
                    return;
                }
            }
        }

        /// <summary>
        /// 檢查輸入欄位，新增及修改共用，通過時回傳包重量
        /// </summary>
        private bool CHECK_PACKAGEMB001(out decimal PACKAGENUMS)
        {
            PACKAGENUMS = 0;
            string MB001 = textBox7.Text.Trim();

            if (MB001 == "")
            {
                MessageBox.Show("請輸入品號");
                return false;
            }

            //品名唯讀，空白時再查一次 ERP
            if (textBox8.Text.Trim() == "")
            {
                textBox8.Text = FIND_INVMB_MB002(MB001);
            }
            if (textBox8.Text.Trim() == "")
            {
                MessageBox.Show("ERP 查不到品號 " + MB001);
                return false;
            }

            if (!decimal.TryParse(textBox9.Text.Trim(), System.Globalization.NumberStyles.AllowDecimalPoint, System.Globalization.CultureInfo.InvariantCulture, out PACKAGENUMS)
                || PACKAGENUMS <= 0 || PACKAGENUMS != Math.Round(PACKAGENUMS, 4))
            {
                MessageBox.Show("包重量要填大於 0 的數字，小數最多 4 位");
                return false;
            }

            //欄位是整數型別時，小數存進去會被捨去，先擋下
            DataTable DT = dataGridView2.DataSource as DataTable;
            if (DT != null && PACKAGENUMS != Math.Truncate(PACKAGENUMS))
            {
                Type TYPE = DT.Columns["包重量"].DataType;
                if (TYPE == typeof(int) || TYPE == typeof(long) || TYPE == typeof(short) || TYPE == typeof(byte))
                {
                    MessageBox.Show("資料表的包重量欄位是整數，不能存小數");
                    return false;
                }
            }

            return true;
        }

        private static void ADD_PACKAGENUMS(SqlCommand CMD, decimal PACKAGENUMS)
        {
            SqlParameter PARA = CMD.Parameters.Add("@PACKAGENUMS", SqlDbType.Decimal);
            PARA.Precision = 18;
            PARA.Scale = 4;
            PARA.Value = PACKAGENUMS;
        }

        /// <summary>
        /// 新增，品號已存在時不新增，回傳新增筆數
        /// </summary>
        public int ADD_PACKAGEMB001(string MB001, string MB002, decimal PACKAGENUMS)
        {
            using (SqlConnection CONN = new SqlConnection(GET_CONNECTIONSTRING()))
            using (SqlCommand CMD = new SqlCommand(@"
                                INSERT INTO [TKWAREHOUSE].[dbo].[PACKAGEMB001]
                                ([MB001],[MB002],[PACKAGENUMS])
                                SELECT @MB001,@MB002,@PACKAGENUMS
                                WHERE NOT EXISTS
                                (
                                SELECT 1 FROM [TKWAREHOUSE].[dbo].[PACKAGEMB001] WITH (UPDLOCK,HOLDLOCK)
                                WHERE [MB001]=@MB001
                                )
                                ", CONN))
            {
                ADD_NVARCHAR(CMD, "@MB001", MB001);
                ADD_NVARCHAR(CMD, "@MB002", MB002);
                ADD_PACKAGENUMS(CMD, PACKAGENUMS);
                CONN.Open();

                return CMD.ExecuteNonQuery();
            }
        }

        //用選取時的原值找資料，只處理選取的那一筆
        private const string WHERE_OLD_PACKAGEMB001 = @"
                                WHERE ISNULL([MB001],'')=@OLD_MB001
                                AND ISNULL([MB002],'')=@OLD_MB002
                                AND ([PACKAGENUMS]=@OLD_PACKAGENUMS OR ([PACKAGENUMS] IS NULL AND @OLD_PACKAGENUMS IS NULL))
                                ";

        private static void ADD_OLD_PACKAGEMB001(SqlCommand CMD, DataRow OLD)
        {
            ADD_NVARCHAR(CMD, "@OLD_MB001", OLD["品號"].ToString());
            ADD_NVARCHAR(CMD, "@OLD_MB002", OLD["品名"].ToString());
            //用讀出來的原型別比對
            CMD.Parameters.AddWithValue("@OLD_PACKAGENUMS", OLD["包重量"]);
        }

        /// <summary>
        /// 修改，改成別筆已使用的品號時不修改，回傳修改筆數
        /// </summary>
        public int UPDATE_PACKAGEMB001(DataRow OLD, string MB001, string MB002, decimal PACKAGENUMS)
        {
            using (SqlConnection CONN = new SqlConnection(GET_CONNECTIONSTRING()))
            using (SqlCommand CMD = new SqlCommand(@"
                                UPDATE TOP (1) [TKWAREHOUSE].[dbo].[PACKAGEMB001]
                                SET [MB001]=@MB001
                                ,[MB002]=@MB002
                                ,[PACKAGENUMS]=@PACKAGENUMS
                                " + WHERE_OLD_PACKAGEMB001 + @"
                                AND (@MB001=@OLD_MB001 OR NOT EXISTS
                                (
                                SELECT 1 FROM [TKWAREHOUSE].[dbo].[PACKAGEMB001] AS P WITH (UPDLOCK,HOLDLOCK)
                                WHERE P.[MB001]=@MB001
                                ))
                                ", CONN))
            {
                ADD_NVARCHAR(CMD, "@MB001", MB001);
                ADD_NVARCHAR(CMD, "@MB002", MB002);
                ADD_PACKAGENUMS(CMD, PACKAGENUMS);
                ADD_OLD_PACKAGEMB001(CMD, OLD);
                CONN.Open();

                return CMD.ExecuteNonQuery();
            }
        }

        /// <summary>
        /// 刪除選取的那一筆，回傳刪除筆數
        /// </summary>
        public int DELETE_PACKAGEMB001(DataRow OLD)
        {
            using (SqlConnection CONN = new SqlConnection(GET_CONNECTIONSTRING()))
            using (SqlCommand CMD = new SqlCommand(@"
                                DELETE TOP (1) FROM [TKWAREHOUSE].[dbo].[PACKAGEMB001]
                                " + WHERE_OLD_PACKAGEMB001, CONN))
            {
                ADD_OLD_PACKAGEMB001(CMD, OLD);
                CONN.Open();

                return CMD.ExecuteNonQuery();
            }
        }

        private void dataGridView2_SelectionChanged(object sender, EventArgs e)
        {
            DataRowView DRV = dataGridView2.SelectedRows.Count > 0 ? dataGridView2.SelectedRows[0].DataBoundItem as DataRowView : null;

            SET_PACKAGEMB001(DRV == null ? null : DRV.Row);
        }

        private void textBox7_Leave(object sender, EventArgs e)
        {
            //品號有改才帶品名
            string MB001 = textBox7.Text.Trim();
            if (MB001 == LAST_PACKAGE_MB001)
            {
                return;
            }

            try
            {
                textBox8.Text = "";
                textBox8.Text = MB001 == "" ? "" : FIND_INVMB_MB002(MB001);
                LAST_PACKAGE_MB001 = MB001;
            }
            catch (Exception EX)
            {
                MessageBox.Show("查詢品名失敗：" + EX.Message);
            }
        }
        #endregion

        #region BUTTON
        private void button1_Click(object sender, EventArgs e)
        {
            SETFASTREPORT();
           
        }
        private void button2_Click(object sender, EventArgs e)
        {
            SETFASTREPORT2();
        }

        //查詢
        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                SEARCH_MERGEMB001(textBox1.Text.Trim());
            }
            catch (Exception EX)
            {
                MessageBox.Show("查詢失敗：" + EX.Message);
            }
        }

        //新增
        private void button4_Click(object sender, EventArgs e)
        {
            if (!CHECK_MERGEMB001())
            {
                return;
            }

            try
            {
                string MB001 = textBox2.Text.Trim();

                if (ADD_MERGEMB001(MB001, textBox3.Text.Trim(), textBox4.Text.Trim(), textBox5.Text.Trim()) == 0)
                {
                    MessageBox.Show("來源品號 " + MB001 + " 已經設定過，請改用修改");
                    return;
                }

                textBox1.Text = "";
                SEARCH_MERGEMB001("");
                SELECT_MERGEMB001(MB001);
                MessageBox.Show("新增完成");
            }
            catch (Exception EX)
            {
                MessageBox.Show("新增失敗：" + EX.Message);
            }
        }

        //修改
        private void button5_Click(object sender, EventArgs e)
        {
            if (MERGEMB001_ROW == null)
            {
                MessageBox.Show("請先選取要修改的資料");
                return;
            }
            if (!CHECK_MERGEMB001())
            {
                return;
            }

            try
            {
                string MB001 = textBox2.Text.Trim();

                if (UPDATE_MERGEMB001(MERGEMB001_ROW, MB001, textBox3.Text.Trim(), textBox4.Text.Trim(), textBox5.Text.Trim()) == 0)
                {
                    MessageBox.Show("沒有修改：來源品號 " + MB001 + " 已經設定過，或資料已被其他人異動，請重新查詢");
                    return;
                }

                textBox1.Text = "";
                SEARCH_MERGEMB001("");
                SELECT_MERGEMB001(MB001);
                MessageBox.Show("修改完成");
            }
            catch (Exception EX)
            {
                MessageBox.Show("修改失敗：" + EX.Message);
            }
        }

        //刪除
        private void button6_Click(object sender, EventArgs e)
        {
            if (MERGEMB001_ROW == null)
            {
                MessageBox.Show("請先選取要刪除的資料");
                return;
            }

            string MESSAGE = "確定要刪除？\r\n來源：" + MERGEMB001_ROW["來源品號"] + " " + MERGEMB001_ROW["來源品名"]
                + "\r\n合併：" + MERGEMB001_ROW["合併品號"] + " " + MERGEMB001_ROW["合併品名"];
            if (MessageBox.Show(MESSAGE, "刪除", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            {
                return;
            }

            try
            {
                int COUNT = DELETE_MERGEMB001(MERGEMB001_ROW);

                SEARCH_MERGEMB001(textBox1.Text.Trim());
                MessageBox.Show(COUNT == 0 ? "沒有刪除：資料已被其他人異動，已重新查詢" : "刪除完成");
            }
            catch (Exception EX)
            {
                MessageBox.Show("刪除失敗：" + EX.Message);
            }
        }

        //清除
        private void button7_Click(object sender, EventArgs e)
        {
            CLEAR_MERGEMB001();
            textBox2.Focus();
        }

        //包重量-查詢
        private void button8_Click(object sender, EventArgs e)
        {
            try
            {
                SEARCH_PACKAGEMB001(textBox6.Text.Trim());
            }
            catch (Exception EX)
            {
                MessageBox.Show("查詢失敗：" + EX.Message);
            }
        }

        //包重量-新增
        private void button9_Click(object sender, EventArgs e)
        {
            try
            {
                decimal PACKAGENUMS;
                if (!CHECK_PACKAGEMB001(out PACKAGENUMS))
                {
                    return;
                }

                string MB001 = textBox7.Text.Trim();

                if (ADD_PACKAGEMB001(MB001, textBox8.Text.Trim(), PACKAGENUMS) == 0)
                {
                    MessageBox.Show("品號 " + MB001 + " 已經設定過，請改用修改");
                    return;
                }

                textBox6.Text = "";
                SEARCH_PACKAGEMB001("");
                SELECT_PACKAGEMB001(MB001);
                MessageBox.Show("新增完成");
            }
            catch (Exception EX)
            {
                MessageBox.Show("新增失敗：" + EX.Message);
            }
        }

        //包重量-修改
        private void button10_Click(object sender, EventArgs e)
        {
            if (PACKAGEMB001_ROW == null)
            {
                MessageBox.Show("請先選取要修改的資料");
                return;
            }

            try
            {
                decimal PACKAGENUMS;
                if (!CHECK_PACKAGEMB001(out PACKAGENUMS))
                {
                    return;
                }

                string MB001 = textBox7.Text.Trim();

                if (UPDATE_PACKAGEMB001(PACKAGEMB001_ROW, MB001, textBox8.Text.Trim(), PACKAGENUMS) == 0)
                {
                    MessageBox.Show("沒有修改：品號 " + MB001 + " 已經設定過，或資料已被其他人異動，請重新查詢");
                    return;
                }

                textBox6.Text = "";
                SEARCH_PACKAGEMB001("");
                SELECT_PACKAGEMB001(MB001);
                MessageBox.Show("修改完成");
            }
            catch (Exception EX)
            {
                MessageBox.Show("修改失敗：" + EX.Message);
            }
        }

        //包重量-刪除
        private void button11_Click(object sender, EventArgs e)
        {
            if (PACKAGEMB001_ROW == null)
            {
                MessageBox.Show("請先選取要刪除的資料");
                return;
            }

            string MESSAGE = "確定要刪除？\r\n" + PACKAGEMB001_ROW["品號"] + " " + PACKAGEMB001_ROW["品名"]
                + "\r\n包重量：" + FORMAT_PACKAGENUMS(PACKAGEMB001_ROW["包重量"]);
            if (MessageBox.Show(MESSAGE, "刪除", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            {
                return;
            }

            try
            {
                int COUNT = DELETE_PACKAGEMB001(PACKAGEMB001_ROW);

                SEARCH_PACKAGEMB001(textBox6.Text.Trim());
                MessageBox.Show(COUNT == 0 ? "沒有刪除：資料已被其他人異動，已重新查詢" : "刪除完成");
            }
            catch (Exception EX)
            {
                MessageBox.Show("刪除失敗：" + EX.Message);
            }
        }

        //包重量-清除
        private void button12_Click(object sender, EventArgs e)
        {
            CLEAR_PACKAGEMB001();
            textBox7.Focus();
        }
        #endregion


    }
}
