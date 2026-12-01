package com.neo.hr.dutty;

import java.io.BufferedReader;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.InputStreamReader;
import java.sql.Connection;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.Statement;

import org.apache.poi.hssf.usermodel.HSSFCellStyle;
import org.apache.poi.hssf.usermodel.HSSFFont;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.poifs.filesystem.POIFSFileSystem;
import org.apache.poi.ss.usermodel.IndexedColors;
import org.apache.poi.ss.usermodel.Row;

import com.neo.mistw.utils.ConnectionPoolBean;

public class DutyAlarmTX {
	private static Connection con1 = null;
	 
	private static String filePath = "F:\\出勤\\ADEF_201702.TXT";
	private static String start_date="170201"; //前面會補上20
	private static String end_date="170228";//前面會補上20
	private static String template="F:\\Document\\[Document]\\@公司相關文件\\[IT]\\出勤\\template.xls";
	private static String target="F:\\出勤\\20"+start_date.substring(0,4)+"_All.xls";
	
	/**
	 * @param args
	 */
	public static void main(String[] args) {
		try {
			DutyAlarmTX dt = new DutyAlarmTX();
			dt.mainflow();
		} catch (Exception e) {
			System.out.println(e);
		}
	}

	private void mainflow() throws Exception {
		ConnectionPoolBean connBean=new ConnectionPoolBean();
		
		try {
			 con1= connBean.getConnectionByDirect("NEOTECDB");
			 con1.setAutoCommit(true);
			 
			 transferData();
			 System.out.println("transfer data ok!");
			 
			 genExcel();
			 System.out.println("Generate Excel ok!");
			 
		} catch (Exception e) {
			throw new Exception("mainflow():" + e);
		}finally{
			con1.close();
			 
		}
	}
	
	
	private void transferData() throws Exception{
		Statement stmt1 = null;// for bom from main sql
	    PreparedStatement pstmt = null;	    
	    ResultSet rs = null;
	    String sql1 = "";
	    String sql2 = "";
	    String sql2_1 = "";
	    String sql3 = "";
	    String sql4 = "";
	    String sql5 = "";
	    String sql6 = "";
	    String tmpsql = "";
	    
	    String ary[]=null;
	    try {
			 
			    
			sql1="delete dutty_rec where rcdate between  '20"+start_date+"' and '20"+end_date +"'";
			
			sql2="insert dutty_rec(dept,rcdate,week,empname,nickname,cardno,rctime,empno,hostno) values(?,?,?,?,?,?,?,?,?)";
			pstmt=con1.prepareStatement(sql2);
			 
			//修正門禁機器設定錯誤的部門問題
			sql2_1="update dutty_rec set dept=(select d.edeptname from dept d,employee e where e.dept_id=d.dept_id and e.empid= empno) where rcdate >= '20"+start_date.substring(0,4)+"' ";
			
			sql3="delete dutty_daily where rcdate between '20"+start_date+"' and '20"+end_date+"'";
			
			sql4="insert into dutty_daily(empno,dept,empname,nickname,rcdate,week,rtime,ltime,r_status,r_latetime,l_status,l_earlytime,normaltime,holidaytime) "
				+"select empno,dept, empname,nickname,rcdate rd,week, min(rctime)  rtime,max(rctime) ltime, "
				+"case when ( week between 1 and 5 ) then (case when  min(rctime) > '08:30:00' then 'late' else 'ok' end) else '' end  r_status, "
				+"case when ( week between 1 and 5 ) then (case when  min(rctime) > '08:30:00' then min(rctime)-convert(datetime,'08:30:00') else '' end ) else '' end r_latetime, "
				+"case when ( week between 1 and 5 ) then (case when  (max(rctime) < '18:00:00' )then 'early' else (case when max(rctime) >'18:30:00' then 'overtime' else '' end) end ) else '' end l_status, "
				+"case when ( week between 1 and 5 ) then (case when  (max(rctime) < '18:00:00' )then (convert(datetime,'18:00:00')-max(rctime)) else '' end ) else '' end l_earlytime, "
				+"case when ( week between 1 and 5 ) then (case when max(rctime) >'18:30:00' then (max(rctime) - convert(datetime,'18:30:00')) else '' end)  else '' end normaltime, "
				+"case when ( week between 6 and 7 ) then max(rctime) - min(rctime) else '' end holidaytime " 
				+"from dutty_rec " 
				//+"where rcdate between '20"+start_date+"' and '20"+end_date+"' "  
				+"where rcdate between '20150805' and '20"+end_date+"' "
				+"group by dept,empno, empname,nickname,rcdate,week "
				+"order by rcdate,empno,  dept,empname,nickname ";
			
			tmpsql="insert into dutty_daily(empno,dept,empname,nickname,rcdate,week,rtime,ltime,r_status,r_latetime,l_status,l_earlytime,normaltime,holidaytime) "
					+"select empno,dept, empname,nickname,rcdate rd,week, min(rctime)  rtime,max(rctime) ltime, "
					+"case when ( week between 1 and 5 ) then (case when  min(rctime) > '09:00:00' then 'late' else 'ok' end) else '' end  r_status, "
					+"case when ( week between 1 and 5 ) then (case when  min(rctime) > '09:00:00' then min(rctime)-convert(datetime,'09:00:00') else '' end ) else '' end r_latetime, "
					+"case when ( week between 1 and 5 ) then (case when  (max(rctime) < '18:00:00' )then 'early' else (case when max(rctime) >'18:30:00' then 'overtime' else '' end) end ) else '' end l_status, "
					+"case when ( week between 1 and 5 ) then (case when  (max(rctime) < '18:00:00' )then (convert(datetime,'18:00:00')-max(rctime)) else '' end ) else '' end l_earlytime, "
					+"case when ( week between 1 and 5 ) then (case when max(rctime) >'18:30:00' then (max(rctime) - convert(datetime,'18:30:00')) else '' end)  else '' end normaltime, "
					+"case when ( week between 6 and 7 ) then max(rctime) - min(rctime) else '' end holidaytime " 
					+"from dutty_rec " 
					+"where rcdate between '20150801' and '20150804' "  
					+"group by dept,empno, empname,nickname,rcdate,week "
					+"order by rcdate,empno,  dept,empname,nickname ";
			
			
			sql5="delete dutty_mon where  yyyymm between '20"+start_date.substring(0,4)+"' and '20"+end_date.substring(0,4)+"'";
			
			sql6="insert into dutty_mon(empno,dept,empname,nickname,realworkday,latetimes,lateMinute,earlytimes,earlyMinute,n_overtimes,n_overMinute,h_overtimes,h_overMinute,yyyymm) "
				+"select empno,dept,empname,nickname,count(sn) realworkday, "
				+"sum(case when r_status='late' then 1 else 0 end) latetimes, "
				+"sum( datediff(minute,0,r_latetime )) lateMinute, "
				+"sum(case when l_status='early' then 1 else 0 end) earlytimes, "
				+"sum( datediff(minute,0,l_earlytime )) earlyMinute, "
				+"sum( case when l_status='overtime' and week between 1 and 5 then 1 else 0 end) n_overtimes, "
				+"sum( datediff(minute,0,normaltime )) n_overMinute, "
				+"sum( case when week between 6 and 7 then 1 else 0 end) h_overtimes, "
				+"sum( datediff(minute,0,holidaytime )) h_overMinute , "
				+"substring(rcdate,1,6) yyyymm "
				+"from dutty_daily where rcdate between '20"+start_date+"' and '20"+end_date+"' "  
				+"group by empno,dept,empname,nickname,substring(rcdate,1,6)";
		 
		    
		    stmt1=con1.createStatement();
	 
		    //delete dutty_rec
		 
		    stmt1.execute(sql1);
		    System.out.println("==delete dutty_rec===");
		    
		    
			BufferedReader br = new BufferedReader(new InputStreamReader(new FileInputStream(filePath), "big5"));
			StringBuffer buff = new StringBuffer();
			String temp = null;
			while ((temp = br.readLine()) != null) { 
				ary=temp.split(",");
				pstmt.setString(1,ary[0]);
				pstmt.setString(2,"20"+ary[1]);
				pstmt.setInt(3,Integer.parseInt(ary[2]));
				pstmt.setString(4,ary[3]);
				pstmt.setString(5,ary[4]);
				pstmt.setString(6,ary[5]);
				pstmt.setString(7,ary[6]);
				pstmt.setString(8,ary[7]);
				pstmt.setString(9,ary[8]); 
				pstmt.execute();
			}
			 
			br.close();

			System.out.println("===轉完dutty_rec===");
			//修正部門錯誤問題
			stmt1.execute(sql2_1);		 
			
			stmt1.execute(sql3);
			stmt1.execute(sql4);
			stmt1.execute(tmpsql);
			System.out.println("===轉完dutty_daily===");
			
			
			
			
		 
		    System.out.println("==statrt=");
			stmt1.execute(sql5);
			stmt1.execute(sql6);
			System.out.println("===轉完dutty_mon===");
			
			System.out.println("Finish!");
		} catch (Exception e) {
			throw new Exception("mainflow():" + e);
		}finally{
			 
		}
		
	}
	
	
	private void genExcel() throws Exception{
		String sql1="";
		String sql2="";
		PreparedStatement pstmt1 = null;	    
		PreparedStatement pstmt2 = null;
		FileOutputStream fileOut=null;
		
		ResultSet rs=null;
		int row_index=0;
		try{
			
			sql1="select empno,dept,empname,nickname,rcdate,week,convert(varchar(12),rtime,108)  rtime,"
					+"convert(varchar(12),ltime,108)   ltime,r_status,convert(varchar(12),r_latetime  ,108) r_latetime, "
					+"l_status,case when l_status='early' then convert(varchar(12),l_earlytime  ,108) else '' end l_earlytime,"
					+"case when l_status='overtime' then convert(varchar(12),normaltime  ,108) else '' end normaltime,"
					+"case when week in (6,7) then convert(varchar(12),holidaytime  ,108) else '' end holidaytime "
					+" from dutty_daily where rcdate between  '20"+start_date+"' and '20"+ end_date+"' "
					+" and empno not in ('','100282','150') and empname !='庫房2' order by dept,empno,rcdate";
			pstmt1=con1.prepareStatement(sql1);
			
			sql2="select   empno,dept,empname,nickname,needworkday,realworkday,"
				+"latetimes, convert(varchar,lateMinute / 60 )  +':'+convert(varchar,lateMinute % 60 ) lateMinute,"
				+"earlytimes, convert(varchar,earlyMinute / 60 )  +':'+convert(varchar,earlyMinute % 60 ) earlyMinute,"  
				+"n_overtimes,convert(varchar,n_overMinute / 60 )  +':'+convert(varchar,n_overMinute % 60 ) n_overMinute," 
				+"h_overtimes, convert(varchar,h_overMinute / 60 )  +':'+convert(varchar,h_overMinute % 60 ) h_overMinute " 
				+" from dutty_mon where yyyymm='20"+start_date.substring(0,4)+"' " 
				+"and empno not in ('','100282','150') and empname !='庫房2'  order by dept,empno "	;
			pstmt2=con1.prepareStatement(sql2);
			System.out.println("aaa");
			//read & create Excel
			POIFSFileSystem fs = new POIFSFileSystem( new FileInputStream(template));
			HSSFWorkbook wb = new  HSSFWorkbook(fs, true);
			HSSFSheet sheet1 = wb.getSheetAt(0);
			HSSFSheet sheet2 = wb.getSheetAt(1);
			 
			//==========Style
			HSSFFont font_default = wb.createFont(); 
			HSSFCellStyle style_default = wb.createCellStyle();
			style_default.setFont(font_default);
			style_default.setAlignment(HSSFCellStyle.ALIGN_CENTER); //置中
			style_default.setBorderBottom((short)1);
			style_default.setBorderLeft((short)1);
			style_default.setBorderRight((short)1);
			style_default.setBorderTop((short)1);
			 
			HSSFFont font_red = wb.createFont();
			font_red.setColor(IndexedColors.RED.getIndex());
			HSSFCellStyle style_red = wb.createCellStyle();
			style_red.setFont(font_red);
			style_red.setAlignment(HSSFCellStyle.ALIGN_CENTER); //置中
			style_red.setBorderBottom((short)1);
			style_red.setBorderLeft((short)1);
			style_red.setBorderRight((short)1);
			style_red.setBorderTop((short)1);
			
			HSSFFont font_blue = wb.createFont();
			font_blue.setColor(IndexedColors.BLUE.getIndex());
			HSSFCellStyle style_blue = wb.createCellStyle();
			style_blue.setFont(font_blue);
			style_blue.setAlignment(HSSFCellStyle.ALIGN_CENTER);  
			style_blue.setBorderBottom((short)1);
			style_blue.setBorderLeft((short)1);
			style_blue.setBorderRight((short)1);
			style_blue.setBorderTop((short)1);
			System.out.println("ddd");
			//**==========Sheet 1==============
			
			row_index=2;
			rs=pstmt1.executeQuery();
			while(rs.next()){
				Row row = sheet1.getRow(row_index);
				 
				row.createCell(0).setCellValue(""+rs.getString("empno")); 
				row.createCell(1).setCellValue(""+rs.getString("dept"));
				row.createCell(2).setCellValue(""+rs.getString("empname"));
				row.createCell(3).setCellValue(""+rs.getString("nickname"));
				row.createCell(4).setCellValue(""+rs.getString("rcdate"));
				row.createCell(5).setCellValue(""+rs.getString("week"));
				row.createCell(6).setCellValue(""+rs.getString("rtime"));
				row.createCell(7).setCellValue(""+rs.getString("ltime"));
				 
				for(int i=0;i<=7;i++){
					row.getCell(i).setCellStyle(style_default);
				} 
				row.createCell(8).setCellValue(""+rs.getString("r_status"));
				row.createCell(9).setCellValue(""+rs.getString("r_latetime"));
			 
				if("late".equals(""+rs.getString("r_status"))){
					row.getCell(8).setCellStyle(style_red);
					row.getCell(9).setCellStyle(style_red);		
				}else{
					row.getCell(8).setCellStyle(style_default);
					row.getCell(9).setCellStyle(style_default);	
				}
				row.createCell(10).setCellValue(""+rs.getString("l_status"));
				row.createCell(11).setCellValue(""+rs.getString("l_earlytime"));
				row.createCell(12).setCellValue(""+rs.getString("normaltime"));
				 
				if("early".equals(""+rs.getString("l_status"))){
					row.getCell(10).setCellStyle(style_red);
					row.getCell(11).setCellStyle(style_red);
					row.getCell(12).setCellStyle(style_default);
				}else if("overtime".equals(""+rs.getString("l_status"))){
					row.getCell(10).setCellStyle(style_blue);
					row.getCell(11).setCellStyle(style_default);
					row.getCell(12).setCellStyle(style_blue);		
				}else{
					row.getCell(10).setCellStyle(style_default);	
					row.getCell(11).setCellStyle(style_default);	
					row.getCell(12).setCellStyle(style_default);
				}
				 
				row.createCell(13).setCellValue(""+rs.getString("holidaytime"));
				row.getCell(13).setCellStyle(style_blue);		
				
				row_index++;
			}
			System.out.println("Sheet 1 ok !");
			
			///**==========Sheet 2==============
		 
			row_index=2;
			rs=pstmt2.executeQuery();
			 
			while(rs.next()){
				Row row = sheet2.getRow(row_index);
				 
				row.createCell(0).setCellValue(rs.getString("empno"));
				row.createCell(1).setCellValue(rs.getString("dept"));
				row.createCell(2).setCellValue(rs.getString("empname"));
				row.createCell(3).setCellValue(rs.getString("nickname"));
				row.createCell(4).setCellValue(rs.getString("needworkday"));
				row.createCell(5).setCellValue(rs.getString("realworkday"));				 
				row.createCell(6).setCellValue(rs.getString("latetimes"));				 
				row.createCell(7).setCellValue(rs.getString("lateMinute"));				
				row.createCell(8).setCellValue(rs.getString("earlytimes"));			 
				row.createCell(9).setCellValue(rs.getString("earlyMinute"));
				row.createCell(10).setCellValue(rs.getString("n_overtimes"));
				row.createCell(11).setCellValue(rs.getString("n_overMinute"));				 
				row.createCell(12).setCellValue(rs.getString("h_overtimes"));
				row.createCell(13).setCellValue(rs.getString("h_overMinute"));
				
				for(int i=0;i<=13;i++){
					row.getCell(i).setCellStyle(style_default);
				}
				
				row_index++;
			}
			 
			
			System.out.println("Sheet 2 ok !");
			fileOut = new FileOutputStream(target); 
			wb.write(fileOut);
			
			 
 
			
			
			
			
		}catch(Exception e){
			
			 fileOut.close();
			
		}
		
	}
	

}
