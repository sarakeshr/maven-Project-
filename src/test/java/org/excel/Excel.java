package org.excel;

import java.io.File;
import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.List;

import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;

public class Excel {

	public static void main(String[] args) throws FileNotFoundException,IOException {
		// TODO Auto-generated method stub
		File file = new File(".//target//changes trackon.xlsx");
		
		FileOutputStream f = new FileOutputStream(file);
		HSSWorkbook work = new HSSWorkbook();
		HSSFSheet sheet = work.createSheet("june");
		HSSFRow row = row.createRow(0);
		HSSFCell col = row.createCell(0);
		col.setCellValue("Student Name");
		
		//for continously writing the names in every row and column 
		//so that we can avoid writing manually 
		
		List<String> name = new ArrayList();
		name.add("santhosh");
		name.add("prince");
		name.add("vasanth");
		name.add("sunil");
		name.add("viswa");
		
		for (int i = 0;i< name.size(); i++) {
			HSSFRow r = sheet.createRow(i+1);//row created 
			HSSFCell c = r.createcell(0);
			c.setCellValue(name.get(i));
			
		}
		
		work.write(f);
		work.close();
		
		//READ file excel
		
		FileInputStream f1 = new FileInputStream(file);
		HSSFWorkBook w1 = new HSSFWorkbook(w1);
		//for input stream we can give here itself to read
		HSSFSheet s2 = w1.getsheet("june");
		HSSFRow r1 = s1.getRow(3);
		r1.getCell c1 = r1.getCell(0);
		
		String n = c1.getStringCellValue();
		System.out.println(n);
		
		
		

	}

}
