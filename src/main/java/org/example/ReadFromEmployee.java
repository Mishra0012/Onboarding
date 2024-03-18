package org.example;

import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;

import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.util.Iterator;
import java.util.Scanner;

public class ReadFromEmployee {
    public static void main(String[] args) throws IOException {
        Scanner scanner = new Scanner(System.in);
        File file = new File("C:\\Users\\shara\\intillejeWorkspace\\ExamModule\\src\\main\\resources\\employee.xls");
        FileInputStream fileInputStream = new FileInputStream(file);
        System.out.println("binary format data:"+fileInputStream);
        HSSFWorkbook hssfWorkbook= new HSSFWorkbook(fileInputStream);
        int noOfSheet = hssfWorkbook.getNumberOfSheets();
        System.out.println("no fo sheet in the excel file : "+noOfSheet);

        for(int i = 0; i < noOfSheet; i++) {
            HSSFSheet hssfSheet = hssfWorkbook.getSheetAt(i);
            System.out.println("No Of Rows Present in the sheet "+ (i + 1) +" : "+hssfSheet.getPhysicalNumberOfRows());

            Iterator<Row> rowIterator = hssfSheet.iterator();
            while(rowIterator.hasNext()) {
                Row row = rowIterator.next();
                System.out.println("no of Column in each row :"+row.getPhysicalNumberOfCells());

                Iterator<Cell> cellIterator = row.cellIterator();
                while(cellIterator.hasNext()) {
                    Cell cell = cellIterator.next();
                    System.out.println("Column - " + (cell.getColumnIndex() + 1));
                    System.out.println("Value:");
                    switch (cell.getCellType()) {
                        case STRING:
                            System.out.println(cell.getStringCellValue());
                            break;
                        case NUMERIC:
                            System.out.println(cell.getNumericCellValue());
                            break;
                        case BOOLEAN:
                            System.out.println(cell.getBooleanCellValue());
                            break;
                 }
                }
            }
        }
    }
}
