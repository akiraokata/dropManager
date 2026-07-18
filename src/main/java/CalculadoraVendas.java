import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.Iterator;

import org.apache.poi.common.usermodel.Hyperlink;
import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

/**
 * Created by rajeevkumarsingh on 18/12/17.
 */

public class CalculadoraVendas {
	
    public static final String MES_REF = "202606"
    		+ "";     											
    												 
    public static final String SAMPLE_XLS_FILE_PATH = "C:\\Users\\akira\\Dropbox\\Akira\\Akira Okata Comercio e Serviço\\vendas\\"+MES_REF+"\\Vendas.xls";
    public static final String SAMPLE_XLS_OUT_FILE_PATH = "C:\\Users\\akira\\Dropbox\\Akira\\Akira Okata Comercio e Serviço\\vendas\\"+MES_REF+"\\Vendas - cópia.xls";

    public static final String COMPRAS_FILE_PATH = "C:\\Users\\akira\\Dropbox\\Akira\\Akira Okata Comercio e Serviço\\vendas\\"+MES_REF+"\\COMPRAS.xls";
    
    
    
    public static void main(String[] args) throws IOException, InvalidFormatException {
 
		  
        Workbook workbookCompras = WorkbookFactory.create(new File(COMPRAS_FILE_PATH));


        // Getting the Sheet at index zero
        Sheet sheetCompras = workbookCompras.getSheet("ALIEXPRESS");
      
    	
    	
    	
  
        Workbook workbook = WorkbookFactory.create(new File(SAMPLE_XLS_FILE_PATH));


        // Getting the Sheet at index zero
        Sheet sheet = workbook.getSheet("Vendas BR");

        // Create a DataFormatter to format and get each cell's value as String
        DataFormatter dataFormatter = new DataFormatter();

        // 1. You can obtain a rowIterator and columnIterator and iterate over them
        Iterator<Row> rowIterator = sheet.rowIterator();
        rowIterator.next();
        rowIterator.next();
        rowIterator.next();
        rowIterator.next();
        while (rowIterator.hasNext()) {
            Row row = rowIterator.next();

            // Now let's iterate over the columns of the current row

                Cell cell = row.getCell(0);
                String cellValue = dataFormatter.formatCellValue(cell);
                //VENDA
                System.out.println(cellValue + "\t");
                Cell valorCompra = getValorCompra(cellValue, sheetCompras.rowIterator());
                if(valorCompra!=null) {
                    cell = row.getCell(9);
                    cellValue = dataFormatter.formatCellValue(cell);
                    System.out.println(cellValue + "\t");
                    row.getCell(9).setCellValue(valorCompra.getNumericCellValue());                                                      
                }
                            
        }
        FileOutputStream fileOutputStream = new FileOutputStream(SAMPLE_XLS_OUT_FILE_PATH);

        workbook.write(fileOutputStream);
        fileOutputStream.close();
        // Closing the workbook
        workbook.close();
        
        System.out.print("FINALIZOU");
    }



	private static Cell getValorCompra(String cellValue, Iterator<Row> rowIterator) {
	      DataFormatter dataFormatter = new DataFormatter();
        rowIterator.next();
        while (rowIterator.hasNext()) {
            Row row = rowIterator.next();
        	 Cell cell = row.getCell(8);
        	 if(cell!=null) {
            	 Hyperlink h = cell.getHyperlink();
            	 if(h!=null && h.getAddress().contains(cellValue)) {
            		 return row.getCell(6);
            	 }  		 
        	 }

        	 
        }
        
        return null;
	}


}