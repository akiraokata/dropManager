
import java.io.BufferedReader;
import java.io.File;
import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStreamReader;
import java.net.HttpURLConnection;
import java.net.URL;
import java.util.Iterator;

import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

/**
 * Created by rajeevkumarsingh on 18/12/17.
 */

public class ExcelReader {
    public static final String SAMPLE_XLS_FILE_PATH = "./Vendas.xls";
    public static final String SAMPLE_XLS_OUT_FILE_PATH = "./Vendas2.xls";
    //public static final String URL_API = "https://api.rastrearpedidos.com.br/api/rastreio/v1?codigo=";
    //public static final String URL_API = "https://www.linkcorreios.com.br/?id2=";
    //public static final String URL_API = "https://global.cainiao.com/detail.htm?mailNoList=";
    //public static final String URL_API = "https://api.melhorrastreio.com.br/api/v1/trackings/";
    //public static final String URL_API = "https://www.muambator.com.br/pacotes/CR/detalhes";
    public static final String URL_API = "https://linketrack.com/track?codigo=";
    //public static final String URL_API = "https://proxyapp.correios.com.br/v1/sro-rastro/";
    //public static final String  MSG_ENTREGUE = "Entrega Efetuada";
    public static final String MSG_ENTREGUE = "Objeto entregue ao destinatário";
    public static final String MSG_ENTREGUE2 = "\"status\":\"DELIVERED\"";
    public static final String MSG_FALHA_1 = "Objeto aguardando retirada no endereço indicado";
    public static final String MSG_FALHA_2 = "Objeto não entregue";
    //public static final String MSG_FALHA_2 = "Objeto não entregue - carteiro não atendido";
    public static final String MSG_FALHA_3 = "Objeto encaminhado para retirada no endereço indicado";
    public static final String MSG_FALHA_4 = "Objeto roubado dos Correios";

    public static final String MSG_FALHA_5 = "Aguardando pagamento";
    public static final String MSG_FALHA_6 = "Aguardando pagamento";

    public static final String MSG_FALHA_DEVOLVIDO = "Objeto devolvido ao país de origem";
   // public static final String MSG_FALHA_4 = "Objeto não entregue - endereço incorreto";
   // public static final String MSG_FALHA_5 = "Objeto não entregue - cliente recusou-se a receber o objeto";
    public static final int STATUS_NAO_ENTREGUE = 0;
    public static final int STATUS_ENTREGUE = 1;
    public static final int STATUS_FALHA_ENTREGA = 2;
    public static final int STATUS_AGUARDANDO_PAGAMENTO = 3;
	private static final String URL_GLOBAL_GET_TRACKING_CODE = "https://global.cainiao.com/global/detail.json?mailNos=";
	private static final String URL_RASTREAMENTO_CORREIOS = "https://rastreamentocorreios.info/consulta/";
	private static final int STATUS_FALHA_IMPORTACAO = 4;
    

    public static void main(String[] args) throws IOException {
        		
 	   ajustarEntregas( "ALIEXPRESS");
 	  //ajustarEntregas( "YALLIE");
 	
    	

    }

	private static void ajustarEntregas(String PLAN1) throws FileNotFoundException, IOException {
		Workbook workbook = null;
 
    	try {
        	//marcarEntregue(null);
        	
        	verificarStatusEntrega("NM249652161BR");
        	
        	

            // Creating a Workbook from an Excel file (.xls or .xlsx)
            workbook = WorkbookFactory.create(new File(SAMPLE_XLS_FILE_PATH));


            // Getting the Sheet at index zero
            Sheet sheet = workbook.getSheet(PLAN1);


            // Create a DataFormatter to format and get each cell's value as String
            DataFormatter dataFormatter = new DataFormatter();

            // 1. You can obtain a rowIterator and columnIterator and iterate over them
            Iterator<Row> rowIterator = sheet.rowIterator();
            int i = 0;
            while (rowIterator.hasNext()) {
                Row row = rowIterator.next();

                // Now let's iterate over the columns of the current row

                    Cell cell = row.getCell(12);
                    String cellValue = dataFormatter.formatCellValue(cell).trim();
                    System.out.print((i++) + " "+cellValue + "\t");
                    if(cellValue.equalsIgnoreCase("Pendente")||cellValue.equalsIgnoreCase("Falha")) {
                        cell = row.getCell(9);
                        cellValue = dataFormatter.formatCellValue(cell);
                        System.out.print(cellValue + "\t"); 
                        if(cellValue.indexOf("NA024488591BR")>0) {
                            System.out.print(cellValue + "\t"); 
                        }
                        cell = row.getCell(10);
                        String linkNacional = dataFormatter.formatCellValue(cell);
                        if(linkNacional.isEmpty()) {
                        	if(cellValue.isEmpty()) {
                        		continue;
                        	}
                			linkNacional = getTrackingCode(cellValue);
                			linkNacional = linkNacional.replace("\n", "");
                			linkNacional = linkNacional.trim();
                        	if(linkNacional.length()>13) {
                              	linkNacional = recuperarLinkNacional(linkNacional); 
                        	}
                        	if(!linkNacional.isEmpty()) {
                             	row.createCell(10,CellType.STRING).setCellValue("https://global.cainiao.com/detail.htm?mailNoList="+linkNacional);
                             	cell = row.getCell(10);
                             	cellValue = dataFormatter.formatCellValue(cell);	
                        	}

                        }else {
                        	linkNacional = getTrackingCode(linkNacional);
                        	if(linkNacional == null) {
                        		continue;
                        	}
                        }
                        
                        int status = verificarStatusEntrega(linkNacional);
                        if(status == STATUS_ENTREGUE) {
                        	row.getCell(12).setCellValue("Entregue");
                        	//marcarEntregue(row);
                        	//enviarMensagemFeedback(row);
                        	
                        }else if(status ==  STATUS_FALHA_ENTREGA){
                        	row.getCell(12).setCellValue("Falha");
                        }else if(status ==  STATUS_AGUARDANDO_PAGAMENTO){
                        	row.getCell(12).setCellValue("Falha");
                        	row.getCell(13).setCellValue("taxado");
                        	System.out.println("taxado");
                        }else if(status ==  STATUS_FALHA_IMPORTACAO){
                        	row.getCell(12).setCellValue("Falha");
                        	row.getCell(13).setCellValue("não autorizado alfandega");
                        	System.out.println("falha importacao");
                        }
                    }
                    

                    
                    
                
                System.out.println();
            }

    	}catch(Exception e) {
    		e.printStackTrace();
    	}finally {
            FileOutputStream fileOutputStream = new FileOutputStream(SAMPLE_XLS_OUT_FILE_PATH);

            workbook.write(fileOutputStream);
            fileOutputStream.close();
            // Closing the workbook
            workbook.close();
    	}
	}

	private static String getTrackingCode(String cellValue) {
		String linkNacional;
		int inicio = cellValue.indexOf("=");
		if(inicio+3>cellValue.length()) {
			return "";
		}
		if(inicio<0) {
			inicio = cellValue.lastIndexOf("/");
		}
		linkNacional = cellValue.substring(inicio+1);
		return linkNacional;
	}

//    private static void marcarEntregue(Row row) {
//    	System.setProperty("webdriver.chrome.driver",
//                "/Users/akira/chromedriver");
//         WebDriver browser = new ChromeDriver();
//         browser.get("https://www.mercadolivre.com.br/vendas/4835239082/detalhe"); 
//        
//         String locator = "//main[@id='root-app']/div/div/div/div[3]/div/div/div/div/div[2]/button/span";
//         browser.findElement(By.xpath(locator)).click();
//         
//      
//         browser.findElement(By.xpath("//div[5]/div/div/div[2]/button/span")).click();
//         
//         
//         browser.findElement(By.xpath("//main[@id='root-app']/div/div/div/div[2]/div/div/div[2]/div/div[2]/a/span")).click();
//         
//         String feedback= "Olá, tudo bem?\\nGostaria de saber se recebeu tudo certinho?\\nCaso positivo, pode dar sua opinião a respeito da nossa negociação no link abaixo:\\nhttps://feedback.mercadolivre.com.br/feedback?orderId=4835239082\\nVeja os novos produtos em nossa loja\\nhttps://lista.mercadolivre.com.br/_CustId_199908648\\nObrigado e fique com Deus!\\nAté breve,\\nAkira";
//         browser.findElement(By.xpath("css=.messagewrapper__text-write")).sendKeys("value" ,feedback);
//         
//         JavascriptExecutor jse = (JavascriptExecutor)browser;
//         jse.executeScript("document.getElementById('gbqfb').click();");
//		
//	}

	private static void enviarMensagemFeedback(Row row) {
		// TODO Auto-generated method stub
		
	}
	
	private static int recuperarCodigoNaoDisponivel(String cellValue) {
		int status = STATUS_NAO_ENTREGUE;
    	try {
    		
    		
    		URL url = new URL(URL_GLOBAL_GET_TRACKING_CODE+cellValue);
    		HttpURLConnection conn = (HttpURLConnection) url.openConnection();
            
    		conn.setRequestMethod("GET");
    		conn.setRequestProperty("Accept", "application/json");
    		if (conn.getResponseCode() != 200) {
    			throw new RuntimeException("Failed : HTTP Error code : " + conn.getResponseCode());
    		}
    		InputStreamReader in = new InputStreamReader(conn.getInputStream());
    		BufferedReader br = new BufferedReader(in);
    		String output;
    		//String entregue = "Your parcel has been successfully delivered";
    		String Achou = MSG_ENTREGUE2;
    		
    		StringBuilder sb = new StringBuilder();
    		while ((output = br.readLine()) != null) {
    			sb.append(output);
    		}
    		
    		if(sb.indexOf(Achou)>0) {
    			status = STATUS_ENTREGUE;
				System.out.println(true);
			}
    		conn.disconnect();
		} catch (Exception e) {
			e.printStackTrace();
		}

		return status;
	}
	
	

	private static String recuperarLinkNacional(String cellValue) {
    	String  linkNacional = "";
    	try {
    		
    		
    		URL url = new URL(URL_GLOBAL_GET_TRACKING_CODE+cellValue);
    		HttpURLConnection conn = (HttpURLConnection) url.openConnection();
            
    		conn.setRequestMethod("GET");
    		conn.setRequestProperty("Accept", "application/json");
    		if (conn.getResponseCode() != 200) {
    			throw new RuntimeException("Failed : HTTP Error code : " + conn.getResponseCode());
    		}
    		InputStreamReader in = new InputStreamReader(conn.getInputStream());
    		BufferedReader br = new BufferedReader(in);
    		String output;
    		//String entregue = "Your parcel has been successfully delivered";
    		String Achou = "Latest Tracking Number";
    		
    		StringBuilder sb = new StringBuilder();
    		while ((output = br.readLine()) != null) {
    			sb.append(output);
    		}
    		
    		if(sb.indexOf(Achou)>0) {
    			int inicio = sb.indexOf(Achou)+Achou.length();
    			linkNacional = sb.substring(inicio+3,inicio+16);
				System.out.println(linkNacional);
			}
    		conn.disconnect();
		} catch (Exception e) {
			e.printStackTrace();
		}

		return linkNacional;
	}
    
    


	private static int verificarStatusEntrega(String link) {
		
    	int status = STATUS_NAO_ENTREGUE;
    	try {
    		
    		
    		URL url = new URL(URL_API.concat(link));
    		HttpURLConnection conn = (HttpURLConnection) url.openConnection();
            
    		conn.setRequestMethod("GET");
    		conn.setRequestProperty("Accept", "application/json");
    		if (conn.getResponseCode() != 200) {
    			throw new RuntimeException("Failed : HTTP Error code : " + conn.getResponseCode());
    		}
    		InputStreamReader in = new InputStreamReader(conn.getInputStream());
    		BufferedReader br = new BufferedReader(in);
    		String output;
    		//String entregue = "Objeto entregue ao destinatário";
    		//String entregue = "Your parcel has been successfully delivered";
    		//String entregue = "Your parcel has been successfully delivered";
    		//String entregue = "<p>Delivered</p>";
    		
    		
    		StringBuilder sb = new StringBuilder();
    		while ((output = br.readLine()) != null) {
    			sb.append(output);
    		}
    		if(sb.indexOf(MSG_ENTREGUE)>0) {
    			status = STATUS_ENTREGUE;
				System.out.println(true);
				
			}else if(sb.indexOf(MSG_FALHA_1)>0||sb.indexOf(MSG_FALHA_2)>0||sb.indexOf(MSG_FALHA_3)>0||sb.indexOf(MSG_FALHA_4)>0) {
				status = STATUS_FALHA_ENTREGA;
				System.out.println(true);
			}else if(sb.toString().toUpperCase().indexOf(MSG_FALHA_5.toUpperCase())>0||sb.toString().toUpperCase().indexOf(MSG_FALHA_6.toUpperCase())>0) {
				status = STATUS_AGUARDANDO_PAGAMENTO;
				System.out.println(true);
			} else if(sb.toString().toUpperCase().indexOf("não foi autorizada".toUpperCase())>0){
				status = STATUS_FALHA_IMPORTACAO;
				System.out.println(true);
			}else if(sb.indexOf("Código indisponível")>0) {
				String newLink = recuperarLinkNacional(link);
				if(newLink.isEmpty()) {
					status = recuperarCodigoNaoDisponivel(link);	
				}else {
					status = verificarStatusEntrega(newLink);	
				}
				
			}
    		conn.disconnect();
		} catch (Exception e) {
			// TODO: handle exception
		}

		return status;
	}

	private static void printCellValue(Cell cell) {
        switch (cell.getCellTypeEnum()) {
            case BOOLEAN:
                System.out.print(cell.getBooleanCellValue());
                break;
            case STRING:
                System.out.print(cell.getRichStringCellValue().getString());
                break;
            case NUMERIC:
                if (DateUtil.isCellDateFormatted(cell)) {
                    System.out.print(cell.getDateCellValue());
                } else {
                    System.out.print(cell.getNumericCellValue());
                }
                break;
            case FORMULA:
                System.out.print(cell.getCellFormula());
                break;
            case BLANK:
                System.out.print("");
                break;
            default:
                System.out.print("");
        }

        System.out.print("\t");
    }
}