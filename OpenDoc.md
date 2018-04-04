  package Arquivo;

  import Classe.DeclaracaoTableModel;
  import Classe.TableData;
  import Classe.Venda;
  import View.ViewProduto;
  import java.io.File;
  import java.io.FileInputStream;
  import java.io.FileNotFoundException;
  import java.io.IOException;
  import java.text.DateFormat;
  import java.text.ParseException;
  import java.text.SimpleDateFormat;
  import java.time.format.DateTimeFormatter;
  import java.util.ArrayList;
  import java.util.Date;
  import java.util.Iterator;
  import java.util.List;
   
  import org.apache.poi.hssf.usermodel.HSSFSheet;
  import org.apache.poi.hssf.usermodel.HSSFWorkbook;
  import org.apache.poi.ss.usermodel.Cell;
  import org.apache.poi.ss.usermodel.Row;

public class OpenDoc
{

    private static final String fileName = "C:/teste/model.xls";
    
    public static Date getData;  
    public static float valorVenda = 0;
    public static String []
            filial,
            formaPagamento;

    public static void main (String[] args) throws IOException, ParseException
    {
        
        List<Venda> listaVenda = new ArrayList<Venda> ();
        List<TableData> listaTd = new ArrayList<TableData> ();
        
        try
        {
            FileInputStream arquivo = new FileInputStream(new File(OpenDoc.fileName));
            
            HSSFWorkbook workbook = new HSSFWorkbook(arquivo);
            
            HSSFSheet sheetVendas = workbook.getSheetAt(0);
            
            Iterator<Row> rowIterator = sheetVendas.iterator();
            
            while(rowIterator.hasNext())
            {
                Row row = rowIterator.next();
                Iterator <Cell> cellIterator = row.cellIterator();
                
                if(row.getRowNum() <= 7)
                {
                    continue;
                }
         
                Venda venda = new Venda ();
                TableData td = new TableData();
                
                listaVenda.add(venda);
                listaTd.add(td);
                
                while(cellIterator.hasNext())
                {
                    Cell cell = cellIterator.next();
                    DeclaracaoTableModel model = new DeclaracaoTableModel();
                    
                    switch (cell.getColumnIndex())
                    {
                        case 0: 
                                venda.setFilial(cell.getStringCellValue());
                                
                                break;
                        case 1:
                                venda.setCampo1((int) cell.getNumericCellValue());
                                break;
                                
                        case 2:
                                venda.setCampo2((int) cell.getNumericCellValue());
                                break;
                                
                        case 3: 
                                venda.setData(cell.getDateCellValue());
                                getData = venda.getData();
                                break; 
                                
                        case 4:
                                venda.setCampo4(cell.getStringCellValue());
                                break;
                                
                        case 5:
                                venda.setCampo5((int) cell.getNumericCellValue());
                                break;
                                
                        case 6: 
                                venda.setFormaPagamento(cell.getStringCellValue());
                                break;
                                
                        case 7:
                                venda.setCampo7((float) cell.getNumericCellValue());
                                break;
                                
                        case 8: 
                                venda.setValorVenda((float) cell.getNumericCellValue());
                                break;
                    }
                    listaVenda.add(venda);
                    model.sizeLines = listaVenda.size();
                }
            } //fim do 1 while
            arquivo.close();
        }
        
        catch(FileNotFoundException e)
        {
            e.printStackTrace();
            System.out.println("Documento nao encontrado");
        }
        
        if(listaVenda.isEmpty())
        {
            System.out.println("Arquivo vazio");
        }
        
        else
        {
            int cont = 0;
            
            SimpleDateFormat fmt = new SimpleDateFormat("dd/MM/yyyy");
            String data = fmt.format(getData);
            TableData td = new TableData ();
            for(Venda venda : listaVenda)
            {
                if(venda.getFilial() == null)
                {
                     
                }
                
                else
                {
                   // System.out.println("Filial: " + venda.getFilial() + " Data " + data + " Forma de pagamento " + venda.getFormaPagamento() + " Valor venda " + venda.getValorVenda());
                      //DeclaracaoTableModel model = new DeclaracaoTableModel();
                      
                    
                      td.setFilial(venda.getFilial());
                      td.setData(venda.getData());
                      td.setFormaPagamento(venda.getFormaPagamento());
                      td.setValorVenda(venda.getValorVenda());
                      
                      //System.out.println(td.getFilial());
                      
                      
                }
            }
        }
    }
    
    
}