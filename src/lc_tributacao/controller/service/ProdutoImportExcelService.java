package lc_tributacao.controller.service;

import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.util.ArrayList;
import java.util.List;
import lc_tributacao.model.entities.Produto;
import lc_tributacao.view.TelaInicial;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;

public class ProdutoImportExcelService {
    private final String path;

    public ProdutoImportExcelService(String path) throws IOException {
        this.path = path;
    }

    public List<Produto> getProdutosDoArquivoExcel() throws IOException, FileNotFoundException, NumberFormatException, IllegalStateException {
        return this.listaProdutos();
    }

    private List<Produto> listaProdutos() throws IOException, FileNotFoundException, NumberFormatException, IllegalStateException {
        ArrayList<Produto> produtos = new ArrayList<Produto>();
        HSSFWorkbook workbook = this.lerArquivo(this.path);
        HSSFSheet sheet = workbook.getSheetAt(0);
        for (Row row : sheet) {
            if (row.getRowNum() == 0) continue;
            Produto produto = this.parseLinha(row);
            produtos.add(produto);
        }
        TelaInicial.getLog("\n**** LOG ****\nProdutos na planilha: " + produtos.size());
        return produtos;
    }

    private HSSFWorkbook lerArquivo(String filePath) throws IOException {
        FileInputStream inputStream = new FileInputStream(filePath);
        return new HSSFWorkbook(inputStream, true);
    }

    private Produto parseLinha(Row row) {
        Produto produto = new Produto();
        Cell idProdutoCell = row.getCell(0);
        Cell barrasCell = row.getCell(1);
        Cell nomeCell = row.getCell(2);
        Cell cfopCell = row.getCell(3);
        Cell cstCell = row.getCell(4);
        Cell icmsAliqCell = row.getCell(5);
        Cell icmsAliqRedBcCell = row.getCell(6);
        Cell icmsFcpCell = row.getCell(7);
        Cell icmsStCell = row.getCell(8);
        Cell ncmCell = row.getCell(9);
        Cell cclasstribCell = row.getCell(10);
        Cell cestCell = row.getCell(11);
        Cell pisCell = row.getCell(12);
        Cell pisAliqCell = row.getCell(13);
        Cell cofinsCell = row.getCell(14);
        Cell cofinsAliqCell = row.getCell(15);
        Cell ipiCell = row.getCell(16);
        Cell ipiAliqCell = row.getCell(17);
        Cell origemCell = row.getCell(18);
        Cell obsFiscalCell = row.getCell(19);
        Cell generoCell = row.getCell(20);
        Cell beneficioFiscalCell = row.getCell(21);
        if (idProdutoCell != null) {
            idProdutoCell.setCellType(CellType.STRING);
            produto.setIdProduto(this.returnIntegerValue(idProdutoCell));
        } else {
            produto.setIdProduto(0);
        }
        if (barrasCell != null) {
            barrasCell.setCellType(CellType.STRING);
            produto.setBarras(barrasCell.getStringCellValue());
        } else {
            produto.setBarras("");
        }
        if (nomeCell != null) {
            nomeCell.setCellType(CellType.STRING);
            produto.setNome(nomeCell.getStringCellValue());
        } else {
            produto.setNome("");
        }
        if (cfopCell != null) {
            cfopCell.setCellType(CellType.STRING);
            produto.setCfop(cfopCell.getStringCellValue());
        } else {
            produto.setCfop("");
        }
        if (cstCell != null) {
            cstCell.setCellType(CellType.STRING);
            produto.setCst(this.getCstFormatado(cstCell.getStringCellValue()));
        } else {
            produto.setCst("");
        }
        produto.setIcmsAliq(icmsAliqCell != null ? this.returnDoubleValue(icmsAliqCell) : 0.0);
        produto.setIcmsAliqRedBc(icmsAliqRedBcCell != null ? this.returnDoubleValue(icmsAliqRedBcCell) : 0.0);
        produto.setIcmsFcpAliq(icmsFcpCell != null ? this.returnDoubleValue(icmsFcpCell) : 0.0);
        produto.setIcmsStAliq(icmsStCell != null ? this.returnDoubleValue(icmsStCell) : 0.0);
        if (ncmCell != null) {
            ncmCell.setCellType(CellType.STRING);
            produto.setNcm(this.getNcmFormatado(ncmCell.getStringCellValue()));
        } else {
            produto.setNcm("");
        }
        if (cclasstribCell != null) {
            cclasstribCell.setCellType(CellType.STRING);
            produto.setCclasstrib(cclasstribCell.getStringCellValue().trim());
        } else {
            produto.setCclasstrib("");
        }
        if (cestCell != null) {
            cestCell.setCellType(CellType.STRING);
            produto.setCest(this.getCestFormatado(cestCell.getStringCellValue()));
        } else {
            produto.setCest("");
        }
        if (pisCell != null) {
            pisCell.setCellType(CellType.STRING);
            produto.setPis(this.getPisCofinsIpiFormatado(pisCell.getStringCellValue()));
        } else {
            produto.setPis("07");
        }
        produto.setPisAliq(pisAliqCell != null ? this.returnDoubleValue(pisAliqCell) : 0.0);
        if (cofinsCell != null) {
            cofinsCell.setCellType(CellType.STRING);
            produto.setCofins(this.getPisCofinsIpiFormatado(cofinsCell.getStringCellValue()));
        } else {
            produto.setCofins("07");
        }
        produto.setCofinsAliq(cofinsAliqCell != null ? this.returnDoubleValue(cofinsAliqCell) : 0.0);
        if (ipiCell != null) {
            ipiCell.setCellType(CellType.STRING);
            produto.setIpi(this.getPisCofinsIpiFormatado(ipiCell.getStringCellValue()));
        } else {
            produto.setIpi("");
        }
        produto.setIpiAliq(ipiAliqCell != null ? this.returnDoubleValue(ipiAliqCell) : 0.0);
        if (origemCell != null) {
            origemCell.setCellType(CellType.STRING);
            produto.setOrigem(origemCell.getStringCellValue());
        } else {
            produto.setOrigem("0");
        }
        if (obsFiscalCell != null) {
            obsFiscalCell.setCellType(CellType.STRING);
            produto.setIcmsObsFiscal(obsFiscalCell.getStringCellValue());
        } else {
            produto.setIcmsObsFiscal("");
        }
        String genero = "";
        if (generoCell != null) {
            generoCell.setCellType(CellType.STRING);
            genero = generoCell.getStringCellValue().trim();
        }
        if (genero.isEmpty() && produto.getNcm() != null && produto.getNcm().length() >= 2) {
            genero = produto.getNcm().substring(0, 2);
        }
        produto.setGenero(genero);
        String beneficioFiscal = "";
        if (beneficioFiscalCell != null) {
            beneficioFiscalCell.setCellType(CellType.STRING);
            beneficioFiscal = beneficioFiscalCell.getStringCellValue().trim();
        }
        produto.setIcmsCodigoBeneficioFiscal(beneficioFiscal);
        return produto;
    }

    private Integer returnIntegerValue(Cell integerValueCell) {
        int integerValue = 0;
        if (integerValueCell.getCellType() == CellType.STRING) {
            integerValue = Integer.parseInt(integerValueCell.getStringCellValue().trim());
        } else if (integerValueCell.getCellType() == CellType.NUMERIC) {
            integerValue = (int)integerValueCell.getNumericCellValue();
        }
        return integerValue;
    }

    private Double returnDoubleValue(Cell doubleValueCell) {
        if (doubleValueCell == null) {
            return 0.0;
        }
        String cellValue = "";
        if (doubleValueCell.getCellType() == CellType.STRING) {
            cellValue = doubleValueCell.getStringCellValue().trim();
            if (cellValue.contains(",") && cellValue.contains(".")) {
                cellValue = cellValue.replace(".", "").replace(",", ".");
            } else if (cellValue.contains(",")) {
                cellValue = cellValue.replace(",", ".");
            }
            if (cellValue.isEmpty()) {
                return 0.0;
            }
            return Double.parseDouble(cellValue);
        }
        if (doubleValueCell.getCellType() == CellType.NUMERIC) {
            return doubleValueCell.getNumericCellValue();
        }
        return 0.0;
    }

    private String getCstFormatado(String cst) {
        if (cst == null) {
            return "";
        }
        if ((cst = cst.trim()).length() == 1) {
            return "00" + cst;
        }
        if (cst.length() == 2) {
            return "0" + cst;
        }
        return cst;
    }

    private String getNcmFormatado(String ncm) {
        if (ncm == null) {
            return "00000000";
        }
        if ((ncm = ncm.trim().replace(".", "").replace(" ", "")).isEmpty() || ncm.equals("0") || ncm.equals("00") || ncm.equals("0000000") || ncm.equals("00000000") || ncm.equals("0.0")) {
            return "00000000";
        }
        if (ncm.endsWith(".0")) {
            ncm = ncm.substring(0, ncm.length() - 2);
        }
        if (ncm.length() == 7) {
            return "0" + ncm;
        }
        if (ncm.length() != 8) {
            return "00000000";
        }
        return ncm;
    }

    private String getCestFormatado(String cest) {
        if (cest == null) {
            return "0000000";
        }
        if ((cest = cest.trim().replace(".", "").replace(" ", "")).isEmpty() || cest.equals("0") || cest.equals("00") || cest.equals("000000") || cest.equals("0000000") || cest.equals("0.0")) {
            return "0000000";
        }
        if (cest.endsWith(".0")) {
            cest = cest.substring(0, cest.length() - 2);
        }
        if (cest.length() == 6) {
            return "0" + cest;
        }
        if (cest.length() != 7) {
            return "0000000";
        }
        return cest;
    }

    private String getPisCofinsIpiFormatado(String v) {
        if (v == null) {
            return "";
        }
        if ((v = v.trim()).length() == 1) {
            return "0" + v;
        }
        return v;
    }
}

