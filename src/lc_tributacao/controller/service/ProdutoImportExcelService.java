package lc_tributacao.controller.service;

import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import lc_tributacao.model.entities.Produto;
import lc_tributacao.view.TelaInicial;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;

public class ProdutoImportExcelService {
    private final String path;
    private Map<String, Integer> colunas;

    public ProdutoImportExcelService(String path) throws IOException {
        this.path = path;
    }

    public List<Produto> getProdutosDoArquivoExcel() throws IOException, FileNotFoundException, NumberFormatException, IllegalStateException {
        return this.listaProdutos();
    }

    private List<Produto> listaProdutos() throws IOException, FileNotFoundException, NumberFormatException, IllegalStateException {
        ArrayList<Produto> produtos = new ArrayList<Produto>();
        try (Workbook workbook = this.lerArquivo(this.path)) {
            Sheet sheet = workbook.getSheetAt(0);
            Row header = sheet.getRow(0);
            if (header == null) {
                throw new IllegalStateException("Planilha sem cabeçalho na primeira linha.");
            }
            this.colunas = this.mapearColunas(header);
            int totalLinhas = sheet.getLastRowNum(); // ultimo indice de linha (~total de produtos)
            TelaInicial.progressBarValor.setMaximum(100);
            TelaInicial.progressBarValor.setValue(0);
            TelaInicial.progressBarDescricao.setString("Lendo planilha...");
            int ultimoPct = -1;
            int ignoradas = 0;
            for (Row row : sheet) {
                if (row.getRowNum() == 0) continue;
                Produto produto = this.parseLinha(row);
                // Ignora linhas sem ID de produto valido (linhas em branco / rodape).
                // Sem isso, varios id_produto=0 colidem na chave primaria da tributacaotemp.
                if (produto.getIdProduto() == null || produto.getIdProduto() == 0) {
                    ignoradas++;
                    continue;
                }
                produtos.add(produto);
                if (totalLinhas > 0) {
                    int pct = (int) ((long) row.getRowNum() * 100L / totalLinhas);
                    if (pct != ultimoPct) {
                        ultimoPct = pct;
                        TelaInicial.progressBarValor.setValue(pct);
                        TelaInicial.progressBarDescricao.setString("Lendo planilha: " + pct + "%");
                    }
                }
            }
            if (ignoradas > 0) {
                TelaInicial.getLog("Linhas ignoradas (sem ID de produto válido): " + ignoradas);
            }
        }
        TelaInicial.getLog("\n**** LOG ****\nProdutos na planilha: " + produtos.size());
        return produtos;
    }

    private Map<String, Integer> mapearColunas(Row header) {
        Map<String, Integer> map = new HashMap<String, Integer>();
        for (Cell c : header) {
            if (c == null) continue;
            c.setCellType(CellType.STRING);
            String nome = c.getStringCellValue() == null ? "" : c.getStringCellValue().trim().toUpperCase();
            if (!nome.isEmpty()) {
                map.put(nome, c.getColumnIndex());
            }
        }
        return map;
    }

    private Cell getCell(Row row, String nomeColuna) {
        Integer idx = this.colunas.get(nomeColuna.toUpperCase());
        if (idx == null) return null;
        return row.getCell(idx);
    }

    // WorkbookFactory detecta o formato automaticamente: le tanto .xls (HSSF)
    // quanto .xlsx (XSSF), entao planilhas antigas continuam funcionando.
    private Workbook lerArquivo(String filePath) throws IOException {
        FileInputStream inputStream = new FileInputStream(filePath);
        return WorkbookFactory.create(inputStream);
    }

    // Colunas lidas pelo NOME do cabecalho (case-insensitive, com trim).
    // Ordem da planilha não importa; basta o nome do cabeçalho bater.
    // Coluna SANEADO é ignorada (apenas informativa).
    private Produto parseLinha(Row row) {
        Produto produto = new Produto();

        Cell idProdutoCell     = this.getCell(row, "ID_PRODUTO");
        Cell barrasCell        = this.getCell(row, "BARRAS");
        Cell nomeCell          = this.getCell(row, "NOME");
        Cell cfopCell          = this.getCell(row, "CFOP");
        Cell cstCell           = this.getCell(row, "CST");
        Cell icmsAliqCell      = this.getCell(row, "ICMS_ALIQ");
        Cell icmsAliqRedBcCell = this.getCell(row, "ICMS_RED_BC");
        Cell icmsFcpCell       = this.getCell(row, "ICMS_FCP");
        Cell icmsStCell        = this.getCell(row, "ICMS_ST");
        Cell ncmCell           = this.getCell(row, "NCM");
        Cell cclasstribCell    = this.getCell(row, "CCLASTRIB");
        Cell cestCell          = this.getCell(row, "CEST");
        Cell pisCell           = this.getCell(row, "PIS");
        Cell pisAliqCell       = this.getCell(row, "ALIQ_PIS");
        Cell cofinsCell        = this.getCell(row, "COFINS");
        Cell cofinsAliqCell    = this.getCell(row, "ALIQ_COFINS");
        Cell ipiCell           = this.getCell(row, "IPI");
        Cell ipiAliqCell       = this.getCell(row, "ALIQ_IPI");
        Cell origemCell        = this.getCell(row, "ORIGEM");
        Cell obsFiscalCell     = this.getCell(row, "ICMS_OBS_FISCAL");
        Cell generoCell              = this.getCell(row, "GENERO");
        Cell icmsCodBenefCell        = this.getCell(row, "ICMS_CODIGO_BENEFICIO_FISCAL");
        Cell cbsAliquotaCell         = this.getCell(row, "CBS_ALIQUOTA");
        Cell cbsReducaoBcCell        = this.getCell(row, "CBS_REDUCAO_BC");
        Cell ibsAliquotaufCell       = this.getCell(row, "IBS_ALIQUOTAUF");
        Cell ibsAliquotamunCell      = this.getCell(row, "IBS_ALIQUOTAMUN");
        Cell ibsReducaoAliquotaCell  = this.getCell(row, "IBS_REDUCAO_ALIQUOTA");
        Cell ibsDiferimentoCell      = this.getCell(row, "IBS_ALIQUOTADIFERIMENTO");
        // SANEADO ignorada — apenas informativa

        if (idProdutoCell != null) {
            idProdutoCell.setCellType(CellType.STRING);
            produto.setIdProduto(this.returnIntegerValue(idProdutoCell));
        } else {
            produto.setIdProduto(0);
        }
        if (barrasCell != null) {
            barrasCell.setCellType(CellType.STRING);
            produto.setBarras(this.sanitizarTexto(barrasCell.getStringCellValue()));
        } else {
            produto.setBarras("");
        }
        if (nomeCell != null) {
            nomeCell.setCellType(CellType.STRING);
            produto.setNome(this.sanitizarTexto(nomeCell.getStringCellValue()));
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

        // CCLASTRIB: tratamento especial para preservar zeros a esquerda
        produto.setCclasstrib(this.getCclasstribFormatado(cclasstribCell));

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
            produto.setIcmsObsFiscal(this.sanitizarTexto(obsFiscalCell.getStringCellValue()));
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

        if (icmsCodBenefCell != null) {
            icmsCodBenefCell.setCellType(CellType.STRING);
            produto.setIcmsCodigoBeneficioFiscal(icmsCodBenefCell.getStringCellValue().trim());
        } else {
            produto.setIcmsCodigoBeneficioFiscal("");
        }

        produto.setCbsAliquota(cbsAliquotaCell != null ? this.returnDoubleValue(cbsAliquotaCell) : 0.0);
        produto.setCbsReducaoBc(cbsReducaoBcCell != null ? this.returnDoubleValue(cbsReducaoBcCell) : 0.0);
        produto.setIbsAliquotauf(ibsAliquotaufCell != null ? this.returnDoubleValue(ibsAliquotaufCell) : 0.0);
        produto.setIbsAliquotamun(ibsAliquotamunCell != null ? this.returnDoubleValue(ibsAliquotamunCell) : 0.0);
        produto.setIbsReducaoAliquota(ibsReducaoAliquotaCell != null ? this.returnDoubleValue(ibsReducaoAliquotaCell) : 0.0);
        produto.setIbsAliquotadiferimento(ibsDiferimentoCell != null ? this.returnDoubleValue(ibsDiferimentoCell) : 0.0);

        return produto;
    }

    /**
     * Remove caracteres que quebram a insercao no MySQL independente do charset da coluna:
     * o caractere de substituicao Unicode (U+FFFD), surrogates (emoji / 4 bytes) e caracteres
     * de controle. Mantem ASCII e Latin-1 (acentos do portugues), garantindo que o texto seja
     * sempre gravavel em latin1/utf8/utf8mb4. Campos de texto livre (nome, barras, obs fiscal)
     * sao apenas informativos — a chave da tributacaotemp e o id_produto.
     */
    private String sanitizarTexto(String s) {
        if (s == null) {
            return "";
        }
        StringBuilder sb = new StringBuilder(s.length());
        for (int i = 0; i < s.length(); i++) {
            char c = s.charAt(i);
            if (c == '\t') {
                sb.append(' ');
            } else if (c >= 0x20 && c <= 0xFF && c != 0x7F) {
                sb.append(c);
            }
            // descarta: U+FFFD, surrogates, caracteres de controle e qualquer char > U+00FF
        }
        return sb.toString().trim();
    }

    private Integer returnIntegerValue(Cell integerValueCell) {
        if (integerValueCell == null) {
            return 0;
        }
        try {
            if (integerValueCell.getCellType() == CellType.STRING) {
                String s = integerValueCell.getStringCellValue().trim();
                return s.isEmpty() ? 0 : Integer.parseInt(s);
            }
            if (integerValueCell.getCellType() == CellType.NUMERIC) {
                return (int) integerValueCell.getNumericCellValue();
            }
        } catch (NumberFormatException e) {
            return 0; // celula nao-numerica (ex: rodape) -> tratada como linha invalida
        }
        return 0;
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

    /**
     * Le CCLASTRIB preservando zeros a esquerda.
     * O Excel exportado usa formato TEXTO (@), mantendo "000001" como "000001".
     * Caso a celula seja NUMERIC (Excel converteu o valor), reconstroi com padding de 6 digitos.
     */
    private String getCclasstribFormatado(Cell cell) {
        if (cell == null) return "";
        CellType originalType = cell.getCellType();
        if (originalType == CellType.NUMERIC) {
            long val = (long) cell.getNumericCellValue();
            String numStr = String.valueOf(val);
            while (numStr.length() < 6) {
                numStr = "0" + numStr;
            }
            return numStr;
        }
        cell.setCellType(CellType.STRING);
        return cell.getStringCellValue().trim();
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
        if ((ncm = ncm.trim().replace(".", "").replace(" ", "")).isEmpty()
                || ncm.equals("0") || ncm.equals("00") || ncm.equals("0000000")
                || ncm.equals("00000000") || ncm.equals("0.0")) {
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
        if ((cest = cest.trim().replace(".", "").replace(" ", "")).isEmpty()
                || cest.equals("0") || cest.equals("00") || cest.equals("000000")
                || cest.equals("0000000") || cest.equals("0.0")) {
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
