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
    private final org.apache.poi.ss.usermodel.DataFormatter dataFormatter = new org.apache.poi.ss.usermodel.DataFormatter();
    private boolean avisouAliquotaInvalida = false;

    /**
     * Colunas da planilha: {nome tecnico (canonico), nome amigavel da contabilidade}.
     * A ORDEM define o layout (posicao 0..30) usado como fallback quando o cabecalho vem
     * fora do padrao. O import casa por NOME (qualquer um dos dois, ignorando acento/caixa/
     * pontuacao) e, se nao achar, por POSICAO -- assim nunca descarta um campo em silencio.
     * Os nomes amigaveis aqui DEVEM ser iguais aos gravados em ProdutoExportExcelService.
     */
    private static final String[][] COLUNAS = {
        {"ID_PRODUTO", "Cód. Produto"},
        {"BARRAS", "Cód. Barras"},
        {"NOME", "Descrição"},
        {"CFOP", "CFOP"},
        {"CST", "CST/CSOSN ICMS"},
        {"ICMS_ALIQ", "ICMS Alíq.(%)"},
        {"ICMS_RED_BC", "ICMS Red.BC(%)"},
        {"ICMS_FCP", "FCP(%)"},
        {"ICMS_ST", "ICMS ST(%)"},
        {"NCM", "NCM"},
        {"CCLASTRIB", "cClassTrib"},
        {"CST_CCLASSTRIB", "CST IBS/CBS"},
        {"CEST", "CEST"},
        {"PIS", "CST PIS"},
        {"ALIQ_PIS", "PIS Alíq.(%)"},
        {"COFINS", "CST COFINS"},
        {"ALIQ_COFINS", "COFINS Alíq.(%)"},
        {"IPI", "CST IPI"},
        {"ALIQ_IPI", "IPI Alíq.(%)"},
        {"ORIGEM", "Origem"},
        {"ICMS_OBS_FISCAL", "Obs. Fiscal ICMS"},
        {"GENERO", "Gênero"},
        {"ICMS_CODIGO_BENEFICIO_FISCAL", "Cód. Benefício Fiscal"},
        {"CBS_ALIQUOTA", "CBS Alíq.(%)"},
        {"CBS_REDUCAO_BC", "CBS Red.BC(%)"},
        {"IBS_ALIQUOTAUF", "IBS Alíq. UF(%)"},
        {"IBS_ALIQUOTAMUN", "IBS Alíq. Município(%)"},
        {"IBS_REDUCAO_ALIQUOTA", "IBS Red. Alíq.(%)"},
        {"IBS_ALIQUOTADIFERIMENTO", "IBS Alíq. Diferimento(%)"},
        {"SANEADO", "Saneado"},
        {"ATIVO", "Ativo"},
    };
    private static final String[] LAYOUT = new String[COLUNAS.length];
    private static final Map<String, String> ALIAS_NORM = new HashMap<String, String>();
    static {
        for (int i = 0; i < COLUNAS.length; i++) {
            LAYOUT[i] = COLUNAS[i][0];
            for (String rotulo : COLUNAS[i]) {
                ALIAS_NORM.put(normalizar(rotulo), COLUNAS[i][0]);
            }
        }
    }

    /** Normaliza o nome da coluna: remove acento, caixa e pontuacao -> mantem so A-Z e 0-9. */
    private static String normalizar(String s) {
        if (s == null) return "";
        String n = java.text.Normalizer.normalize(s, java.text.Normalizer.Form.NFD);
        n = n.replaceAll("\\p{M}+", "");
        return n.toUpperCase().replaceAll("[^A-Z0-9]", "");
    }

    public ProdutoImportExcelService(String path) throws IOException {
        this.path = path;
    }

    public List<Produto> getProdutosDoArquivoExcel() throws IOException, FileNotFoundException, NumberFormatException, IllegalStateException {
        return this.listaProdutos();
    }

    private List<Produto> listaProdutos() throws IOException, FileNotFoundException, NumberFormatException, IllegalStateException {
        ArrayList<Produto> produtos = new ArrayList<Produto>();
        try (Workbook workbook = this.lerArquivo(this.path)) {
            Sheet sheet = this.selecionarAbaTributacao(workbook);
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
        if (produtos.isEmpty()) {
            throw new IllegalStateException("Nenhum produto valido encontrado na planilha (aba 'TRIBUTACAO' com a coluna ID_PRODUTO). Confira se e o arquivo certo -- importacao cancelada para nao apagar os grupos existentes.");
        }
        return produtos;
    }

    /**
     * Escolhe a aba com os dados dos produtos. O arquivo de "revisao de tributacao"
     * pode trazer uma aba de RESUMO antes da aba de dados, entao nao basta pegar a
     * primeira (getSheetAt(0)): procura a aba "TRIBUTACAO" (nome gerado na exportacao);
     * se nao houver, usa a primeira aba cujo cabecalho tenha a coluna ID_PRODUTO;
     * por ultimo, cai na primeira aba.
     */
    private Sheet selecionarAbaTributacao(Workbook workbook) {
        Sheet porNome = workbook.getSheet("TRIBUTACAO");
        if (porNome != null) {
            return porNome;
        }
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            Sheet cand = workbook.getSheetAt(i);
            Row h = cand.getRow(0);
            if (h == null) continue;
            for (Cell c : h) {
                if ("ID_PRODUTO".equals(this.lerTexto(c).trim().toUpperCase())) {
                    return cand;
                }
            }
        }
        return workbook.getSheetAt(0);
    }

    private Map<String, Integer> mapearColunas(Row header) {
        Map<String, Integer> map = new HashMap<String, Integer>();
        // 1) Casa por NOME: amigavel novo OU tecnico antigo (ignora acento/caixa/pontuacao).
        for (Cell c : header) {
            if (c == null) continue;
            String bruto = this.lerTexto(c).trim();
            if (bruto.isEmpty()) continue;
            String canonico = ALIAS_NORM.get(normalizar(bruto));
            if (canonico != null && !map.containsKey(canonico)) {
                map.put(canonico, c.getColumnIndex());
            }
        }
        // 2) Fallback por POSICAO: resgata coluna cujo cabecalho veio torto/sem nome (ex.: versao
        //    antiga gravou "0" no lugar de IBS_ALIQUOTAMUN). So entra se a posicao ainda nao foi
        //    reivindicada por nome -> nunca sobrescreve um acerto; cabecalho travado mantem a ordem.
        java.util.Set<Integer> usados = new java.util.HashSet<Integer>(map.values());
        java.util.List<String> porPosicao = new java.util.ArrayList<String>();
        java.util.List<String> ausentes = new java.util.ArrayList<String>();
        for (int i = 0; i < LAYOUT.length; i++) {
            String canonico = LAYOUT[i];
            if (map.containsKey(canonico)) continue;
            if (!usados.contains(i) && header.getCell(i) != null) {
                map.put(canonico, i);
                usados.add(i);
                porPosicao.add(canonico);
            } else {
                ausentes.add(canonico);
            }
        }
        if (!porPosicao.isEmpty()) {
            TelaInicial.getLog("Colunas reconhecidas por posição (cabeçalho fora do padrão): " + String.join(", ", porPosicao));
        }
        if (!ausentes.isEmpty()) {
            TelaInicial.getLog("Atenção: colunas não encontradas na planilha (serão lidas como vazias): " + String.join(", ", ausentes));
        }
        return map;
    }

    private Cell getCell(Row row, String nomeColuna) {
        Integer idx = this.colunas.get(nomeColuna.toUpperCase());
        if (idx == null) return null;
        return row.getCell(idx);
    }

    /**
     * Le qualquer celula como texto SEM alterar a celula.
     * IMPORTANTE: em POI 5.2.5, cell.setCellType(CellType.STRING) numa celula que JA e
     * STRING zera o valor. Por isso toda leitura de texto passa por aqui (DataFormatter).
     */
    private String lerTexto(Cell cell) {
        if (cell == null) {
            return "";
        }
        return this.dataFormatter.formatCellValue(cell);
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
        Cell cstCclasCell      = this.getCell(row, "CST_CCLASSTRIB");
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
            produto.setIdProduto(this.returnIntegerValue(idProdutoCell));
        } else {
            produto.setIdProduto(0);
        }
        produto.setBarras(this.sanitizarTexto(this.lerTexto(barrasCell), 30));
        produto.setNome(this.sanitizarTexto(this.lerTexto(nomeCell), 255));
        produto.setCfop(this.lerTexto(cfopCell));
        produto.setCst(this.getCstFormatado(this.lerTexto(cstCell)));
        produto.setIcmsAliq(icmsAliqCell != null ? this.returnDoubleValue(icmsAliqCell) : 0.0);
        produto.setIcmsAliqRedBc(icmsAliqRedBcCell != null ? this.returnDoubleValue(icmsAliqRedBcCell) : 0.0);
        produto.setIcmsFcpAliq(icmsFcpCell != null ? this.returnDoubleValue(icmsFcpCell) : 0.0);
        produto.setIcmsStAliq(icmsStCell != null ? this.returnDoubleValue(icmsStCell) : 0.0);
        produto.setNcm(this.getNcmFormatado(this.lerTexto(ncmCell)));

        // CCLASTRIB: tratamento especial para preservar zeros a esquerda
        produto.setCclasstrib(this.getCclasstribFormatado(cclasstribCell));

        // CST_CCLASSTRIB: CST da classificacao tributaria (getCstFormatado garante 3 digitos)
        String cstCclas = this.lerTexto(cstCclasCell).trim();
        produto.setCclasstribCst(cstCclas.isEmpty() ? "" : this.getCstFormatado(cstCclas));

        produto.setCest(this.getCestFormatado(this.lerTexto(cestCell)));

        String pis = this.lerTexto(pisCell).trim();
        produto.setPis(pis.isEmpty() ? "07" : this.getPisCofinsIpiFormatado(pis));
        produto.setPisAliq(pisAliqCell != null ? this.returnDoubleValue(pisAliqCell) : 0.0);

        String cofins = this.lerTexto(cofinsCell).trim();
        produto.setCofins(cofins.isEmpty() ? "07" : this.getPisCofinsIpiFormatado(cofins));
        produto.setCofinsAliq(cofinsAliqCell != null ? this.returnDoubleValue(cofinsAliqCell) : 0.0);

        String ipi = this.lerTexto(ipiCell).trim();
        produto.setIpi(ipi.isEmpty() ? "" : this.getPisCofinsIpiFormatado(ipi));
        produto.setIpiAliq(ipiAliqCell != null ? this.returnDoubleValue(ipiAliqCell) : 0.0);

        String origem = this.lerTexto(origemCell).trim();
        produto.setOrigem(origem.isEmpty() ? "0" : origem);

        produto.setIcmsObsFiscal(this.sanitizarTexto(this.lerTexto(obsFiscalCell)));

        String genero = this.lerTexto(generoCell).trim();
        if (genero.isEmpty() && produto.getNcm() != null && produto.getNcm().length() >= 2) {
            genero = produto.getNcm().substring(0, 2);
        }
        produto.setGenero(genero);

        produto.setIcmsCodigoBeneficioFiscal(this.lerTexto(icmsCodBenefCell).trim());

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
        return sanitizarTexto(s, Integer.MAX_VALUE);
    }

    private String sanitizarTexto(String s, int maxLen) {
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
        String r = sb.toString().trim();
        if (r.length() > maxLen) {
            r = r.substring(0, maxLen); // evita "Data too long" nas colunas VARCHAR da temp
        }
        return r;
    }

    private Integer returnIntegerValue(Cell integerValueCell) {
        if (integerValueCell == null) {
            return 0;
        }
        try {
            if (integerValueCell.getCellType() == CellType.NUMERIC) {
                return (int) Math.round(integerValueCell.getNumericCellValue());
            }
            if (integerValueCell.getCellType() == CellType.STRING) {
                String s = integerValueCell.getStringCellValue().trim();
                if (s.isEmpty()) {
                    return 0;
                }
                // Double.parseDouble aceita "100000" e "100000.0" (o .xlsx as vezes
                // devolve o ID com decimal); Integer.parseInt falharia em "100000.0".
                return (int) Math.round(Double.parseDouble(s));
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
            try {
                return Double.parseDouble(cellValue);
            } catch (NumberFormatException e) {
                // Coluna de aliquota com conteudo nao-numerico (ex.: observacao/base legal
                // que caiu numa coluna numerica por desalinhamento da planilha). Assume 0.0
                // para nao interromper a importacao inteira -- mesmo criterio do leitor de ID.
                if (!this.avisouAliquotaInvalida) {
                    this.avisouAliquotaInvalida = true;
                    String amostra = cellValue.length() > 40 ? cellValue.substring(0, 40) + "..." : cellValue;
                    TelaInicial.getLog("Atencao: valor nao-numerico em coluna de aliquota assumido como 0,000 (ex.: \"" + amostra + "\"). Confira o alinhamento das colunas da planilha.");
                }
                return 0.0;
            }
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
        if (cell.getCellType() == CellType.NUMERIC) {
            long val = (long) cell.getNumericCellValue();
            String numStr = String.valueOf(val);
            while (numStr.length() < 6) {
                numStr = "0" + numStr;
            }
            return numStr;
        }
        return this.lerTexto(cell).trim();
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
