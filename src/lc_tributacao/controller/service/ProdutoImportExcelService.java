package lc_tributacao.controller.service;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import lc_tributacao.model.entities.Empresa;
import lc_tributacao.model.entities.Produto;
import lc_tributacao.view.TelaInicial;
import org.apache.poi.openxml4j.exceptions.OpenXML4JException;
import org.apache.poi.openxml4j.opc.OPCPackage;
import org.apache.poi.openxml4j.opc.PackageAccess;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.util.XMLHelper;
import org.apache.poi.xssf.eventusermodel.ReadOnlySharedStringsTable;
import org.apache.poi.xssf.eventusermodel.XSSFReader;
import org.apache.poi.xssf.eventusermodel.XSSFSheetXMLHandler;
import org.apache.poi.xssf.model.StylesTable;
import org.apache.poi.xssf.usermodel.XSSFComment;
import org.xml.sax.InputSource;
import org.xml.sax.SAXException;
import org.xml.sax.XMLReader;

public class ProdutoImportExcelService {
    private final String path;
    private Map<String, Integer> colunas;
    private final DataFormatter dataFormatter = new DataFormatter();
    private boolean avisouAliquotaInvalida = false;
    private Empresa empresaDaPlanilha = null;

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
        // So por NOME (fora do LAYOUT): por posicao, uma coluna extra da contabilidade viraria CNPJ.
        ALIAS_NORM.put(normalizar("CNPJ"), "CNPJ");
        ALIAS_NORM.put(normalizar("Razão Social"), "RAZAO");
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

    /** CNPJ/razao gravados na extracao; null em planilha antiga, sem essas colunas. Ler apos getProdutosDoArquivoExcel. */
    public Empresa getEmpresaDaPlanilha() {
        return this.empresaDaPlanilha;
    }

    /**
     * Le a planilha em STREAMING (evento SAX) para suportar bases grandes (100k+ produtos)
     * com memoria baixa e constante -- a planilha NAO e carregada inteira na RAM. O .xls antigo
     * (<=65.536 linhas) cai na leitura classica (WorkbookFactory), que e suficiente p/ o tamanho dele.
     */
    private List<Produto> listaProdutos() throws IOException, FileNotFoundException, NumberFormatException, IllegalStateException {
        ArrayList<Produto> produtos = new ArrayList<Produto>();
        if (this.path != null && this.path.toLowerCase().endsWith(".xls")) {
            this.lerLegadoXls(produtos);
        } else {
            this.lerXlsxStreaming(produtos);
        }
        TelaInicial.getLog("\n**** LOG ****\nProdutos na planilha: " + produtos.size());
        if (produtos.isEmpty()) {
            throw new IllegalStateException("Nenhum produto valido encontrado na planilha (aba 'TRIBUTACAO' com a coluna ID_PRODUTO). Confira se e o arquivo certo -- importacao cancelada para nao apagar os grupos existentes.");
        }
        return produtos;
    }

    // ---------------------- Leitura .xlsx em STREAMING (SAX, memoria constante) ----------------------

    private void lerXlsxStreaming(List<Produto> produtos) throws IOException {
        try (OPCPackage pkg = OPCPackage.open(new File(this.path), PackageAccess.READ)) {
            ReadOnlySharedStringsTable sst = new ReadOnlySharedStringsTable(pkg);
            XSSFReader reader = new XSSFReader(pkg);
            StylesTable styles = reader.getStylesTable();
            InputStream aba = this.abrirAbaTributacao(reader);
            if (aba == null) {
                throw new IllegalStateException("Planilha sem abas.");
            }
            try {
                TelaInicial.progressBarValor.setIndeterminate(true);
                TelaInicial.progressBarDescricao.setString("Lendo planilha...");
                // Locale.US: numeros vem com ponto decimal; returnDoubleValue ainda aceita virgula.
                DataFormatter df = new DataFormatter(Locale.US);
                XSSFSheetXMLHandler.SheetContentsHandler handler = new LinhaHandler(produtos);
                XMLReader xr = XMLHelper.newXMLReader();
                xr.setContentHandler(new XSSFSheetXMLHandler(styles, sst, handler, df, false));
                xr.parse(new InputSource(aba));
            } finally {
                aba.close();
                TelaInicial.progressBarValor.setIndeterminate(false);
            }
        } catch (OpenXML4JException | SAXException | javax.xml.parsers.ParserConfigurationException e) {
            throw new IOException("Falha ao ler a planilha (.xlsx): " + e.getMessage(), e);
        }
    }

    /**
     * Escolhe a aba de dados no .xlsx: "TRIBUTACAO" por nome (como gerado na exportacao e nos
     * arquivos de revisao, que trazem RESUMO na frente); se nao houver, cai na 1a aba (a trava
     * de "nenhum produto valido" protege contra ler a aba errada e apagar os grupos).
     */
    private InputStream abrirAbaTributacao(XSSFReader reader) throws IOException, OpenXML4JException {
        XSSFReader.SheetIterator it = (XSSFReader.SheetIterator) reader.getSheetsData();
        while (it.hasNext()) {
            InputStream s = it.next();
            String nome = it.getSheetName();
            if (nome != null && "TRIBUTACAO".equalsIgnoreCase(nome.trim())) {
                return s;
            }
            s.close();
        }
        XSSFReader.SheetIterator it2 = (XSSFReader.SheetIterator) reader.getSheetsData();
        if (it2.hasNext()) {
            TelaInicial.getLog("Aviso: aba 'TRIBUTACAO' nao encontrada; lendo a 1a aba.");
            return it2.next();
        }
        return null;
    }

    /** Handler SAX: a 1a linha com conteudo e o cabecalho (monta o mapa de colunas); as demais viram produtos. */
    private class LinhaHandler implements XSSFSheetXMLHandler.SheetContentsHandler {
        private final List<Produto> destino;
        private Map<Integer, String> linha;
        private boolean cabecalhoLido = false;
        private int lidas = 0;
        private int ignoradas = 0;

        LinhaHandler(List<Produto> destino) {
            this.destino = destino;
        }

        @Override
        public void startRow(int rowNum) {
            this.linha = new HashMap<Integer, String>();
        }

        @Override
        public void cell(String cellReference, String formattedValue, XSSFComment comment) {
            if (formattedValue == null) {
                return;
            }
            int col = (cellReference == null) ? -1 : colunaDoRef(cellReference);
            if (col >= 0) {
                this.linha.put(col, formattedValue);
            }
        }

        @Override
        public void endRow(int rowNum) {
            if (this.linha == null || this.linha.isEmpty()) {
                return; // linha vazia: ignora (vale tambem p/ uma eventual linha em branco antes do cabecalho)
            }
            if (!this.cabecalhoLido) {
                ProdutoImportExcelService.this.colunas = mapearColunas(this.linha);
                this.cabecalhoLido = true;
                return;
            }
            Produto produto = parseLinha(this.linha);
            // Ignora linhas sem ID de produto valido (linhas em branco / rodape): id=0 colidiria na PK da temp.
            if (produto.getIdProduto() == null || produto.getIdProduto() == 0) {
                this.ignoradas++;
                return;
            }
            this.destino.add(produto);
            this.lidas++;
            if (this.lidas % 5000 == 0) {
                TelaInicial.progressBarDescricao.setString("Lendo planilha: " + this.lidas + " produtos");
            }
        }

        @Override
        public void headerFooter(String text, boolean isHeader, String tagName) {
            // nao usamos cabecalho/rodape de impressao
        }
    }

    /** Converte a referencia de celula (ex.: "A1", "AB27") no indice 0-based da coluna. */
    private static int colunaDoRef(String ref) {
        int col = 0;
        for (int i = 0; i < ref.length(); i++) {
            char c = ref.charAt(i);
            if (c >= '0' && c <= '9') {
                break;
            }
            if (c >= 'A' && c <= 'Z') {
                col = col * 26 + (c - 'A' + 1);
            } else if (c >= 'a' && c <= 'z') {
                col = col * 26 + (c - 'a' + 1);
            }
        }
        return col - 1;
    }

    // ---------------------- Leitura .xls legada (classica; arquivos pequenos <=65k linhas) ----------------------

    private void lerLegadoXls(List<Produto> produtos) throws IOException {
        try (FileInputStream in = new FileInputStream(this.path);
             Workbook workbook = WorkbookFactory.create(in)) {
            Sheet sheet = this.selecionarAbaLegada(workbook);
            Row header = sheet.getRow(0);
            if (header == null) {
                throw new IllegalStateException("Planilha sem cabecalho na primeira linha.");
            }
            this.colunas = this.mapearColunas(this.mapaDaLinha(header));
            for (Row row : sheet) {
                if (row.getRowNum() == 0) {
                    continue;
                }
                Produto produto = this.parseLinha(this.mapaDaLinha(row));
                if (produto.getIdProduto() == null || produto.getIdProduto() == 0) {
                    continue;
                }
                produtos.add(produto);
            }
        }
    }

    private Sheet selecionarAbaLegada(Workbook workbook) {
        Sheet porNome = workbook.getSheet("TRIBUTACAO");
        if (porNome != null) {
            return porNome;
        }
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            Sheet cand = workbook.getSheetAt(i);
            Row h = cand.getRow(0);
            if (h == null) continue;
            for (Cell c : h) {
                if ("IDPRODUTO".equals(normalizar(this.lerTexto(c)))) {
                    return cand;
                }
            }
        }
        return workbook.getSheetAt(0);
    }

    private Map<Integer, String> mapaDaLinha(Row row) {
        Map<Integer, String> m = new HashMap<Integer, String>();
        for (Cell c : row) {
            if (c == null) continue;
            String v = this.lerTexto(c);
            if (v != null && !v.isEmpty()) {
                m.put(c.getColumnIndex(), v);
            }
        }
        return m;
    }

    /**
     * Le qualquer celula como texto SEM alterar a celula (usado so na leitura .xls legada).
     * Em POI 5.2.5, cell.setCellType(STRING) numa celula que JA e STRING zera o valor; por isso
     * a leitura passa pelo DataFormatter.
     */
    private String lerTexto(Cell cell) {
        if (cell == null) {
            return "";
        }
        return this.dataFormatter.formatCellValue(cell);
    }

    // ---------------------- Mapeamento de colunas e parse (comum aos dois caminhos) ----------------------

    private Map<String, Integer> mapearColunas(Map<Integer, String> header) {
        Map<String, Integer> map = new HashMap<String, Integer>();
        // 1) Casa por NOME: amigavel novo OU tecnico antigo (ignora acento/caixa/pontuacao).
        for (Map.Entry<Integer, String> e : header.entrySet()) {
            String bruto = e.getValue() == null ? "" : e.getValue().trim();
            if (bruto.isEmpty()) continue;
            String canonico = ALIAS_NORM.get(normalizar(bruto));
            if (canonico != null && !map.containsKey(canonico)) {
                map.put(canonico, e.getKey());
            }
        }
        // 2) Fallback por POSICAO: resgata coluna cujo cabecalho veio torto/sem nome (ex.: versao
        //    antiga gravou "0" no lugar de IBS_ALIQUOTAMUN). So entra se a posicao ainda nao foi
        //    reivindicada por nome -> nunca sobrescreve um acerto.
        java.util.Set<Integer> usados = new java.util.HashSet<Integer>(map.values());
        java.util.List<String> porPosicao = new java.util.ArrayList<String>();
        java.util.List<String> ausentes = new java.util.ArrayList<String>();
        for (int i = 0; i < LAYOUT.length; i++) {
            String canonico = LAYOUT[i];
            if (map.containsKey(canonico)) continue;
            if (!usados.contains(i) && header.containsKey(i)) {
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

    /** Valor (texto) da coluna canonica na linha, ou "" se a coluna nao existe/esta vazia. */
    private String texto(Map<Integer, String> linha, String canonico) {
        Integer idx = (this.colunas == null) ? null : this.colunas.get(canonico);
        if (idx == null) {
            return "";
        }
        String v = linha.get(idx);
        return v == null ? "" : v;
    }

    private Produto parseLinha(Map<Integer, String> linha) {
        Produto produto = new Produto();

        if (this.empresaDaPlanilha == null && !this.texto(linha, "CNPJ").trim().isEmpty()) {
            this.empresaDaPlanilha = new Empresa();
            this.empresaDaPlanilha.setCnpj(this.texto(linha, "CNPJ"));
            this.empresaDaPlanilha.setRazaoSocial(this.texto(linha, "RAZAO"));
        }

        produto.setIdProduto(this.returnIntegerValue(this.texto(linha, "ID_PRODUTO")));
        produto.setBarras(this.sanitizarTexto(this.texto(linha, "BARRAS"), 30));
        produto.setNome(this.sanitizarTexto(this.texto(linha, "NOME"), 255));
        produto.setCfop(this.texto(linha, "CFOP"));
        produto.setCst(this.getCstFormatado(this.texto(linha, "CST")));
        produto.setIcmsAliq(this.numeroOuNulo(this.texto(linha, "ICMS_ALIQ")));
        produto.setIcmsAliqRedBc(this.numeroOuNulo(this.texto(linha, "ICMS_RED_BC")));
        produto.setIcmsFcpAliq(this.numeroOuNulo(this.texto(linha, "ICMS_FCP")));
        produto.setIcmsStAliq(this.returnDoubleValue(this.texto(linha, "ICMS_ST")));
        produto.setNcm(this.getNcmFormatado(this.texto(linha, "NCM")));

        // CCLASTRIB: tratamento especial para preservar zeros a esquerda
        produto.setCclasstrib(this.getCclasstribFormatado(this.texto(linha, "CCLASTRIB")));

        // CST_CCLASSTRIB: CST da classificacao tributaria (getCstFormatado garante 3 digitos)
        String cstCclas = this.texto(linha, "CST_CCLASSTRIB").trim();
        produto.setCclasstribCst(cstCclas.isEmpty() ? "" : this.getCstFormatado(cstCclas));

        produto.setCest(this.getCestFormatado(this.texto(linha, "CEST")));

        String pis = this.texto(linha, "PIS").trim();
        produto.setPis(pis.isEmpty() ? "07" : this.getPisCofinsIpiFormatado(pis));
        produto.setPisAliq(this.returnDoubleValue(this.texto(linha, "ALIQ_PIS")));

        String cofins = this.texto(linha, "COFINS").trim();
        produto.setCofins(cofins.isEmpty() ? "07" : this.getPisCofinsIpiFormatado(cofins));
        produto.setCofinsAliq(this.returnDoubleValue(this.texto(linha, "ALIQ_COFINS")));

        String ipi = this.texto(linha, "IPI").trim();
        produto.setIpi(ipi.isEmpty() ? "" : this.getPisCofinsIpiFormatado(ipi));
        produto.setIpiAliq(this.returnDoubleValue(this.texto(linha, "ALIQ_IPI")));

        String origem = this.texto(linha, "ORIGEM").trim();
        produto.setOrigem(origem.isEmpty() ? "0" : origem);

        produto.setIcmsObsFiscal(this.sanitizarTexto(this.texto(linha, "ICMS_OBS_FISCAL")));

        String genero = this.texto(linha, "GENERO").trim();
        if (genero.isEmpty() && produto.getNcm() != null && produto.getNcm().length() >= 2) {
            genero = produto.getNcm().substring(0, 2);
        }
        produto.setGenero(genero);

        produto.setIcmsCodigoBeneficioFiscal(this.texto(linha, "ICMS_CODIGO_BENEFICIO_FISCAL").trim());

        produto.setCbsAliquota(this.returnDoubleValue(this.texto(linha, "CBS_ALIQUOTA")));
        produto.setCbsReducaoBc(this.returnDoubleValue(this.texto(linha, "CBS_REDUCAO_BC")));
        produto.setIbsAliquotauf(this.returnDoubleValue(this.texto(linha, "IBS_ALIQUOTAUF")));
        produto.setIbsAliquotamun(this.returnDoubleValue(this.texto(linha, "IBS_ALIQUOTAMUN")));
        produto.setIbsReducaoAliquota(this.returnDoubleValue(this.texto(linha, "IBS_REDUCAO_ALIQUOTA")));
        produto.setIbsAliquotadiferimento(this.returnDoubleValue(this.texto(linha, "IBS_ALIQUOTADIFERIMENTO")));

        return produto;
    }

    /**
     * Remove caracteres que quebram a insercao no MySQL independente do charset da coluna:
     * o caractere de substituicao Unicode (U+FFFD), surrogates (emoji / 4 bytes) e caracteres
     * de controle. Mantem ASCII e Latin-1 (acentos do portugues).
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
        }
        String r = sb.toString().trim();
        if (r.length() > maxLen) {
            r = r.substring(0, maxLen);
        }
        return r;
    }

    private Integer returnIntegerValue(String s) {
        if (s == null) {
            return 0;
        }
        s = s.trim();
        if (s.isEmpty()) {
            return 0;
        }
        try {
            // Double.parseDouble aceita "100000" e "100000.0" (o .xlsx as vezes traz o ID com decimal).
            return (int) Math.round(Double.parseDouble(s));
        } catch (NumberFormatException e) {
            return 0; // celula nao-numerica (ex: rodape) -> tratada como linha invalida
        }
    }

    private Double returnDoubleValue(String cellValue) {
        Double numero = this.numeroOuNulo(cellValue);
        return numero == null ? 0.0 : numero;
    }

    /** Vazio ou nao-numerico devolve null: no ICMS, em branco mantem o que esta no LC e 0 zera. */
    private Double numeroOuNulo(String cellValue) {
        if (cellValue == null) {
            return null;
        }
        cellValue = cellValue.trim();
        if (cellValue.isEmpty()) {
            return null;
        }
        if (cellValue.contains(",") && cellValue.contains(".")) {
            cellValue = cellValue.replace(".", "").replace(",", ".");
        } else if (cellValue.contains(",")) {
            cellValue = cellValue.replace(",", ".");
        }
        try {
            return Double.parseDouble(cellValue);
        } catch (NumberFormatException e) {
            // Coluna de aliquota com conteudo nao-numerico (ex.: observacao/base legal que caiu numa
            // coluna numerica por desalinhamento). Ignora a celula para nao interromper a importacao inteira.
            if (!this.avisouAliquotaInvalida) {
                this.avisouAliquotaInvalida = true;
                String amostra = cellValue.length() > 40 ? cellValue.substring(0, 40) + "..." : cellValue;
                TelaInicial.getLog("Atencao: valor nao-numerico em coluna de aliquota foi ignorado (ex.: \"" + amostra + "\"). Confira o alinhamento das colunas da planilha.");
            }
            return null;
        }
    }

    /**
     * Le CCLASTRIB preservando zeros a esquerda. O Excel exportado usa formato TEXTO (@),
     * mantendo "000001". Se o valor vier como numero puro (Excel converteu e perdeu os zeros),
     * reconstroi com padding de 6 digitos.
     */
    private String getCclasstribFormatado(String v) {
        if (v == null) {
            return "";
        }
        v = v.trim();
        if (v.isEmpty()) {
            return "";
        }
        if (v.matches("\\d+") && v.length() < 6) {
            StringBuilder sb = new StringBuilder(v);
            while (sb.length() < 6) {
                sb.insert(0, '0');
            }
            return sb.toString();
        }
        return v;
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
