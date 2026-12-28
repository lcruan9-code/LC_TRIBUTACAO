package lc_tributacao.controller.service;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.sql.Connection;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.util.ArrayList;
import java.util.List;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import javax.swing.JOptionPane;
import lc_tributacao.model.dao.EmpresaDao;
import lc_tributacao.model.entities.Empresa;
import lc_tributacao.model.entities.Produto;
import lc_tributacao.util.Versao;
import lc_tributacao.view.TelaInicial;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.DataFormat;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;

public class ProdutoExportExcelService {
    private Connection conn = null;
    private final List<Produto> listaProdutos = new ArrayList<Produto>();
    private final Empresa empresa;

    // Senha da protecao da aba (anti-acidente): a contabilidade preenche os dados, mas nao
    // renomeia/move/apaga o cabecalho -- o import casa as colunas pelo nome do cabecalho.
    private static final String SENHA_CABECALHO = "lctrib";

    public ProdutoExportExcelService(Connection conn) throws SQLException, IOException {
        this.conn = conn;
        this.empresa = new EmpresaDao(conn).getEmpresaPadrao();
        this.getListaDeProdutos();
    }

    /** Cria a celula ja com o estilo informado (todos os estilos de dados sao destravados). */
    private Cell criarCelula(Row linha, int indice, CellStyle estilo) {
        Cell celula = linha.createCell(indice);
        celula.setCellStyle(estilo);
        return celula;
    }

    public void gerarProdutosXls(String filePath) throws IOException, SQLException {
        File planilha = new File(filePath + "\\CLASSIFICAO DE TRIBUTOS.xlsx");
        try (FileOutputStream fileOut = new FileOutputStream(planilha);) {
            // SXSSF: escrita em streaming (janela de 100 linhas em memoria).
            // Formato .xlsx suporta ~1 milhao de linhas (o .xls antigo travava em 65.536).
            SXSSFWorkbook workbook = new SXSSFWorkbook(100);
            try {

            // Estilo TEXTO para preservar zeros a esquerda (ex.: "000001") -- destravado p/ preenchimento
            CellStyle textStyle = workbook.createCellStyle();
            DataFormat dataFormat = workbook.createDataFormat();
            textStyle.setDataFormat(dataFormat.getFormat("@"));
            textStyle.setLocked(false);

            // Estilo comum (numeros / texto livre) -- destravado p/ a contabilidade preencher
            CellStyle dataStyle = workbook.createCellStyle();
            dataStyle.setLocked(false);

            // Estilo do CABECALHO -- travado (a aba e protegida: impede renomear/mover/apagar) + negrito.
            // A trava do cabecalho e o que garante que o import sempre reconheca as colunas no retorno.
            CellStyle headerStyle = workbook.createCellStyle();
            headerStyle.setLocked(true);
            org.apache.poi.ss.usermodel.Font headerFont = workbook.createFont();
            headerFont.setBold(true);
            headerStyle.setFont(headerFont);

            Sheet sheet = workbook.createSheet("TRIBUTACAO");
            int linhas = this.listaProdutos.size();
            TelaInicial.progressBarValor.setMaximum(linhas);

            // Cabecalho com nomes que a contabilidade entende. A ORDEM e fixa; o import reconhece
            // tanto estes nomes quanto os tecnicos antigos (e por posicao, se o cabecalho vier torto).
            String[] cabecalhos = {
                "Cód. Produto", "Cód. Barras", "Descrição", "CFOP", "CST/CSOSN ICMS",
                "ICMS Alíq.(%)", "ICMS Red.BC(%)", "FCP(%)", "ICMS ST(%)", "NCM",
                "cClassTrib", "CST IBS/CBS", "CEST", "CST PIS", "PIS Alíq.(%)",
                "CST COFINS", "COFINS Alíq.(%)", "CST IPI", "IPI Alíq.(%)", "Origem",
                "Obs. Fiscal ICMS", "Gênero", "Cód. Benefício Fiscal", "CBS Alíq.(%)", "CBS Red.BC(%)",
                "IBS Alíq. UF(%)", "IBS Alíq. Município(%)", "IBS Red. Alíq.(%)", "IBS Alíq. Diferimento(%)", "Saneado", "Ativo",
                "CNPJ", "Razão Social"
            };
            Row cabecalho = sheet.createRow(0);
            for (int c = 0; c < cabecalhos.length; c++) {
                Cell hc = cabecalho.createCell(c);
                hc.setCellStyle(headerStyle);
                hc.setCellValue(cabecalhos[c]);
            }

            for (int i = 0; i < linhas; ++i) {
                TelaInicial.progressBarValor.setValue(i + 1);
                Produto p = this.listaProdutos.get(i);
                Row linha = sheet.createRow(i + 1);

                // Toda celula de dados usa dataStyle/textStyle (ambos DESTRAVADOS). So o
                // cabecalho fica travado -- ver protectSheet(SENHA_CABECALHO) no fim.
                this.criarCelula(linha, 0, dataStyle).setCellValue(p.getIdProduto().intValue());
                this.criarCelula(linha, 1, dataStyle).setCellValue(p.getBarras() == null ? "" : p.getBarras());
                this.criarCelula(linha, 2, dataStyle).setCellValue(p.getNome() == null ? "" : p.getNome());

                // CFOP, CST: texto para nao converter "5102" ou "102" em numero
                this.criarCelula(linha, 3, textStyle).setCellValue(p.getCfop() == null ? "" : p.getCfop());
                this.criarCelula(linha, 4, textStyle).setCellValue(p.getCst() == null ? "" : p.getCst());

                this.criarCelula(linha, 5, dataStyle).setCellValue(p.getIcmsAliq());
                this.criarCelula(linha, 6, dataStyle).setCellValue(p.getIcmsAliqRedBc());
                this.criarCelula(linha, 7, dataStyle).setCellValue(p.getIcmsFcpAliq());
                this.criarCelula(linha, 8, dataStyle).setCellValue(p.getIcmsStAliq());

                // NCM: texto para preservar zeros a esquerda (ex: "01234567")
                this.criarCelula(linha, 9, textStyle).setCellValue(p.getNcm() == null ? "" : p.getNcm());

                // CCLASTRIB: texto para preservar zeros a esquerda (ex: "000001")
                this.criarCelula(linha, 10, textStyle).setCellValue(p.getCclasstrib() == null ? "" : p.getCclasstrib());

                // CST_CCLASSTRIB: CST da classificacao tributaria (texto, preserva zeros)
                this.criarCelula(linha, 11, textStyle).setCellValue(p.getCclasstribCst() == null ? "" : p.getCclasstribCst());

                // CEST: texto para preservar zeros a esquerda (ex: "0234567")
                this.criarCelula(linha, 12, textStyle).setCellValue(p.getCest() == null ? "" : p.getCest());

                // PIS, COFINS, IPI: texto para preservar zeros a esquerda (ex: "07", "01")
                this.criarCelula(linha, 13, textStyle).setCellValue(p.getPis() == null ? "" : p.getPis());
                this.criarCelula(linha, 14, dataStyle).setCellValue(p.getPisAliq());
                this.criarCelula(linha, 15, textStyle).setCellValue(p.getCofins() == null ? "" : p.getCofins());
                this.criarCelula(linha, 16, dataStyle).setCellValue(p.getCofinsAliq());
                this.criarCelula(linha, 17, textStyle).setCellValue(p.getIpi() == null ? "" : p.getIpi());
                this.criarCelula(linha, 18, dataStyle).setCellValue(p.getIpiAliq());
                this.criarCelula(linha, 19, dataStyle).setCellValue(p.getOrigem() == null ? "" : p.getOrigem());
                this.criarCelula(linha, 20, dataStyle).setCellValue(p.getIcmsObsFiscal() == null ? "" : p.getIcmsObsFiscal());
                this.criarCelula(linha, 21, dataStyle).setCellValue(p.getGenero() == null ? "" : p.getGenero());

                // ICMS_CODIGO_BENEFICIO_FISCAL: texto para preservar zeros a esquerda
                this.criarCelula(linha, 22, textStyle).setCellValue(p.getIcmsCodigoBeneficioFiscal() == null ? "" : p.getIcmsCodigoBeneficioFiscal());

                this.criarCelula(linha, 23, dataStyle).setCellValue(p.getCbsAliquota() != null ? p.getCbsAliquota() : 0.0);
                this.criarCelula(linha, 24, dataStyle).setCellValue(p.getCbsReducaoBc() != null ? p.getCbsReducaoBc() : 0.0);
                this.criarCelula(linha, 25, dataStyle).setCellValue(p.getIbsAliquotauf() != null ? p.getIbsAliquotauf() : 0.0);
                this.criarCelula(linha, 26, dataStyle).setCellValue(p.getIbsAliquotamun() != null ? p.getIbsAliquotamun() : 0.0);
                this.criarCelula(linha, 27, dataStyle).setCellValue(p.getIbsReducaoAliquota() != null ? p.getIbsReducaoAliquota() : 0.0);
                this.criarCelula(linha, 28, dataStyle).setCellValue(p.getIbsAliquotadiferimento() != null ? p.getIbsAliquotadiferimento() : 0.0);
                this.criarCelula(linha, 29, dataStyle).setCellValue(p.getSaneado() == null ? "Não" : p.getSaneado());

                // ATIVO: informativo, vem de produto.ativo (1 = Sim, 0 = Nao)
                this.criarCelula(linha, 30, dataStyle).setCellValue((p.getAtivo() == null || p.getAtivo() == 1) ? "Sim" : "Não");

                // CNPJ/Razao: so acompanhamento (empresa do ID_EMPRESA_PADRAO do rede.txt). Destravadas
                // de proposito: com celula travada na aba protegida o Excel recusa ordenar a tabela.
                this.criarCelula(linha, 31, textStyle).setCellValue(this.empresa.getCnpj());
                this.criarCelula(linha, 32, textStyle).setCellValue(this.empresa.getRazaoSocial());
            }
            // AutoFiltro no cabecalho + dados: precisa EXISTIR para a contabilidade filtrar/ordenar numa aba
            // protegida (no Excel nao da pra CRIAR filtro com a aba protegida, so usar um ja aplicado).
            sheet.setAutoFilter(new org.apache.poi.ss.util.CellRangeAddress(0, linhas, 0, cabecalhos.length - 1));
            // Protege a aba: cabecalho (travado) nao pode ser alterado; dados ficam editaveis.
            sheet.protectSheet(SENHA_CABECALHO);
            // Libera ordenar e filtrar (AutoFiltro) para a contabilidade -- o cabecalho continua travado.
            org.apache.poi.xssf.usermodel.XSSFSheet xssfSheet = workbook.getXSSFWorkbook().getSheet("TRIBUTACAO");
            xssfSheet.lockSort(false);
            xssfSheet.lockAutoFilter(false);
            xssfSheet.lockFormatColumns(false); // permite AJUSTAR A LARGURA das colunas com a aba protegida
            xssfSheet.lockFormatRows(false);    // e a altura das linhas (o cabecalho continua travado)
            workbook.write(fileOut);
            } finally {
                workbook.dispose(); // remove arquivos temporarios do SXSSF do disco
            }
        }
        TelaInicial.getLog("\n**** RESULTADO EXPORTA\u00c7\u00c3O ****\nQuantidade de produtos: " + this.listaProdutos.size());
        // Com o arquivo ja fechado e antes do aviso, que fica parado esperando o OK.
        RegistroGoogleService.registrarExtracao(this.empresa, planilha);
        JOptionPane.showMessageDialog(null,
            "Tabela exportada com sucesso! \n\n<html><b>Caminho:</b> " + planilha.getPath() + "</html>",
            Versao.getVersaoPrograma(), 1);
    }

    private List<Produto> getListaDeProdutos() throws SQLException {
        String sql = "SELECT "
                + "p.id AS ID_PRODUTO, "
                + "p.codigo_barras AS BARRAS, "
                + "p.nome AS NOME, "
                + "IFNULL(cf.codigocfop, '5102') AS CFOP, "
                + "IFNULL(cs.codigotributario, '102') AS CST, "
                + "IFNULL(g.icms_saida_aliquota, 0.0000) AS ICMS_ALIQ, "
                + "IFNULL(g.icms_saida_aliquota_red_base_calc, 0.0000) AS ICMS_RED_BC, "
                + "IFNULL(g.icms_fcp_aliquota, 0.0000) AS ICMS_FCP, "
                + "IFNULL(g.icms_st_aliquota, 0.0000) AS ICMS_ST, "
                + "IFNULL(n.codigo, '00000000') AS NCM, "
                + "IF(clas.cclasstrib IS NULL,'',clas.cclasstrib) AS CCLASTRIB, "
                + "IFNULL(ccst.cst, '') AS CST_CCLASSTRIB, "
                + "IFNULL(ce.cest, '0000000') AS CEST, "
                + "IFNULL(g.pis_saida, '07') AS PIS, "
                + "IFNULL(g.pis_saida_aliquota, 0.0000) AS ALIQ_PIS, "
                + "IFNULL(g.cofins_saida, '07') AS COFINS, "
                + "IFNULL(g.cofins_saida_aliquota, 0.0000) AS ALIQ_COFINS, "
                + "IFNULL(g.ipi_cst, '') AS IPI, "
                + "IFNULL(g.ipi_aliquota, 0.0000) AS ALIQ_IPI, "
                + "IFNULL(p.origem_produto, '0') AS ORIGEM, "
                + "IFNULL(g.icms_observacao_fiscal, IFNULL(p.trib_icmsobs,'')) AS ICMS_OBS, "
                + "IFNULL(g.genero, IFNULL(p.trib_genero,'')) AS GENERO, "
                + "IFNULL(g.icms_codigo_beneficio_fiscal, '') AS ICMS_CODIGO_BENEFICIO_FISCAL, "
                + "IF(imp.id_produto IS NOT NULL, 'Sim', 'Não') AS SANEADO, "
                + "IFNULL(clas.cbs_aliquota, 0.0000) AS CBS_ALIQUOTA, "
                + "IFNULL(clas.cbs_reducao_bc, 0.0000) AS CBS_REDUCAO_BC, "
                + "IFNULL(clas.ibs_aliquotauf, 0.0000) AS IBS_ALIQUOTAUF, "
                + "IFNULL(clas.ibs_aliquotamun, 0.0000) AS IBS_ALIQUOTAMUN, "
                + "IFNULL(clas.ibs_reducao_aliquota, 0.0000) AS IBS_REDUCAO_ALIQUOTA, "
                + "IFNULL(clas.ibs_aliquotadiferimento, 0.0000) AS IBS_ALIQUOTADIFERIMENTO, "
                + "IFNULL(p.ativo, 1) AS ATIVO "
                + "FROM produto p "
                + "LEFT JOIN grupotributacao g ON g.id = p.id_grupotributacao "
                + "LEFT JOIN grupotributacaocclasstrib clas ON clas.id_grupotributacao = g.id AND clas.ativo = '1' "
                + "LEFT JOIN cclasstribcst ccst ON ccst.id = clas.id_cclasstribcst "
                + "LEFT JOIN cfop cf ON g.id_cfop = cf.id "
                + "LEFT JOIN cst cs ON g.id_cst = cs.id "
                + "LEFT JOIN ncm n ON p.id_ncm = n.id "
                + "LEFT JOIN cest ce ON p.id_cest = ce.id "
                + "LEFT JOIN imendespendentes imp ON imp.id_produto = p.id "
                + "GROUP BY p.id "
                + "ORDER BY p.id";

        PreparedStatement pstm = this.conn.prepareStatement(sql);
        ResultSet rs = pstm.executeQuery();
        while (rs.next()) {
            Produto prod = new Produto();
            prod.setIdProduto(rs.getInt("ID_PRODUTO"));
            prod.setBarras(rs.getString("BARRAS"));
            prod.setNome(rs.getString("NOME"));
            prod.setCfop(rs.getString("CFOP"));
            prod.setCst(rs.getString("CST"));
            prod.setIcmsAliq(rs.getDouble("ICMS_ALIQ"));
            prod.setIcmsAliqRedBc(rs.getDouble("ICMS_RED_BC"));
            prod.setIcmsFcpAliq(rs.getDouble("ICMS_FCP"));
            prod.setIcmsStAliq(rs.getDouble("ICMS_ST"));
            prod.setNcm(rs.getString("NCM"));
            prod.setCclasstrib(rs.getString("CCLASTRIB"));
            prod.setCclasstribCst(rs.getString("CST_CCLASSTRIB"));
            prod.setCest(rs.getString("CEST"));
            prod.setPis(rs.getString("PIS"));
            prod.setPisAliq(rs.getDouble("ALIQ_PIS"));
            prod.setCofins(rs.getString("COFINS"));
            prod.setCofinsAliq(rs.getDouble("ALIQ_COFINS"));
            prod.setIpi(rs.getString("IPI"));
            prod.setIpiAliq(rs.getDouble("ALIQ_IPI"));
            prod.setOrigem(rs.getString("ORIGEM"));
            prod.setIcmsObsFiscal(rs.getString("ICMS_OBS"));
            prod.setGenero(rs.getString("GENERO"));
            prod.setIcmsCodigoBeneficioFiscal(rs.getString("ICMS_CODIGO_BENEFICIO_FISCAL"));
            prod.setSaneado(rs.getString("SANEADO"));
            prod.setCbsAliquota(rs.getDouble("CBS_ALIQUOTA"));
            prod.setCbsReducaoBc(rs.getDouble("CBS_REDUCAO_BC"));
            prod.setIbsAliquotauf(rs.getDouble("IBS_ALIQUOTAUF"));
            prod.setIbsAliquotamun(rs.getDouble("IBS_ALIQUOTAMUN"));
            prod.setIbsReducaoAliquota(rs.getDouble("IBS_REDUCAO_ALIQUOTA"));
            prod.setIbsAliquotadiferimento(rs.getDouble("IBS_ALIQUOTADIFERIMENTO"));
            prod.setAtivo(rs.getInt("ATIVO"));
            this.listaProdutos.add(prod);
        }
        return this.listaProdutos;
    }

    public void progresso(final String filePath) {
        ExecutorService d = Executors.newFixedThreadPool(1);
        d.execute(new Thread() {
            @Override
            public void run() {
                try {
                    ProdutoExportExcelService.this.gerarProdutosXls(filePath);
                } catch (Exception e) {
                    e.printStackTrace();
                    System.exit(0);
                }
            }
        });
        d.shutdown();
    }
}
