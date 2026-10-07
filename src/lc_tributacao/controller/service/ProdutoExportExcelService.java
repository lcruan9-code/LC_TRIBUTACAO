package lc_tributacao.controller.service;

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

    public ProdutoExportExcelService(Connection conn) throws SQLException, IOException {
        this.conn = conn;
        this.getListaDeProdutos();
    }

    public void gerarProdutosXls(String filePath) throws IOException, SQLException {
        try (FileOutputStream fileOut = new FileOutputStream(filePath + "\\CLASSIFICAO DE TRIBUTOS.xlsx");) {
            // SXSSF: escrita em streaming (janela de 100 linhas em memoria).
            // Formato .xlsx suporta ~1 milhao de linhas (o .xls antigo travava em 65.536).
            SXSSFWorkbook workbook = new SXSSFWorkbook(100);
            try {

            // Estilo TEXTO para preservar zeros a esquerda no CCLASTRIB (ex: "000001")
            CellStyle textStyle = workbook.createCellStyle();
            DataFormat dataFormat = workbook.createDataFormat();
            textStyle.setDataFormat(dataFormat.getFormat("@"));

            Sheet sheet = workbook.createSheet("TRIBUTACAO");
            int linhas = this.listaProdutos.size();
            TelaInicial.progressBarValor.setMaximum(linhas);

            Row cabecalho = sheet.createRow(0);
            cabecalho.createCell(0).setCellValue("ID_PRODUTO");
            cabecalho.createCell(1).setCellValue("BARRAS");
            cabecalho.createCell(2).setCellValue("NOME");
            cabecalho.createCell(3).setCellValue("CFOP");
            cabecalho.createCell(4).setCellValue("CST");
            cabecalho.createCell(5).setCellValue("ICMS_ALIQ");
            cabecalho.createCell(6).setCellValue("ICMS_RED_BC");
            cabecalho.createCell(7).setCellValue("ICMS_FCP");
            cabecalho.createCell(8).setCellValue("ICMS_ST");
            cabecalho.createCell(9).setCellValue("NCM");
            cabecalho.createCell(10).setCellValue("CCLASTRIB");
            cabecalho.createCell(11).setCellValue("CST_CCLASSTRIB");
            cabecalho.createCell(12).setCellValue("CEST");
            cabecalho.createCell(13).setCellValue("PIS");
            cabecalho.createCell(14).setCellValue("ALIQ_PIS");
            cabecalho.createCell(15).setCellValue("COFINS");
            cabecalho.createCell(16).setCellValue("ALIQ_COFINS");
            cabecalho.createCell(17).setCellValue("IPI");
            cabecalho.createCell(18).setCellValue("ALIQ_IPI");
            cabecalho.createCell(19).setCellValue("ORIGEM");
            cabecalho.createCell(20).setCellValue("ICMS_OBS_FISCAL");
            cabecalho.createCell(21).setCellValue("GENERO");
            cabecalho.createCell(22).setCellValue("ICMS_CODIGO_BENEFICIO_FISCAL");
            cabecalho.createCell(23).setCellValue("CBS_ALIQUOTA");
            cabecalho.createCell(24).setCellValue("CBS_REDUCAO_BC");
            cabecalho.createCell(25).setCellValue("IBS_ALIQUOTAUF");
            cabecalho.createCell(26).setCellValue("IBS_ALIQUOTAMUN");
            cabecalho.createCell(27).setCellValue("IBS_REDUCAO_ALIQUOTA");
            cabecalho.createCell(28).setCellValue("IBS_ALIQUOTADIFERIMENTO");
            cabecalho.createCell(29).setCellValue("SANEADO");
            cabecalho.createCell(30).setCellValue("ATIVO");

            for (int i = 0; i < linhas; ++i) {
                TelaInicial.progressBarValor.setValue(i + 1);
                Produto p = this.listaProdutos.get(i);
                Row linha = sheet.createRow(i + 1);

                linha.createCell(0).setCellValue(p.getIdProduto().intValue());
                linha.createCell(1).setCellValue(p.getBarras() == null ? "" : p.getBarras());
                linha.createCell(2).setCellValue(p.getNome() == null ? "" : p.getNome());

                // CFOP, CST: texto para nao converter "5102" ou "102" em numero
                Cell cfopCell = linha.createCell(3);
                cfopCell.setCellStyle(textStyle);
                cfopCell.setCellValue(p.getCfop() == null ? "" : p.getCfop());

                Cell cstCell = linha.createCell(4);
                cstCell.setCellStyle(textStyle);
                cstCell.setCellValue(p.getCst() == null ? "" : p.getCst());

                linha.createCell(5).setCellValue(p.getIcmsAliq());
                linha.createCell(6).setCellValue(p.getIcmsAliqRedBc());
                linha.createCell(7).setCellValue(p.getIcmsFcpAliq());
                linha.createCell(8).setCellValue(p.getIcmsStAliq());

                // NCM: texto para preservar zeros a esquerda (ex: "01234567")
                Cell ncmCell = linha.createCell(9);
                ncmCell.setCellStyle(textStyle);
                ncmCell.setCellValue(p.getNcm() == null ? "" : p.getNcm());

                // CCLASTRIB: texto para preservar zeros a esquerda (ex: "000001")
                Cell cclasstribCell = linha.createCell(10);
                cclasstribCell.setCellStyle(textStyle);
                cclasstribCell.setCellValue(p.getCclasstrib() == null ? "" : p.getCclasstrib());

                // CST_CCLASSTRIB: CST da classificacao tributaria (texto, preserva zeros)
                Cell cstCclasCell = linha.createCell(11);
                cstCclasCell.setCellStyle(textStyle);
                cstCclasCell.setCellValue(p.getCclasstribCst() == null ? "" : p.getCclasstribCst());

                // CEST: texto para preservar zeros a esquerda (ex: "0234567")
                Cell cestCell = linha.createCell(12);
                cestCell.setCellStyle(textStyle);
                cestCell.setCellValue(p.getCest() == null ? "" : p.getCest());

                // PIS, COFINS, IPI: texto para preservar zeros a esquerda (ex: "07", "01")
                Cell pisCell = linha.createCell(13);
                pisCell.setCellStyle(textStyle);
                pisCell.setCellValue(p.getPis() == null ? "" : p.getPis());

                linha.createCell(14).setCellValue(p.getPisAliq());

                Cell cofinsCell = linha.createCell(15);
                cofinsCell.setCellStyle(textStyle);
                cofinsCell.setCellValue(p.getCofins() == null ? "" : p.getCofins());

                linha.createCell(16).setCellValue(p.getCofinsAliq());

                Cell ipiCell = linha.createCell(17);
                ipiCell.setCellStyle(textStyle);
                ipiCell.setCellValue(p.getIpi() == null ? "" : p.getIpi());

                linha.createCell(18).setCellValue(p.getIpiAliq());
                linha.createCell(19).setCellValue(p.getOrigem() == null ? "" : p.getOrigem());
                linha.createCell(20).setCellValue(p.getIcmsObsFiscal() == null ? "" : p.getIcmsObsFiscal());
                linha.createCell(21).setCellValue(p.getGenero() == null ? "" : p.getGenero());

                // ICMS_CODIGO_BENEFICIO_FISCAL: texto para preservar zeros a esquerda
                Cell icmsCodBenefCell = linha.createCell(22);
                icmsCodBenefCell.setCellStyle(textStyle);
                icmsCodBenefCell.setCellValue(p.getIcmsCodigoBeneficioFiscal() == null ? "" : p.getIcmsCodigoBeneficioFiscal());

                linha.createCell(23).setCellValue(p.getCbsAliquota() != null ? p.getCbsAliquota() : 0.0);
                linha.createCell(24).setCellValue(p.getCbsReducaoBc() != null ? p.getCbsReducaoBc() : 0.0);
                linha.createCell(25).setCellValue(p.getIbsAliquotauf() != null ? p.getIbsAliquotauf() : 0.0);
                linha.createCell(26).setCellValue(p.getIbsAliquotamun() != null ? p.getIbsAliquotamun() : 0.0);
                linha.createCell(27).setCellValue(p.getIbsReducaoAliquota() != null ? p.getIbsReducaoAliquota() : 0.0);
                linha.createCell(28).setCellValue(p.getIbsAliquotadiferimento() != null ? p.getIbsAliquotadiferimento() : 0.0);
                linha.createCell(29).setCellValue(p.getSaneado() == null ? "Não" : p.getSaneado());

                // ATIVO: informativo, vem de produto.ativo (1 = Sim, 0 = Nao)
                linha.createCell(30).setCellValue((p.getAtivo() == null || p.getAtivo() == 1) ? "Sim" : "Não");
            }
            workbook.write(fileOut);
            JOptionPane.showMessageDialog(null,
                "Tabela exportada com sucesso! \n\n<html><b>Caminho:</b> " + filePath + "\\CLASSIFICAO DE TRIBUTOS.xlsx</html>",
                Versao.getVersaoPrograma(), 1);
            TelaInicial.getLog("\n**** RESULTADO EXPORTA\u00c7\u00c3O ****\nQuantidade de produtos: " + this.listaProdutos.size());
            } finally {
                workbook.dispose(); // remove arquivos temporarios do SXSSF do disco
            }
        }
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
