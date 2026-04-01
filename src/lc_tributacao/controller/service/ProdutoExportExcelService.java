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
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;

public class ProdutoExportExcelService {
    private Connection conn = null;
    private final List<Produto> listaProdutos = new ArrayList<Produto>();

    public ProdutoExportExcelService(Connection conn) throws SQLException, IOException {
        this.conn = conn;
        this.getListaDeProdutos();
    }

    public void gerarProdutosXls(String filePath) throws IOException, SQLException {
        try (FileOutputStream fileOut = new FileOutputStream(filePath + "\\CLASSIFICAO DE TRIBUTOS.xls");){
            HSSFWorkbook workbook = new HSSFWorkbook();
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
            cabecalho.createCell(11).setCellValue("CEST");
            cabecalho.createCell(12).setCellValue("PIS");
            cabecalho.createCell(13).setCellValue("ALIQ_PIS");
            cabecalho.createCell(14).setCellValue("COFINS");
            cabecalho.createCell(15).setCellValue("ALIQ_COFINS");
            cabecalho.createCell(16).setCellValue("IPI");
            cabecalho.createCell(17).setCellValue("ALIQ_IPI");
            cabecalho.createCell(18).setCellValue("ORIGEM");
            cabecalho.createCell(19).setCellValue("ICMS_OBS_FISCAL");
            cabecalho.createCell(20).setCellValue("GENERO");
            cabecalho.createCell(21).setCellValue("ICMS_CODIGO_BENEFICIO_FISCAL");
            for (int i = 0; i < linhas; ++i) {
                TelaInicial.progressBarValor.setValue(i + 1);
                Produto p = this.listaProdutos.get(i);
                Row linha = sheet.createRow(i + 1);
                linha.createCell(0).setCellValue(p.getIdProduto().intValue());
                linha.createCell(1).setCellValue(p.getBarras());
                linha.createCell(2).setCellValue(p.getNome());
                linha.createCell(3).setCellValue(p.getCfop());
                linha.createCell(4).setCellValue(p.getCst());
                linha.createCell(5).setCellValue(p.getIcmsAliq());
                linha.createCell(6).setCellValue(p.getIcmsAliqRedBc());
                linha.createCell(7).setCellValue(p.getIcmsFcpAliq());
                linha.createCell(8).setCellValue(p.getIcmsStAliq());
                linha.createCell(9).setCellValue(p.getNcm());
                linha.createCell(10).setCellValue(p.getCclasstrib());
                linha.createCell(11).setCellValue(p.getCest());
                linha.createCell(12).setCellValue(p.getPis());
                linha.createCell(13).setCellValue(p.getPisAliq());
                linha.createCell(14).setCellValue(p.getCofins());
                linha.createCell(15).setCellValue(p.getCofinsAliq());
                linha.createCell(16).setCellValue(p.getIpi());
                linha.createCell(17).setCellValue(p.getIpiAliq());
                linha.createCell(18).setCellValue(p.getOrigem());
                linha.createCell(19).setCellValue(p.getIcmsObsFiscal());
                linha.createCell(20).setCellValue(p.getGenero());
                linha.createCell(21).setCellValue(p.getIcmsCodigoBeneficioFiscal() == null ? "" : p.getIcmsCodigoBeneficioFiscal());
            }
            workbook.write(fileOut);
            JOptionPane.showMessageDialog(null, "Tabela exportada com sucesso! \n\n<html><b>Caminho:</b> " + filePath + "\\CLASSIFICAO DE TRIBUTOS.xls</html>", Versao.getVersaoPrograma(), 1);
            TelaInicial.getLog("\n**** RESULTADO EXPORTA\u00c7\u00c3O ****\nQuantidade de produtos: " + this.listaProdutos.size());
        }
    }

    private List<Produto> getListaDeProdutos() throws SQLException {
        String sql = "SELECT p.id as ID_PRODUTO, p.codigo_barras as BARRAS, p.nome as NOME, IFNULL(cf.codigocfop, '5102') as CFOP,IFNULL(cs.codigotributario, '102') as CST,IFNULL(g.icms_saida_aliquota, 0.0000) as ICMS_ALIQ, IFNULL(g.icms_saida_aliquota_red_base_calc, 0.0000) as ICMS_RED_BC, IFNULL(g.icms_fcp_aliquota, 0.0000) as ICMS_FCP, IFNULL(g.icms_st_aliquota, 0.0000) as ICMS_ST, IFNULL(n.codigo, '00000000') as NCM, IF(clas.cclasstrib IS NULL,'',clas.cclasstrib) AS CCLASTRIB, IFNULL(ce.cest, '0000000') as CEST, IFNULL(g.pis_saida, '07') as PIS, IFNULL(g.pis_saida_aliquota, 0.0000) as ALIQ_PIS, IFNULL(g.cofins_saida, '07') as COFINS, IFNULL(g.cofins_saida_aliquota, 0.0000) as ALIQ_COFINS, IFNULL(g.ipi_cst, '') as IPI, IFNULL(g.ipi_aliquota, 0.0000) as ALIQ_IPI, IFNULL(g.origem, IFNULL(p.origem_produto,'0')) as ORIGEM, IFNULL(g.icms_observacao_fiscal, IFNULL(p.trib_icmsobs,'')) as ICMS_OBS, IFNULL(g.genero, IFNULL(p.trib_genero,'')) as GENERO, IFNULL(g.icms_codigo_beneficio_fiscal, '') as ICMS_CODIGO_BENEFICIO_FISCAL FROM produto p LEFT JOIN grupotributacao g ON g.id = p.id_grupotributacao LEFT JOIN grupotributacaocclasstrib clas ON clas.id_grupotributacao = g.id LEFT JOIN cfop cf ON g.id_cfop = cf.id LEFT JOIN cst cs ON g.id_cst = cs.id LEFT JOIN ncm n ON g.id_ncm = n.id LEFT JOIN cest ce ON g.id_cest = ce.id WHERE p.ativo = 1 ORDER BY p.id;";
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
            this.listaProdutos.add(prod);
        }
        return this.listaProdutos;
    }

    public void progresso(final String filePath) {
        ExecutorService d = Executors.newFixedThreadPool(1);
        d.execute(new Thread(){

            @Override
            public void run() {
                try {
                    ProdutoExportExcelService.this.gerarProdutosXls(filePath);
                }
                catch (Exception e) {
                    e.printStackTrace();
                    System.exit(0);
                }
            }
        });
        d.shutdown();
    }
}

