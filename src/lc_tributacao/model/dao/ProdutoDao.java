package lc_tributacao.model.dao;

import java.io.BufferedReader;
import java.io.File;
import java.io.InputStreamReader;
import java.sql.Connection;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.util.List;
import javax.swing.JOptionPane;
import lc_tributacao.controller.conexao.GenericMysqlDAO;
import lc_tributacao.model.entities.Produto;
import lc_tributacao.util.DataHora;
import lc_tributacao.util.Versao;
import lc_tributacao.view.TelaInicial;

public class ProdutoDao {
    private Connection conn = null;
    private boolean idxTtIdProduto = false;
    private boolean idxTtCest = false;
    private boolean idxTtNcm = false;
    private boolean idxTtCst = false;
    private boolean idxTtCfop = false;
    private boolean idxCestCest = false;
    private boolean idxNcmCodigo = false;
    private boolean idxCstCodigo = false;
    private boolean idxCfopCodigo = false;
    private boolean idxGtMatch = false;

    public ProdutoDao(Connection conn) throws SQLException {
        this.conn = conn;
    }

    public void iniciarProcesso(final List<Produto> listaProdutos) {
        TelaInicial.progressBarValor.setMinimum(0);
        TelaInicial.progressBarValor.setMaximum(100);
        TelaInicial.progressBarValor.setValue(0);
        TelaInicial.progressBarDescricao.setValue(0);
        TelaInicial.progressBarDescricao.setString("Iniciando processo...");
        // Executado de forma sincrona; a thread e o cursor de espera sao
        // controlados por quem chama (TelaInicial), cobrindo backup + leitura + processo.
        try {
                    TelaInicial.etapa(0);
                    TelaInicial.progressBarDescricao.setString("Realizando backup...");
                    TelaInicial.progressBarDescricao.setValue(5);
                    TelaInicial.progressBarValor.setValue(5);
                    ProdutoDao.this.realizarBackupAntesDoProcesso();
                    TelaInicial.etapa(1);
                    TelaInicial.progressBarDescricao.setString("Importando planilha...");
                    TelaInicial.progressBarDescricao.setValue(10);
                    TelaInicial.progressBarValor.setValue(10);
                    ProdutoDao.this.inserirProdutosNaTabelaTemp(listaProdutos);
                    TelaInicial.etapa(2);
                    TelaInicial.progressBarDescricao.setString("Otimizando (\u00edndices tempor\u00e1rios)...");
                    TelaInicial.progressBarDescricao.setValue(15);
                    TelaInicial.progressBarValor.setValue(15);
                    ProdutoDao.this.criarIndicesTemporariosImportacao();
                    TelaInicial.etapa(3);
                    ProdutoDao.this.inserirNcmsFaltantes();
                    TelaInicial.etapa(4);
                    ProdutoDao.this.inserirCestsFaltantes();
                    TelaInicial.etapa(5);
                    ProdutoDao.this.updateProdutosIdNCM();
                    TelaInicial.etapa(6);
                    ProdutoDao.this.updateProdutosIdCEST();
                    TelaInicial.etapa(7);
                    ProdutoDao.this.updateProdutosIdCST_DIRETO();
                    TelaInicial.etapa(8);
                    ProdutoDao.this.updateProdutosIdCFOP_DIRETO();
                    TelaInicial.etapa(9);
                    ProdutoDao.this.updateProdutosOrigem();
                    TelaInicial.etapa(10);
                    ProdutoDao.this.updateProdutosGenero();
                    TelaInicial.etapa(11);
                    ProdutoDao.this.updateProdutosPisEAliquota();
                    TelaInicial.etapa(12);
                    ProdutoDao.this.updateProdutosCofinsEAliquota();
                    TelaInicial.etapa(13);
                    ProdutoDao.this.updateProdutosIpiEAliquota();
                    TelaInicial.etapa(14);
                    ProdutoDao.this.updateProdutosAliquotaIcms();
                    TelaInicial.etapa(15);
                    ProdutoDao.this.updateProdutosAliquotaIcmsReducaoBaseCalculo();
                    TelaInicial.etapa(16);
                    ProdutoDao.this.updateProdutosAliquotaIcmsFcp();
                    TelaInicial.etapa(17);
                    ProdutoDao.this.updateProdutosObsFiscal();
                    TelaInicial.etapa(18);
                    ProdutoDao.this.normalizarTributacaoNula();
                    TelaInicial.etapa(19);
                    ProdutoDao.this.recriarGruposTributacao();
                    TelaInicial.etapa(20);
                    ProdutoDao.this.normalizarGrupoTributacaoNulo();
                    TelaInicial.etapa(21);
                    ProdutoDao.this.updateProdutosIdGrupoTributacaoRobusto();
                    TelaInicial.etapa(22);
                    ProdutoDao.this.recriarIbsCbs();
                    TelaInicial.etapasConcluir();
                    TelaInicial.progressBarValor.setValue(100);
                    TelaInicial.progressBarDescricao.setValue(100);
                    TelaInicial.progressBarDescricao.setString("Conclu\u00eddo");
                    JOptionPane.showMessageDialog(null, "Processo conclu\u00eddo com sucesso!", Versao.getVersaoPrograma(), 1);
                }
                catch (Exception e) {
                    e.printStackTrace();
                    TelaInicial.progressBarDescricao.setString("Erro");
                    JOptionPane.showMessageDialog(null, "Erro no processo:\n\n" + e.getMessage(), Versao.getVersaoPrograma(), 0);
                    System.exit(0);
                }
                finally {
                    try {
                        ProdutoDao.this.removerIndicesTemporariosImportacao();
                    }
                    catch (Exception ex) {
                        TelaInicial.getLog("Aviso: falha ao remover \u00edndices tempor\u00e1rios: " + ex.getMessage());
                    }
                }
    }

    private void inserirProdutosNaTabelaTemp(List<Produto> listaProdutos) throws SQLException {
        TelaInicial.progressBarDescricao.setValue(20);
        TelaInicial.progressBarDescricao.setString("Importando produtos do Excel");
        int total = listaProdutos.size();
        int progresso = 0;
        final int TAM_LOTE = 1000;
        boolean autoCommitAnterior = this.conn.getAutoCommit();
        String sql = "INSERT INTO tributacaotemp(id_produto, barras, nome, cfop, cst, icms_aliq, icms_aliq_red_bc, icms_fcp_aliq, icms_st_aliq, ncm, cclasstrib, cclasstrib_cst, cest, pis, pis_aliq, cofins, cofins_aliq, ipi, ipi_aliq, origem, icms_obs_fiscal, genero, icms_codigo_beneficio_fiscal, cbs_aliquota, cbs_reducao_bc, ibs_aliquotauf, ibs_aliquotamun, ibs_reducao_aliquota, ibs_aliquotadiferimento, data_hora) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)";
        this.conn.setAutoCommit(false);
        try (PreparedStatement pstm = this.conn.prepareStatement(sql)) {
            for (Produto p : listaProdutos) {
                pstm.setInt(1, p.getIdProduto());
                pstm.setString(2, p.getBarras());
                pstm.setString(3, p.getNome());
                pstm.setString(4, p.getCfop());
                pstm.setString(5, p.getCst());
                pstm.setDouble(6, p.getIcmsAliq() != null ? p.getIcmsAliq() : 0.0);
                pstm.setDouble(7, p.getIcmsAliqRedBc() != null ? p.getIcmsAliqRedBc() : 0.0);
                pstm.setDouble(8, p.getIcmsFcpAliq() != null ? p.getIcmsFcpAliq() : 0.0);
                pstm.setDouble(9, p.getIcmsStAliq() != null ? p.getIcmsStAliq() : 0.0);
                pstm.setString(10, p.getNcm());
                pstm.setString(11, p.getCclasstrib());
                pstm.setString(12, p.getCclasstribCst());
                pstm.setString(13, p.getCest());
                pstm.setString(14, p.getPis());
                pstm.setDouble(15, p.getPisAliq() != null ? p.getPisAliq() : 0.0);
                pstm.setString(16, p.getCofins());
                pstm.setDouble(17, p.getCofinsAliq() != null ? p.getCofinsAliq() : 0.0);
                pstm.setString(18, p.getIpi());
                pstm.setDouble(19, p.getIpiAliq() != null ? p.getIpiAliq() : 0.0);
                pstm.setString(20, p.getOrigem());
                pstm.setString(21, p.getIcmsObsFiscal());
                pstm.setString(22, p.getGenero());
                pstm.setString(23, p.getIcmsCodigoBeneficioFiscal());
                pstm.setDouble(24, p.getCbsAliquota() != null ? p.getCbsAliquota() : 0.0);
                pstm.setDouble(25, p.getCbsReducaoBc() != null ? p.getCbsReducaoBc() : 0.0);
                pstm.setDouble(26, p.getIbsAliquotauf() != null ? p.getIbsAliquotauf() : 0.0);
                pstm.setDouble(27, p.getIbsAliquotamun() != null ? p.getIbsAliquotamun() : 0.0);
                pstm.setDouble(28, p.getIbsReducaoAliquota() != null ? p.getIbsReducaoAliquota() : 0.0);
                pstm.setDouble(29, p.getIbsAliquotadiferimento() != null ? p.getIbsAliquotadiferimento() : 0.0);
                pstm.setString(30, DataHora.getDataHoraAtual());
                pstm.addBatch();
                progresso++;
                if (progresso % TAM_LOTE == 0) {
                    pstm.executeBatch();
                    TelaInicial.progressBarValor.setValue((int)Math.round((double)progresso / (double)total * 100.0));
                }
            }
            pstm.executeBatch(); // descarrega o ultimo lote (resto < TAM_LOTE)
            this.conn.commit();
            TelaInicial.progressBarValor.setValue(100);
        } catch (SQLException e) {
            this.conn.rollback();
            throw e;
        } finally {
            this.conn.setAutoCommit(autoCommitAnterior);
        }
    }

    private boolean indexExiste(String tabela, String indice) throws SQLException {
        String sql = "SELECT COUNT(*) FROM information_schema.STATISTICS WHERE table_schema = DATABASE() AND table_name = ? AND index_name = ?";
        try (PreparedStatement pstm = this.conn.prepareStatement(sql)) {
            pstm.setString(1, tabela);
            pstm.setString(2, indice);
            try (ResultSet rs = pstm.executeQuery()) {
                if (rs.next()) {
                    return rs.getInt(1) > 0;
                }
            }
        }
        return false;
    }

    private boolean criarIndiceSeNaoExistir(String tabela, String indice, String colunas) throws SQLException {
        if (this.indexExiste(tabela, indice)) {
            return false;
        }
        String sql = "CREATE INDEX " + indice + " ON " + tabela + " (" + colunas + ")";
        try (PreparedStatement pstm = this.conn.prepareStatement(sql);){
            pstm.execute();
            boolean bl = true;
            return bl;
        }
    }

    private void droparIndiceSeExistir(String tabela, String indice) throws SQLException {
        if (!this.indexExiste(tabela, indice)) {
            return;
        }
        String sql = "DROP INDEX " + indice + " ON " + tabela;
        try (PreparedStatement pstm = this.conn.prepareStatement(sql);){
            pstm.execute();
        }
    }

    private void criarIndicesTemporariosImportacao() throws SQLException {
        this.idxTtIdProduto = this.criarIndiceSeNaoExistir("tributacaotemp", "idx_tt_id_produto", "id_produto");
        this.idxTtCest = this.criarIndiceSeNaoExistir("tributacaotemp", "idx_tt_cest", "cest");
        this.idxTtNcm = this.criarIndiceSeNaoExistir("tributacaotemp", "idx_tt_ncm", "ncm");
        this.idxTtCst = this.criarIndiceSeNaoExistir("tributacaotemp", "idx_tt_cst", "cst");
        this.idxTtCfop = this.criarIndiceSeNaoExistir("tributacaotemp", "idx_tt_cfop", "cfop");
        this.idxCestCest = this.criarIndiceSeNaoExistir("cest", "idx_cest_cest", "cest");
        this.idxNcmCodigo = this.criarIndiceSeNaoExistir("ncm", "idx_ncm_codigo", "codigo");
        this.idxCstCodigo = this.criarIndiceSeNaoExistir("cst", "idx_cst_codigo", "codigotributario");
        this.idxCfopCodigo = this.criarIndiceSeNaoExistir("cfop", "idx_cfop_codigo", "codigocfop");
    }

    private void removerIndicesTemporariosImportacao() throws SQLException {
        if (this.idxTtIdProduto) {
            this.droparIndiceSeExistir("tributacaotemp", "idx_tt_id_produto");
        }
        if (this.idxTtCest) {
            this.droparIndiceSeExistir("tributacaotemp", "idx_tt_cest");
        }
        if (this.idxTtNcm) {
            this.droparIndiceSeExistir("tributacaotemp", "idx_tt_ncm");
        }
        if (this.idxTtCst) {
            this.droparIndiceSeExistir("tributacaotemp", "idx_tt_cst");
        }
        if (this.idxTtCfop) {
            this.droparIndiceSeExistir("tributacaotemp", "idx_tt_cfop");
        }
        if (this.idxCestCest) {
            this.droparIndiceSeExistir("cest", "idx_cest_cest");
        }
        if (this.idxNcmCodigo) {
            this.droparIndiceSeExistir("ncm", "idx_ncm_codigo");
        }
        if (this.idxCstCodigo) {
            this.droparIndiceSeExistir("cst", "idx_cst_codigo");
        }
        if (this.idxCfopCodigo) {
            this.droparIndiceSeExistir("cfop", "idx_cfop_codigo");
        }
        if (this.idxGtMatch) {
            this.droparIndiceSeExistir("grupotributacao", "idx_gt_match");
        }
    }

    private void inserirNcmsFaltantes() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(30);
        TelaInicial.progressBarDescricao.setString("Inserindo NCMs faltantes");
        String sql = "INSERT INTO ncm(codigo, ex, descricao, aliquota_nacional, aliquota_internacional, aliquota_estadual, aliquota_municipal, vigenciainicio, vigenciafim, chave, versao, ativo) SELECT t.ncm, '', '', 0, 0, 0, 0, NULL, NULL, '', '', 1 FROM tributacaotemp t LEFT JOIN ncm n ON n.codigo = t.ncm WHERE t.ncm IS NOT NULL AND LENGTH(t.ncm)=8 AND t.ncm <> '' AND t.ncm <> '00000000' AND n.id IS NULL GROUP BY t.ncm;";
        try (PreparedStatement pstm = this.conn.prepareStatement(sql);){
            int r = pstm.executeUpdate();
            TelaInicial.getLog("NCM inseridos: " + r);
        }
    }

    private void inserirCestsFaltantes() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(35);
        TelaInicial.progressBarDescricao.setString("Inserindo CESTs faltantes");
        String sql = "INSERT INTO cest(cest, ncm, descricao) SELECT t.cest, '00000000', '' FROM tributacaotemp t LEFT JOIN cest c ON c.cest = t.cest WHERE t.cest IS NOT NULL AND LENGTH(t.cest)=7 AND t.cest <> '' AND t.cest <> '0000000' AND c.id IS NULL GROUP BY t.cest;";
        try (PreparedStatement pstm = this.conn.prepareStatement(sql);){
            int r = pstm.executeUpdate();
            TelaInicial.getLog("CEST inseridos: " + r);
        }
    }

    private void updateProdutosIdNCM() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(45);
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id INNER JOIN ncm n ON n.codigo = t.ncm SET p.id_ncm = n.id WHERE t.ncm IS NOT NULL AND t.ncm != '' AND t.ncm != '00000000' AND p.id_ncm != n.id;");){
            TelaInicial.getLog("NCM -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosIdCEST() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(50);
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id INNER JOIN cest c ON c.cest = t.cest SET p.id_cest = c.id WHERE t.cest IS NOT NULL AND t.cest <> '' AND t.cest <> '0000000'   AND (p.id_cest IS NULL OR p.id_cest != c.id);");){
            TelaInicial.getLog("CEST -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosIdCST_DIRETO() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(55);
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id INNER JOIN cst c ON CAST(c.codigotributario AS UNSIGNED) = CAST(NULLIF(TRIM(REPLACE(t.cst,'.0','')), '') AS UNSIGNED) SET p.id_cst = c.id WHERE NULLIF(TRIM(REPLACE(t.cst,'.0','')), '') IS NOT NULL   AND (p.id_cst IS NULL OR p.id_cst <> c.id);");){
            TelaInicial.getLog("CST (direto) -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosIdCFOP_DIRETO() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(60);
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id INNER JOIN cfop f ON CAST(f.codigocfop AS UNSIGNED) = CAST(NULLIF(TRIM(REPLACE(t.cfop,'.0','')), '') AS UNSIGNED) SET p.id_cfop = f.id WHERE NULLIF(TRIM(REPLACE(t.cfop,'.0','')), '') IS NOT NULL   AND (p.id_cfop IS NULL OR p.id_cfop <> f.id);");){
            TelaInicial.getLog("CFOP (direto) -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosPisEAliquota() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(62);
        // Ignora se PIS estiver branco ou '00' (nao alterado no Excel)
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id SET p.trib_pissaida = t.pis, p.trib_pisaliqsaida = t.pis_aliq WHERE t.pis IS NOT NULL AND TRIM(t.pis) != '' AND TRIM(t.pis) != '00' AND (NOT (p.trib_pissaida <=> t.pis) OR NOT (p.trib_pisaliqsaida <=> t.pis_aliq));");){
            TelaInicial.getLog("PIS -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosCofinsEAliquota() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(64);
        // Ignora se COFINS estiver branco ou '00' (nao alterado no Excel)
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id SET p.trib_cofinssaida = t.cofins, p.trib_cofinsaliqsaida = t.cofins_aliq WHERE t.cofins IS NOT NULL AND TRIM(t.cofins) != '' AND TRIM(t.cofins) != '00' AND (NOT (p.trib_cofinssaida <=> t.cofins) OR NOT (p.trib_cofinsaliqsaida <=> t.cofins_aliq));");){
            TelaInicial.getLog("COFINS -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosIpiEAliquota() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(66);
        // Ignora se IPI estiver branco (nao alterado no Excel)
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id SET p.trib_ipisaida = t.ipi, p.trib_ipialiqsaida = t.ipi_aliq WHERE t.ipi IS NOT NULL AND TRIM(t.ipi) != '' AND (NOT (p.trib_ipisaida <=> t.ipi) OR NOT (p.trib_ipialiqsaida <=> t.ipi_aliq));");){
            TelaInicial.getLog("IPI -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosOrigem() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(68);
        // Ignora se ORIGEM estiver branca (nao alterada no Excel)
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id SET p.origem_produto = t.origem WHERE t.origem IS NOT NULL AND TRIM(t.origem) != '' AND NOT (p.origem_produto <=> t.origem);");){
            TelaInicial.getLog("ORIGEM -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosGenero() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(70);
        // Ignora se GENERO estiver branco (nao alterado no Excel)
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id SET p.trib_genero = t.genero WHERE t.genero IS NOT NULL AND TRIM(t.genero) != '' AND NOT (p.trib_genero <=> t.genero);");){
            TelaInicial.getLog("GENERO -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosAliquotaIcms() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(72);
        // Ignora se ICMS_ALIQ for 0 (nao alterado no Excel)
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id SET p.trib_icmsaliqsaida = t.icms_aliq WHERE t.icms_aliq != 0 AND NOT (p.trib_icmsaliqsaida <=> t.icms_aliq);");){
            TelaInicial.getLog("ICMS -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosAliquotaIcmsReducaoBaseCalculo() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(74);
        // Ignora se ICMS_RED_BC for 0 (nao alterado no Excel)
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id SET p.trib_icmsaliqredbasecalcsaida = t.icms_aliq_red_bc WHERE t.icms_aliq_red_bc != 0 AND NOT (p.trib_icmsaliqredbasecalcsaida <=> t.icms_aliq_red_bc);");){
            TelaInicial.getLog("ICMS RED BC -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosAliquotaIcmsFcp() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(76);
        // Ignora se ICMS_FCP for 0 (nao alterado no Excel)
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id SET p.trib_icmsfcpaliq = t.icms_fcp_aliq WHERE t.icms_fcp_aliq != 0 AND NOT (p.trib_icmsfcpaliq <=> t.icms_fcp_aliq);");){
            TelaInicial.getLog("ICMS FCP -> produto: " + pstm.executeUpdate());
        }
    }

    private void updateProdutosObsFiscal() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(78);
        // Ignora se OBS_FISCAL estiver branca (nao alterada no Excel)
        try (PreparedStatement pstm = this.conn.prepareStatement("UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id SET p.trib_icmsobs = t.icms_obs_fiscal WHERE t.icms_obs_fiscal IS NOT NULL AND TRIM(t.icms_obs_fiscal) != '' AND IFNULL(p.trib_icmsobs,'') != t.icms_obs_fiscal;");){
            TelaInicial.getLog("OBS FISCAL -> produto: " + pstm.executeUpdate());
        }
    }

    /**
     * Null safety: normaliza para 0/default os campos tributarios que ficaram NULL
     * no produto, ANTES de recriar os grupos de tributacao (que usam produto.trib_* como fonte).
     *
     * Atua apenas nos produtos presentes na planilha importada (INNER JOIN tributacaotemp).
     * Roda DEPOIS dos updates: os valores reais (!= 0) ja foram gravados; aqui so os
     * campos que continuaram NULL recebem o default. Defaults seguem o que o export ja
     * assume via IFNULL (pis/cofins '07', origem '0', demais 0/'').
     */
    private void normalizarTributacaoNula() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(80);
        TelaInicial.progressBarDescricao.setString("Normalizando tributação nula");
        String sql = "UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id SET "
                + "p.trib_pissaida = IFNULL(p.trib_pissaida, '07'), "
                + "p.trib_cofinssaida = IFNULL(p.trib_cofinssaida, '07'), "
                + "p.trib_ipisaida = IFNULL(p.trib_ipisaida, ''), "
                + "p.trib_genero = IFNULL(p.trib_genero, ''), "
                + "p.origem_produto = IFNULL(p.origem_produto, '0'), "
                + "p.trib_pisaliqsaida = IFNULL(p.trib_pisaliqsaida, 0), "
                + "p.trib_cofinsaliqsaida = IFNULL(p.trib_cofinsaliqsaida, 0), "
                + "p.trib_ipialiqsaida = IFNULL(p.trib_ipialiqsaida, 0), "
                + "p.trib_icmsaliqsaida = IFNULL(p.trib_icmsaliqsaida, 0), "
                + "p.trib_icmsaliqredbasecalcsaida = IFNULL(p.trib_icmsaliqredbasecalcsaida, 0), "
                + "p.trib_icmsfcpaliq = IFNULL(p.trib_icmsfcpaliq, 0), "
                + "p.trib_icmsobs = IFNULL(p.trib_icmsobs, '') "
                + "WHERE p.ativo = 1;";
        try (PreparedStatement pstm = this.conn.prepareStatement(sql);) {
            TelaInicial.getLog("Tributação nula normalizada (produtos): " + pstm.executeUpdate());
        }
    }

    private void recriarGruposTributacao() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(82);
        TelaInicial.progressBarDescricao.setString("Recriando grupos de tributa\u00e7\u00e3o");
        try (PreparedStatement del = this.conn.prepareStatement("DELETE FROM grupotributacao WHERE id > 1;");){
            del.executeUpdate();
        }
        try (PreparedStatement ai = this.conn.prepareStatement("ALTER TABLE grupotributacao AUTO_INCREMENT = 1;")) {
            ai.executeUpdate();
        }
        String insert = "INSERT INTO grupotributacao(nome, id_estado, uf, id_ncm, id_cest, id_cfop, id_cfop_bonificacao, id_cfop_devolucao, id_cfop_transferencia, ncm, origem, genero, id_cst, icms_saida_aliquota, icms_saida_aliquota_red_base_calc, pis_saida, cofins_saida, pis_saida_aliquota, cofins_saida_aliquota, ipi_cst, ipi_aliquota, ipi_ex, ipi_codigo_enquadramento, icms_fcp_aliquota, icms_observacao_fiscal, icms_difererimento_aliquota, icms_pode_desonerado, icms_motivo_desonerado, icms_indic_deduz_desonerado, icms_codigo_beneficio_fiscal, pis_nri, cofins_nri, preco_cmv, imendes_codigo_grupo, imendes_codigo_regra, datahora_alteracao, ativo) SELECT CONCAT('NCM ', ncm.codigo,' CST ', cst.codigotributario, ' ICMS ', p.trib_icmsaliqsaida, ' RED BC ICMS ', p.trib_icmsaliqredbasecalcsaida, ' FCP ', p.trib_icmsfcpaliq, ' PIS ', p.trib_pissaida, ' ', p.trib_pisaliqsaida,' COFINS ', p.trib_cofinssaida, ' ', p.trib_cofinsaliqsaida, ' IPI ', p.trib_ipisaida, ' ', p.trib_ipialiqsaida, ' GT: ', IFNULL(p.id_grupotributacao, 1)) AS nome, est.id AS id_estado, est.uf AS uf, p.id_ncm, p.id_cest, p.id_cfop, 414, 23, 311, ncm.codigo, p.origem_produto, p.trib_genero, p.id_cst, p.trib_icmsaliqsaida, p.trib_icmsaliqredbasecalcsaida, p.trib_pissaida, p.trib_cofinssaida, p.trib_pisaliqsaida, p.trib_cofinsaliqsaida, p.trib_ipisaida, p.trib_ipialiqsaida, '', '', p.trib_icmsfcpaliq, IFNULL(p.trib_icmsobs,''),0, 'NAO', '', '', IFNULL(t.icms_codigo_beneficio_fiscal,''), '', '', 0, '', '', NOW(), '1' FROM produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id INNER JOIN empresa e ON e.id = p.id_empresa INNER JOIN estados est ON est.id = e.id_estados INNER JOIN ncm ncm ON ncm.id = p.id_ncm INNER JOIN cst cst ON cst.id = p.id_cst WHERE p.ativo = 1 GROUP BY est.id, est.uf, p.id_ncm, p.id_cest, p.id_cfop, p.id_cst, p.trib_icmsaliqsaida, p.trib_icmsaliqredbasecalcsaida, p.trib_icmsfcpaliq, p.trib_pissaida, p.trib_pisaliqsaida, p.trib_cofinssaida, p.trib_cofinsaliqsaida, p.trib_ipisaida, p.trib_ipialiqsaida, p.origem_produto, p.trib_genero, IFNULL(t.icms_codigo_beneficio_fiscal,'');";
        try (PreparedStatement pstm = this.conn.prepareStatement(insert);){
            int r = pstm.executeUpdate();
            TelaInicial.getLog("Grupos recriados: " + r);
        }
    }

    /**
     * Null safety do grupo de tributacao: as colunas de aliquota abaixo NAO sao
     * preenchidas pelo INSERT do recriarGruposTributacao (ficam com o DEFAULT NULL
     * da tabela, pois no ERP quem aplica o padrao 0.0000 e uma procedure que o
     * INSERT direto nao dispara). Este pos-INSERT replica esse padrao: troca NULL
     * por 0.0000 nos grupos recriados (id > 1). IFNULL e idempotente — nao altera
     * valores ja preenchidos.
     */
    private void normalizarGrupoTributacaoNulo() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(90);
        TelaInicial.progressBarDescricao.setString("Normalizando grupos (nulos -> 0)");
        String sql = "UPDATE grupotributacao SET "
                + "icms_desonerado_aliquota = IFNULL(icms_desonerado_aliquota, 0), "
                + "icms_efetivo_aliquota = IFNULL(icms_efetivo_aliquota, 0), "
                + "icms_efetivo_aliquota_red_base_calc = IFNULL(icms_efetivo_aliquota_red_base_calc, 0), "
                + "icms_st_aliquota = IFNULL(icms_st_aliquota, 0), "
                + "icms_st_red_base_calc_aliquota = IFNULL(icms_st_red_base_calc_aliquota, 0), "
                + "icms_isencao_aliquota = IFNULL(icms_isencao_aliquota, 0), "
                + "icms_iva = IFNULL(icms_iva, 0) "
                + "WHERE id > 1;";
        try (PreparedStatement pstm = this.conn.prepareStatement(sql);) {
            TelaInicial.getLog("Grupo tributação normalizado (nulos -> 0): " + pstm.executeUpdate());
        }
    }

    private void updateProdutosIdGrupoTributacaoRobusto() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(88);
        TelaInicial.progressBarDescricao.setString("Vinculando produtos ao novo grupo");
        // Indice temporario para acelerar o JOIN de vinculo produto -> grupo (16 colunas).
        // Criado aqui porque o grupotributacao so foi populado em recriarGruposTributacao.
        // Removido em removerIndicesTemporariosImportacao (finally) — sem residuo no banco.
        this.idxGtMatch = this.criarIndiceSeNaoExistir("grupotributacao", "idx_gt_match", "id_estado, id_ncm, id_cst, id_cfop, id_cest");
        String sql = "UPDATE produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id INNER JOIN empresa e ON e.id = p.id_empresa INNER JOIN estados est ON est.id = e.id_estados INNER JOIN grupotributacao g  ON g.id_estado = est.id AND g.id_ncm = p.id_ncm AND g.id_cest = p.id_cest AND g.id_cfop = p.id_cfop AND g.id_cst = p.id_cst AND g.origem = p.origem_produto AND g.genero = p.trib_genero AND g.icms_saida_aliquota = p.trib_icmsaliqsaida AND g.icms_saida_aliquota_red_base_calc = p.trib_icmsaliqredbasecalcsaida AND g.icms_fcp_aliquota = p.trib_icmsfcpaliq AND g.pis_saida = p.trib_pissaida AND g.pis_saida_aliquota = p.trib_pisaliqsaida AND g.cofins_saida = p.trib_cofinssaida AND g.cofins_saida_aliquota = p.trib_cofinsaliqsaida AND g.ipi_cst = p.trib_ipisaida AND g.ipi_aliquota = p.trib_ipialiqsaida AND IFNULL(g.icms_codigo_beneficio_fiscal,'') = IFNULL(t.icms_codigo_beneficio_fiscal,'') SET p.id_grupotributacao = g.id WHERE p.ativo = 1;";
        try (PreparedStatement pstm = this.conn.prepareStatement(sql);){
            TelaInicial.getLog("Produto -> grupo: " + pstm.executeUpdate());
        }
        try (PreparedStatement chk = this.conn.prepareStatement("SELECT COUNT(*) as sem_grupo FROM produto WHERE ativo=1 AND (id_grupotributacao IS NULL OR id_grupotributacao=0);")) {
            ResultSet rs = chk.executeQuery();
            if (rs.next()) {
                TelaInicial.getLog("Produtos sem grupo: " + rs.getInt("sem_grupo"));
            }
            rs.close();
        }
    }

    private void recriarIbsCbs() throws SQLException {
        TelaInicial.progressBarDescricao.setValue(95);
        TelaInicial.progressBarDescricao.setString("Recriando IBS/CBS");
        try (PreparedStatement del = this.conn.prepareStatement("DELETE FROM grupotributacaocclasstrib;");){
            del.executeUpdate();
        }
        try (PreparedStatement ai = this.conn.prepareStatement("ALTER TABLE grupotributacaocclasstrib AUTO_INCREMENT = 1;")) {
            ai.executeUpdate();
        }
        String sql = "INSERT INTO grupotributacaocclasstrib(id_grupotributacao, id_naturezaoperacao, id_ncm, id_cclasstrib, id_cclasstribcst, cclasstrib, cbs_aliquota, cbs_reducao_aliquota, cbs_reducao_bc, cbs_aliquotadiferimento, cbs_amparolegal, ibs_aliquotauf, ibs_aliquotamun, ibs_reducao_aliquota, ibs_aliquotadiferimento, ibs_amparolegal, cbs_aliquotaadremmono, ibs_aliquotaadremmono, cbs_aliquotaadremmonoret, ibs_aliquotaadremmonoret, id_cclasstribanexo, ativo) SELECT p.id_grupotributacao, 7, p.id_ncm, c.id as id_cclasstrib, ccst.id as id_cclasstribcst, t.cclasstrib, MAX(t.cbs_aliquota), c.predcbs, MAX(t.cbs_reducao_bc), 0.0000, c.cclasstrib_nome, MAX(t.ibs_aliquotauf), MAX(t.ibs_aliquotamun), MAX(t.ibs_reducao_aliquota), MAX(t.ibs_aliquotadiferimento), c.cclasstrib_descricao, 0.0000,0.0000,0.0000,0.0000, ca.id as id_cclasstribanexo, 1 FROM produto p INNER JOIN tributacaotemp t ON t.id_produto = p.id LEFT JOIN cclasstrib c ON t.cclasstrib = c.cclasstrib LEFT JOIN cclasstribanexo ca ON ca.id_cclasstrib = c.id AND ca.ncm = t.ncm LEFT JOIN cclasstribcst ccst ON ccst.cst = IFNULL(NULLIF(TRIM(t.cclasstrib_cst), ''), c.cst) WHERE LENGTH(t.cclasstrib) > 1 AND c.id IS NOT NULL GROUP BY t.cclasstrib, p.id_grupotributacao;";
        try (PreparedStatement pstm = this.conn.prepareStatement(sql);){
            TelaInicial.getLog("IBS/CBS inseridos: " + pstm.executeUpdate());
        }
    }

    private void realizarBackupAntesDoProcesso() throws Exception {
        File jarDir = new File(ProdutoDao.class.getProtectionDomain().getCodeSource().getLocation().toURI()).getParentFile();
        String pasta = jarDir.getAbsolutePath() + File.separator;
        String dataHora = DataHora.getDataHoraAtual().replace("/", "-").replace(":", "-").replace(" ", "_");
        String arquivo = pasta + "BKP_antes_importacao_" + dataHora + ".sql";
        String host = GenericMysqlDAO.ip;
        String user = GenericMysqlDAO.usuario;
        String pass = GenericMysqlDAO.senha;
        String db = GenericMysqlDAO.dataBase;
        String tabelas = " produto grupotributacao grupotributacaocclasstrib tributacaotemp ";
        String comando = "mysqldump --host=\"" + host + "\" --user=\"" + user + "\" --password=\"" + pass + "\" --single-transaction --skip-lock-tables " + db + " " + tabelas + " > \"" + arquivo + "\"";
        TelaInicial.progressBarDescricao.setString("Realizando backup...");
        TelaInicial.progressBarDescricao.setValue(5);
        TelaInicial.progressBarValor.setValue(5);
        ProcessBuilder pb = new ProcessBuilder("cmd.exe", "/c", comando);
        pb.redirectErrorStream(true);
        Process p = pb.start();
        BufferedReader br = new BufferedReader(new InputStreamReader(p.getInputStream()));
        while (br.readLine() != null) {
        }
        int exit = p.waitFor();
        if (exit != 0) {
            throw new RuntimeException("Falha ao criar backup (mysqldump retornou " + exit + ")");
        }
        TelaInicial.getLog("\n**** BACKUP ****\nCaminho: " + arquivo + "\n");
        TelaInicial.progressBarDescricao.setString("Backup conclu\u00eddo");
        TelaInicial.progressBarDescricao.setValue(8);
        TelaInicial.progressBarValor.setValue(8);
    }
}

