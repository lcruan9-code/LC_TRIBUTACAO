package lc_tributacao.controller.service;

import java.io.IOException;
import java.sql.Connection;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import lc_tributacao.controller.conexao.GenericMysqlDAO;
import lc_tributacao.view.TelaInicial;

public class BancoDadosService {
    private Connection conn = null;
    private final String dataHoraBKP;

    public BancoDadosService(Connection conn, boolean podeDeletarTabelaTemp, String dataHoraBKP) throws SQLException, IOException, InterruptedException {
        this.conn = conn;
        this.dataHoraBKP = dataHoraBKP;
        if (podeDeletarTabelaTemp) {
            this.deletarTabelaTributacaoTemp();
            this.criarTabelaTributacaoTemp();
            this.backupTabelasProdutosEGrupoTributacaoBancoPrincipal();
        }
    }

    private void criarTabelaTributacaoTemp() throws SQLException {
        try (PreparedStatement pstm = this.conn.prepareStatement("CREATE TABLE `tributacaoTemp` (  `id_produto` INTEGER(11),  `barras` VARCHAR(30),  `nome` VARCHAR(255),  `cfop` VARCHAR(6),  `cst` VARCHAR(5),  `icms_aliq` DOUBLE(12,4),  `icms_aliq_red_bc` DOUBLE(12,4),  `icms_fcp_aliq` DOUBLE(12,4),  `icms_st_aliq` DOUBLE(12,4),  `ncm` VARCHAR(12),  `cclasstrib` VARCHAR(7),  `cclasstrib_cst` VARCHAR(10),  `cest` VARCHAR(10),  `pis` VARCHAR(2),  `pis_aliq` DOUBLE(12,4),  `cofins` VARCHAR(2),  `cofins_aliq` DOUBLE(12,4),  `ipi` VARCHAR(2),  `ipi_aliq` DOUBLE(12,4),  `origem` VARCHAR(5),  `icms_obs_fiscal` LONGTEXT,  `genero` VARCHAR(5),  `icms_codigo_beneficio_fiscal` VARCHAR(10),  `cbs_aliquota` DOUBLE(12,4),  `cbs_reducao_bc` DOUBLE(12,4),  `ibs_aliquotauf` DOUBLE(12,4),  `ibs_aliquotamun` DOUBLE(12,4),  `ibs_reducao_aliquota` DOUBLE(12,4),  `ibs_aliquotadiferimento` DOUBLE(12,4),  `data_hora` DATETIME,   PRIMARY KEY (`id_produto`)) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_general_ci;");){
            pstm.executeUpdate();
        }
        this.igualarTextoAoDoLc("ncm", 12, "ncm", "codigo");
        this.igualarTextoAoDoLc("cest", 10, "cest", "cest");
    }

    /**
     * Deixa a coluna da temp com o mesmo charset/collation da coluna do LC com que ela e cruzada.
     * Diferentes (utf8mb4 x latin1), o MySQL ignora o indice e varre a tabela inteira por produto.
     */
    private void igualarTextoAoDoLc(String coluna, int tamanho, String tabelaLc, String colunaLc) throws SQLException {
        String texto = null;
        try (PreparedStatement pstm = this.conn.prepareStatement("SELECT character_set_name, collation_name FROM information_schema.columns WHERE table_schema = DATABASE() AND table_name = ? AND column_name = ?");){
            pstm.setString(1, tabelaLc);
            pstm.setString(2, colunaLc);
            try (ResultSet rs = pstm.executeQuery();){
                if (rs.next() && rs.getString(1) != null) {
                    texto = " CHARACTER SET " + rs.getString(1) + " COLLATE " + rs.getString(2);
                }
            }
        }
        if (texto == null) {
            return;
        }
        try (PreparedStatement pstm = this.conn.prepareStatement("ALTER TABLE `tributacaoTemp` MODIFY `" + coluna + "` VARCHAR(" + tamanho + ")" + texto + ";");){
            pstm.executeUpdate();
        }
    }

    private void backupTabelasProdutosEGrupoTributacaoBancoPrincipal() throws IOException, InterruptedException {
        String comando = String.format("mysqldump --host=" + GenericMysqlDAO.ip + " --user=" + GenericMysqlDAO.usuario + " --password=" + GenericMysqlDAO.senha + " " + GenericMysqlDAO.dataBase + " produto grupotributacao > BKPprodutoEgrupotributacao" + this.dataHoraBKP + ".sql", new Object[0]);
        ProcessBuilder processBuilder = new ProcessBuilder("cmd.exe", "/c", comando);
        processBuilder.redirectErrorStream(true);
        Process process = processBuilder.start();
        int exitCode = process.waitFor();
        if (exitCode == 0) {
            System.out.println("Backup criado com sucesso.");
        } else {
            TelaInicial.getLog("**** Erro ao criar o backup ****");
        }
    }

    private void deletarTabelaTributacaoTemp() throws SQLException {
        try (PreparedStatement pstm = this.conn.prepareStatement("DROP TABLE IF EXISTS `tributacaoTemp`;");){
            pstm.executeUpdate();
        }
    }
}

