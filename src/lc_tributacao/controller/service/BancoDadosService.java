package lc_tributacao.controller.service;

import java.io.IOException;
import java.sql.Connection;
import java.sql.PreparedStatement;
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
        try (PreparedStatement pstm = this.conn.prepareStatement("CREATE TABLE `tributacaoTemp` (  `id_produto` INTEGER(11),  `barras` VARCHAR(30),  `nome` VARCHAR(180),  `cfop` VARCHAR(6),  `cst` VARCHAR(5),  `icms_aliq` DOUBLE(12,4),  `icms_aliq_red_bc` DOUBLE(12,4),  `icms_fcp_aliq` DOUBLE(12,4),  `icms_st_aliq` DOUBLE(12,4),  `ncm` VARCHAR(12),  `cclasstrib` VARCHAR(7),  `cest` VARCHAR(10),  `pis` VARCHAR(3),  `pis_aliq` DOUBLE(12,4),  `cofins` VARCHAR(3),  `cofins_aliq` DOUBLE(12,4),  `ipi` VARCHAR(3),  `ipi_aliq` DOUBLE(12,4),  `origem` VARCHAR(5),  `icms_obs_fiscal` LONGTEXT,  `genero` VARCHAR(5),  `data_hora` DATETIME,   PRIMARY KEY (`id_produto`)) ENGINE=InnoDB;");){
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

