package lc_tributacao.model.dao;

import java.sql.Connection;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import lc_tributacao.controller.conexao.GenericMysqlDAO;
import lc_tributacao.model.entities.Empresa;
import lc_tributacao.view.TelaInicial;

/**
 *
 * @author Rafael Nunes
 */
public class EmpresaDao {

    private Connection conn = null;

    public EmpresaDao(Connection conn) {
        this.conn = conn;
    }

    public Empresa getEmpresa(int idEmpresa) throws SQLException {
        return getDadosEmpresaSelecionadaNoRedeTxt(idEmpresa);
    }

    /**
     * Empresa do ID_EMPRESA_PADRAO do rede.txt. Serve so para acompanhamento (CNPJ/razao na
     * planilha), entao nunca derruba a extracao: se nao achar, avisa no log e devolve vazia.
     */
    public Empresa getEmpresaPadrao() {
        int id = GenericMysqlDAO.idEmpresaPadrao;
        try {
            Empresa empresa = getEmpresa(id);
            if (empresa != null) {
                return empresa;
            }
            TelaInicial.getLog("Aviso: empresa " + id + " (ID_EMPRESA_PADRAO do rede.txt) não existe na tabela empresa. CNPJ e razão ficarão em branco.");
        } catch (SQLException e) {
            TelaInicial.getLog("Aviso: não foi possível ler CNPJ e razão da empresa " + id + ": " + e.getMessage());
        }
        return new Empresa();
    }

    private Empresa getDadosEmpresaSelecionadaNoRedeTxt(int idEmpresa) throws SQLException {
        ResultSet rs;
        Empresa empresa = null;

        try (PreparedStatement pstm = conn.prepareStatement(""
                + "SELECT id, id_estados, cnpj, razao_social, (SELECT uf FROM estados WHERE id = id_estados)estado FROM empresa WHERE id = ?;")) {

            pstm.setInt(1, idEmpresa);
            rs = pstm.executeQuery();

            while (rs.next()) {
                empresa = new Empresa();
                empresa.setId(rs.getInt("id"));
                empresa.setEstado(rs.getString("estado"));
                empresa.setIdEstado(rs.getInt("id_estados"));
                empresa.setCnpj(rs.getString("cnpj"));
                empresa.setRazaoSocial(rs.getString("razao_social"));
                System.out.println("DADOS EMPRESA: " + empresa);
            }

            rs.close();
        }
        return empresa;
    }
}
