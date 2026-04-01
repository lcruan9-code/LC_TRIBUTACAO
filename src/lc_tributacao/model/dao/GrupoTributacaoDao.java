package lc_tributacao.model.dao;

import java.sql.Connection;
import java.sql.PreparedStatement;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.TreeMap;
import lc_tributacao.model.entities.Empresa;
import lc_tributacao.model.entities.GrupoTributacao;
import lc_tributacao.model.entities.Produto;

public class GrupoTributacaoDao {
    private Connection conn = null;
    private TreeMap<String, Integer> mapaCst;
    private TreeMap<String, Integer> mapaCfop;
    private TreeMap<String, String> mapaGrupoTributacao;

    public GrupoTributacaoDao(Connection conn) {
        this.conn = conn;
    }

    public List<GrupoTributacao> obterGruposTributacaoComBaseNaLocalidadeDaEmpresa(List<Produto> listasDeProdutos, Empresa empresa) throws SQLException {
        return this.criarGruposTributacaoPorLocalidadeEmpresa(listasDeProdutos, empresa);
    }

    private List<GrupoTributacao> criarGruposTributacaoPorLocalidadeEmpresa(List<Produto> listaDeProdutos, Empresa empresa) throws SQLException {
        ArrayList<GrupoTributacao> listaGruposTributacao = new ArrayList<GrupoTributacao>();
        HashMap<GrupoTributacao, GrupoTributacao> grupoMap = new HashMap<GrupoTributacao, GrupoTributacao>();
        this.mapaCst = this.getMapaCst();
        this.mapaCfop = this.getMapaCfop();
        this.mapaGrupoTributacao = this.getMapaGrupoTributacao();
        for (Produto produto : listaDeProdutos) {
            String beneficio;
            GrupoTributacao grupoChave = new GrupoTributacao();
            grupoChave.setIdCst(this.mapaCst.get(produto.getCst()));
            grupoChave.setIdCfop(this.mapaCfop.get(produto.getCfop()));
            grupoChave.setPisSaida(produto.getPis());
            grupoChave.setCofinsSaida(produto.getCofins());
            grupoChave.setOrigem(produto.getOrigem());
            grupoChave.setIcmsCodigoBeneficioFiscal(produto.getIcmsCodigoBeneficioFiscal());
            if (grupoMap.containsKey(grupoChave)) continue;
            String string = beneficio = produto.getIcmsCodigoBeneficioFiscal() == null ? "" : produto.getIcmsCodigoBeneficioFiscal();
            String chave = this.mapaCst.get(produto.getCst()).toString() + this.mapaCfop.get(produto.getCfop()).toString() + produto.getPis() + produto.getCofins() + produto.getOrigem() + beneficio;
            if (this.mapaGrupoTributacao.containsKey(chave)) continue;
            GrupoTributacao novoGrupo = this.criarNovoGrupoTributacaoPorLocalidadeEmpresa(produto, empresa);
            listaGruposTributacao.add(novoGrupo);
            grupoMap.put(grupoChave, novoGrupo);
        }
        return listaGruposTributacao;
    }

    private GrupoTributacao criarNovoGrupoTributacaoPorLocalidadeEmpresa(Produto produto, Empresa empresa) throws SQLException {
        GrupoTributacao grupo = new GrupoTributacao();
        this.mapaCst = this.getMapaCst();
        this.mapaCfop = this.getMapaCfop();
        String beneficio = produto.getIcmsCodigoBeneficioFiscal() == null ? "" : produto.getIcmsCodigoBeneficioFiscal();
        grupo.setNome("| CST " + produto.getCst() + "  /  CFOP " + produto.getCfop() + "  /  PIS e COFINS " + produto.getPis() + " * " + produto.getCofins() + "  /  ORIGEM " + produto.getOrigem() + "  /  BENEF\u00cdCIO " + beneficio);
        grupo.setUf(empresa.getEstado());
        grupo.setIdEstado(empresa.getIdEstado());
        grupo.setIdCst(this.mapaCst.get(produto.getCst()));
        grupo.setIdCfop(this.mapaCfop.get(produto.getCfop()));
        grupo.setOrigem(produto.getOrigem());
        grupo.setPisSaida(produto.getPis());
        grupo.setPisSaidaAliquota(produto.getPisAliq());
        grupo.setCofinsSaida(produto.getCofins());
        grupo.setCofinsSaidaAliquota(produto.getCofinsAliq());
        grupo.setIpiCst(produto.getIpi());
        grupo.setIpiAliquota(produto.getIpiAliq());
        grupo.setIcmsSaidaAliquota(produto.getIcmsAliq());
        grupo.setIcmsSaidaAliquotaRedBaseCalc(produto.getIcmsAliqRedBc());
        grupo.setIcmsCodigoBeneficioFiscal(beneficio);
        return grupo;
    }

    private TreeMap<String, Integer> getMapaCst() throws SQLException {
        TreeMap<String, Integer> map = new TreeMap<String, Integer>();
        try (PreparedStatement pstm = this.conn.prepareStatement("select id, codigotributario from cst");
             ResultSet rs = pstm.executeQuery();){
            while (rs.next()) {
                map.put(rs.getString("codigotributario"), rs.getInt("id"));
            }
        }
        return map;
    }

    private TreeMap<String, Integer> getMapaCfop() throws SQLException {
        TreeMap<String, Integer> map = new TreeMap<String, Integer>();
        try (PreparedStatement pstm = this.conn.prepareStatement("select id, codigocfop from cfop");
             ResultSet rs = pstm.executeQuery();){
            while (rs.next()) {
                map.put(rs.getString("codigocfop"), rs.getInt("id"));
            }
        }
        return map;
    }

    private TreeMap<String, String> getMapaGrupoTributacao() throws SQLException {
        TreeMap<String, String> mapaGrupo = new TreeMap<String, String>();
        try (PreparedStatement pstm = this.conn.prepareStatement("SELECT id_cst, id_cfop, pis_saida, cofins_saida, origem, IFNULL(icms_codigo_beneficio_fiscal,'') as icms_codigo_beneficio_fiscal FROM grupotributacao WHERE id > 1;");
             ResultSet rs = pstm.executeQuery();){
            while (rs.next()) {
                String chave = rs.getString("id_cst") + rs.getString("id_cfop") + rs.getString("pis_saida") + rs.getString("cofins_saida") + rs.getString("origem") + rs.getString("icms_codigo_beneficio_fiscal");
                if (mapaGrupo.containsKey(chave)) continue;
                mapaGrupo.put(chave, chave);
            }
        }
        return mapaGrupo;
    }
}

