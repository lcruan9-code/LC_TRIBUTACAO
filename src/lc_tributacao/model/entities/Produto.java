package lc_tributacao.model.entities;

public class Produto {
    private Integer idProduto;
    private String barras;
    private String nome;
    private String cfop;
    private String cst;
    private Double icmsAliq;
    private Double icmsAliqRedBc;
    private Double icmsFcpAliq;
    private Double icmsStAliq;
    private String ncm;
    private String cclasstrib;
    private String cclasstribCst;
    private String cest;
    private String pis;
    private Double pisAliq;
    private String cofins;
    private Double cofinsAliq;
    private String ipi;
    private Double ipiAliq;
    private String origem;
    private String icmsObsFiscal;
    private String genero;
    private String icmsCodigoBeneficioFiscal;
    private String saneado;
    private Double cbsAliquota;
    private Double cbsReducaoBc;
    private Double ibsAliquotauf;
    private Double ibsAliquotamun;
    private Double ibsReducaoAliquota;
    private Double ibsAliquotadiferimento;
    private Integer ativo;

    public Integer getIdProduto() {
        return this.idProduto;
    }

    public void setIdProduto(Integer idProduto) {
        this.idProduto = idProduto;
    }

    public String getBarras() {
        return this.barras;
    }

    public void setBarras(String barras) {
        this.barras = barras;
    }

    public String getNome() {
        return this.nome;
    }

    public void setNome(String nome) {
        this.nome = nome;
    }

    public String getCfop() {
        return this.cfop;
    }

    public void setCfop(String cfop) {
        this.cfop = cfop;
    }

    public String getCst() {
        return this.cst;
    }

    public void setCst(String cst) {
        this.cst = cst;
    }

    public Double getIcmsAliq() {
        return this.icmsAliq;
    }

    public void setIcmsAliq(Double icmsAliq) {
        this.icmsAliq = icmsAliq;
    }

    public Double getIcmsAliqRedBc() {
        return this.icmsAliqRedBc;
    }

    public void setIcmsAliqRedBc(Double icmsAliqRedBc) {
        this.icmsAliqRedBc = icmsAliqRedBc;
    }

    public Double getIcmsFcpAliq() {
        return this.icmsFcpAliq;
    }

    public void setIcmsFcpAliq(Double icmsFcpAliq) {
        this.icmsFcpAliq = icmsFcpAliq;
    }

    public Double getIcmsStAliq() {
        return this.icmsStAliq;
    }

    public void setIcmsStAliq(Double icmsStAliq) {
        this.icmsStAliq = icmsStAliq;
    }

    public String getNcm() {
        return this.ncm;
    }

    public void setNcm(String ncm) {
        this.ncm = ncm;
    }

    public String getCclasstrib() {
        return this.cclasstrib;
    }

    public void setCclasstrib(String cclasstrib) {
        this.cclasstrib = cclasstrib;
    }

    public String getCclasstribCst() {
        return this.cclasstribCst;
    }

    public void setCclasstribCst(String cclasstribCst) {
        this.cclasstribCst = cclasstribCst;
    }

    public String getCest() {
        return this.cest;
    }

    public void setCest(String cest) {
        this.cest = cest;
    }

    public String getPis() {
        return this.pis;
    }

    public void setPis(String pis) {
        this.pis = pis;
    }

    public Double getPisAliq() {
        return this.pisAliq;
    }

    public void setPisAliq(Double pisAliq) {
        this.pisAliq = pisAliq;
    }

    public String getCofins() {
        return this.cofins;
    }

    public void setCofins(String cofins) {
        this.cofins = cofins;
    }

    public Double getCofinsAliq() {
        return this.cofinsAliq;
    }

    public void setCofinsAliq(Double cofinsAliq) {
        this.cofinsAliq = cofinsAliq;
    }

    public String getIpi() {
        return this.ipi;
    }

    public void setIpi(String ipi) {
        this.ipi = ipi;
    }

    public Double getIpiAliq() {
        return this.ipiAliq;
    }

    public void setIpiAliq(Double ipiAliq) {
        this.ipiAliq = ipiAliq;
    }

    public String getOrigem() {
        return this.origem;
    }

    public void setOrigem(String origem) {
        this.origem = origem;
    }

    public String getIcmsObsFiscal() {
        return this.icmsObsFiscal;
    }

    public void setIcmsObsFiscal(String icmsObsFiscal) {
        this.icmsObsFiscal = icmsObsFiscal;
    }

    public String getGenero() {
        return this.genero;
    }

    public void setGenero(String genero) {
        this.genero = genero;
    }

    public String getIcmsCodigoBeneficioFiscal() {
        return this.icmsCodigoBeneficioFiscal;
    }

    public void setIcmsCodigoBeneficioFiscal(String icmsCodigoBeneficioFiscal) {
        this.icmsCodigoBeneficioFiscal = icmsCodigoBeneficioFiscal;
    }

    public String getSaneado() {
        return this.saneado;
    }

    public void setSaneado(String saneado) {
        this.saneado = saneado;
    }

    public Double getCbsAliquota() { return this.cbsAliquota; }
    public void setCbsAliquota(Double cbsAliquota) { this.cbsAliquota = cbsAliquota; }

    public Double getCbsReducaoBc() { return this.cbsReducaoBc; }
    public void setCbsReducaoBc(Double cbsReducaoBc) { this.cbsReducaoBc = cbsReducaoBc; }

    public Double getIbsAliquotauf() { return this.ibsAliquotauf; }
    public void setIbsAliquotauf(Double ibsAliquotauf) { this.ibsAliquotauf = ibsAliquotauf; }

    public Double getIbsAliquotamun() { return this.ibsAliquotamun; }
    public void setIbsAliquotamun(Double ibsAliquotamun) { this.ibsAliquotamun = ibsAliquotamun; }

    public Double getIbsReducaoAliquota() { return this.ibsReducaoAliquota; }
    public void setIbsReducaoAliquota(Double ibsReducaoAliquota) { this.ibsReducaoAliquota = ibsReducaoAliquota; }

    public Double getIbsAliquotadiferimento() { return this.ibsAliquotadiferimento; }
    public void setIbsAliquotadiferimento(Double ibsAliquotadiferimento) { this.ibsAliquotadiferimento = ibsAliquotadiferimento; }

    public Integer getAtivo() { return this.ativo; }
    public void setAtivo(Integer ativo) { this.ativo = ativo; }

    public String toString() {
        return this.idProduto + " " + this.barras + " " + this.nome + " " + this.cfop + " " + this.cst + " " + this.ncm + " " + this.cest + " " + this.icmsCodigoBeneficioFiscal;
    }
}

