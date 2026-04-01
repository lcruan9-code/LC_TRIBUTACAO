package lc_tributacao.view;

import java.awt.Color;
import java.awt.Dimension;
import java.awt.EventQueue;
import java.awt.Font;
import java.awt.event.ActionEvent;
import java.awt.event.ActionListener;
import java.io.File;
import java.io.IOException;
import java.sql.Connection;
import java.sql.SQLException;
import java.util.List;
import java.util.logging.Level;
import java.util.logging.Logger;
import javax.swing.GroupLayout;
import javax.swing.ImageIcon;
import javax.swing.JButton;
import javax.swing.JFileChooser;
import javax.swing.JFrame;
import javax.swing.JLabel;
import javax.swing.JOptionPane;
import javax.swing.JPanel;
import javax.swing.JProgressBar;
import javax.swing.JScrollPane;
import javax.swing.JTextArea;
import javax.swing.LayoutStyle;
import javax.swing.UIManager;
import javax.swing.UnsupportedLookAndFeelException;
import javax.swing.filechooser.FileNameExtensionFilter;
import lc_tributacao.controller.conexao.GenericMysqlDAO;
import lc_tributacao.controller.service.BancoDadosService;
import lc_tributacao.controller.service.ProdutoExportExcelService;
import lc_tributacao.controller.service.ProdutoImportExcelService;
import lc_tributacao.model.dao.CestDao;
import lc_tributacao.model.dao.EmpresaDao;
import lc_tributacao.model.dao.GrupoTributacaoDao;
import lc_tributacao.model.dao.NcmDao;
import lc_tributacao.model.dao.ProdutoDao;
import lc_tributacao.model.entities.Cest;
import lc_tributacao.model.entities.Empresa;
import lc_tributacao.model.entities.GrupoTributacao;
import lc_tributacao.model.entities.Ncm;
import lc_tributacao.model.entities.Produto;
import lc_tributacao.util.DataHora;
import lc_tributacao.util.Versao;

public class TelaInicial
extends JFrame {
    private String filePath = "";
    private final Connection conn = new GenericMysqlDAO().getConnection();
    private JButton btnExportar;
    private JButton btnImportar;
    private JLabel jLabel2;
    private JLabel jLabel3;
    private JLabel jLabel4;
    private JLabel jLabel5;
    private JLabel jLabel6;
    private JPanel jPanel1;
    private JPanel jPanel2;
    private JScrollPane jScrollPane1;
    private JLabel lblCaminhoArq;
    public static JLabel lblImg;
    public static JProgressBar progressBarDescricao;
    public static JProgressBar progressBarValor;
    private static JTextArea txtLogError;

    public TelaInicial() throws Exception {
        this.initComponents();
        this.lblCaminhoArq.setText(" Ex: Documentos\\AJUSTE - TRIBUTARIO.xls");
        this.lblCaminhoArq.setForeground(Color.GRAY);
    }

    private void initComponents() {
        this.jPanel1 = new JPanel();
        lblImg = new JLabel();
        this.jLabel2 = new JLabel();
        this.jPanel2 = new JPanel();
        this.lblCaminhoArq = new JLabel();
        this.jLabel3 = new JLabel();
        this.jScrollPane1 = new JScrollPane();
        txtLogError = new JTextArea();
        this.jLabel4 = new JLabel();
        this.btnImportar = new JButton();
        this.jLabel5 = new JLabel();
        this.btnExportar = new JButton();
        progressBarValor = new JProgressBar();
        progressBarDescricao = new JProgressBar();
        this.jLabel6 = new JLabel();
        this.setDefaultCloseOperation(3);
        this.setTitle(Versao.getVersaoPrograma());
        this.setResizable(false);
        this.jPanel1.setBackground(new Color(102, 102, 102));
        lblImg.setHorizontalAlignment(2);
        lblImg.setIcon(new ImageIcon(this.getClass().getResource("/lc_tributacao/imagem/novaLogoLC.png")));
        GroupLayout jPanel1Layout = new GroupLayout(this.jPanel1);
        this.jPanel1.setLayout(jPanel1Layout);
        jPanel1Layout.setHorizontalGroup(jPanel1Layout.createParallelGroup(GroupLayout.Alignment.LEADING).addGroup(GroupLayout.Alignment.TRAILING, jPanel1Layout.createSequentialGroup().addContainerGap().addComponent(lblImg, -1, -1, Short.MAX_VALUE)));
        jPanel1Layout.setVerticalGroup(jPanel1Layout.createParallelGroup(GroupLayout.Alignment.LEADING).addComponent(lblImg, -1, 65, Short.MAX_VALUE));
        this.jLabel2.setFont(new Font("Dialog", 0, 14));
        this.jLabel2.setHorizontalAlignment(2);
        this.jLabel2.setText("Local do arquivo:");
        this.jPanel2.setBackground(new Color(255, 255, 0));
        this.lblCaminhoArq.setFont(new Font("Dialog", 1, 13));
        GroupLayout jPanel2Layout = new GroupLayout(this.jPanel2);
        this.jPanel2.setLayout(jPanel2Layout);
        jPanel2Layout.setHorizontalGroup(jPanel2Layout.createParallelGroup(GroupLayout.Alignment.LEADING).addComponent(this.lblCaminhoArq, -2, 922, -2));
        jPanel2Layout.setVerticalGroup(jPanel2Layout.createParallelGroup(GroupLayout.Alignment.LEADING).addComponent(this.lblCaminhoArq, -2, 29, -2));
        this.jLabel3.setFont(new Font("Dialog", 3, 9));
        this.jLabel3.setHorizontalAlignment(2);
        this.jLabel3.setText("ID_PRODUTO / BARRAS / NOME / CFOP / CST / ICMS_ALIQ / ICMS_ALIQ_RED_BC / ICMS_FCP / ICMS_ST / NCM / CCLASTRIB / CEST / PIS / PIS_ALIQ / COFINS / COFINS_ALIQ / IPI / IPI_ALIQ / ");
        txtLogError.setColumns(20);
        txtLogError.setRows(5);
        txtLogError.setEnabled(false);
        this.jScrollPane1.setViewportView(txtLogError);
        this.jLabel4.setFont(new Font("Dialog", 0, 14));
        this.jLabel4.setHorizontalAlignment(2);
        this.jLabel4.setText("Log:");
        this.btnImportar.setFont(new Font("Dialog", 0, 14));
        this.btnImportar.setIcon(new ImageIcon(this.getClass().getResource("/lc_tributacao/imagem/check.png")));
        this.btnImportar.setText("Importar");
        this.btnImportar.addActionListener(new ActionListener(){

            @Override
            public void actionPerformed(ActionEvent evt) {
                TelaInicial.this.btnImportarActionPerformed(evt);
            }
        });
        this.jLabel5.setFont(new Font("Dialog", 3, 10));
        this.jLabel5.setForeground(new Color(255, 51, 51));
        this.jLabel5.setHorizontalAlignment(4);
        this.jLabel5.setText("Ordem de Colunas:");
        this.btnExportar.setFont(new Font("Dialog", 0, 14));
        this.btnExportar.setIcon(new ImageIcon(this.getClass().getResource("/lc_tributacao/imagem/exportar.png")));
        this.btnExportar.setText("Exportar");
        this.btnExportar.addActionListener(new ActionListener(){

            @Override
            public void actionPerformed(ActionEvent evt) {
                TelaInicial.this.btnExportarActionPerformed(evt);
            }
        });
        progressBarValor.setStringPainted(true);
        progressBarDescricao.setStringPainted(true);
        this.jLabel6.setFont(new Font("Dialog", 3, 9));
        this.jLabel6.setHorizontalAlignment(2);
        this.jLabel6.setText("ORIGEM / ICMS_OBS_FISCAL / GENERO ");
        GroupLayout layout = new GroupLayout(this.getContentPane());
        this.getContentPane().setLayout(layout);
        layout.setHorizontalGroup(layout.createParallelGroup(GroupLayout.Alignment.LEADING).addComponent(this.jPanel1, -1, -1, Short.MAX_VALUE).addGroup(layout.createSequentialGroup().addContainerGap().addGroup(layout.createParallelGroup(GroupLayout.Alignment.LEADING).addComponent(this.jLabel4, GroupLayout.Alignment.TRAILING, -1, -1, Short.MAX_VALUE).addGroup(GroupLayout.Alignment.TRAILING, layout.createSequentialGroup().addComponent(this.btnExportar, -2, 166, -2).addPreferredGap(LayoutStyle.ComponentPlacement.RELATED, -1, Short.MAX_VALUE).addComponent(this.btnImportar, -2, 120, -2)).addComponent(this.jLabel2, -1, -1, Short.MAX_VALUE).addComponent(this.jScrollPane1).addComponent(progressBarValor, -1, -1, Short.MAX_VALUE).addComponent(progressBarDescricao, -1, -1, Short.MAX_VALUE).addGroup(layout.createSequentialGroup().addGroup(layout.createParallelGroup(GroupLayout.Alignment.LEADING).addComponent(this.jPanel2, -2, -1, -2).addComponent(this.jLabel5).addComponent(this.jLabel3).addComponent(this.jLabel6)).addGap(0, 0, Short.MAX_VALUE))).addContainerGap()));
        layout.setVerticalGroup(layout.createParallelGroup(GroupLayout.Alignment.LEADING).addGroup(layout.createSequentialGroup().addComponent(this.jPanel1, -2, -1, -2).addPreferredGap(LayoutStyle.ComponentPlacement.UNRELATED).addComponent(this.jLabel2, -2, 22, -2).addPreferredGap(LayoutStyle.ComponentPlacement.RELATED).addComponent(this.jPanel2, -2, -1, -2).addGap(13, 13, 13).addComponent(this.jLabel4).addPreferredGap(LayoutStyle.ComponentPlacement.RELATED).addComponent(this.jScrollPane1, -2, 323, -2).addGap(20, 20, 20).addComponent(progressBarDescricao, -2, 25, -2).addGap(18, 18, 18).addComponent(progressBarValor, -2, 25, -2).addGap(18, 18, 18).addGroup(layout.createParallelGroup(GroupLayout.Alignment.LEADING).addComponent(this.btnImportar, -2, 30, -2).addComponent(this.btnExportar, -2, 30, -2)).addPreferredGap(LayoutStyle.ComponentPlacement.RELATED, -1, Short.MAX_VALUE).addComponent(this.jLabel5).addPreferredGap(LayoutStyle.ComponentPlacement.RELATED).addComponent(this.jLabel3, -2, 10, -2).addGap(2, 2, 2).addComponent(this.jLabel6, -2, 10, -2).addContainerGap()));
        this.setSize(new Dimension(952, 728));
        this.setLocationRelativeTo(null);
    }

    private void btnImportarActionPerformed(ActionEvent evt) {
        String dataHoraBKP = DataHora.getDataHoraAtualFormatoBackup();
        if (this.chamarTelaImportar()) {
            this.criarTabelaTemp(dataHoraBKP);
            this.importarProdutosDoExcel();
        }
    }

    private void btnExportarActionPerformed(ActionEvent evt) {
        if (this.chamarTelaExportar()) {
            this.exportarProdutosParaXls();
        } else {
            JOptionPane.showMessageDialog(null, "<html><b>Aten\u00e7\u00e3o</b>...<br>Selecione um caminho para Exportar!</html>", "Aten\u00e7\u00e3o", 2);
        }
    }

    private boolean chamarTelaImportar() {
        JFileChooser fileChooser = new JFileChooser();
        fileChooser.setFileFilter(new FileNameExtensionFilter("Arquivos Excel", "xls"));
        int returnValue = fileChooser.showOpenDialog(null);
        if (returnValue == 0) {
            File selectedFile = fileChooser.getSelectedFile();
            this.filePath = selectedFile.getAbsolutePath();
            this.lblCaminhoArq.setText(" " + this.filePath);
            this.lblCaminhoArq.setForeground(Color.GRAY);
            System.out.println("Arquivo Excel selecionado: " + this.filePath);
            return true;
        }
        System.out.println("Nenhum arquivo selecionado.");
        return false;
    }

    private boolean chamarTelaExportar() {
        JFileChooser fileChooser = new JFileChooser();
        fileChooser.setFileSelectionMode(1);
        int returnValue = fileChooser.showOpenDialog(null);
        if (returnValue == 0) {
            File selectedFile = fileChooser.getSelectedFile();
            this.filePath = selectedFile.getAbsolutePath();
            this.lblCaminhoArq.setText(" " + this.filePath + "\\CLASSIFICAO DE TRIBUTOS.xls");
            this.lblCaminhoArq.setForeground(Color.GRAY);
            System.out.println("Pasta de exporta\u00e7\u00e3o selecionada: " + this.filePath);
            return true;
        }
        System.out.println("Nenhuma pasta selecionada.");
        return false;
    }

    private void importarProdutosDoExcel() {
        if (!this.filePath.isEmpty()) {
            try {
                ProdutoDao prodDao = new ProdutoDao(this.conn);
                ProdutoImportExcelService prodServic = new ProdutoImportExcelService(this.filePath);
                List<Produto> listaDeProdutos = prodServic.getProdutosDoArquivoExcel();
                prodDao.iniciarProcesso(listaDeProdutos);
            }
            catch (Exception e) {
                TelaInicial.getLog("\n**** ATEN\u00c7\u00c3O ****\nErro ao importar/atualizar: " + e.getMessage());
                e.printStackTrace();
            }
        }
    }

    private void exportarProdutosParaXls() {
        try {
            ProdutoExportExcelService prodExportService = new ProdutoExportExcelService(this.conn);
            prodExportService.gerarProdutosXls(this.filePath);
        }
        catch (SQLException e) {
            TelaInicial.getLog("\n**** ATEN\u00c7\u00c3O ****\n Erro na Query de consulta: " + e.getMessage());
            e.printStackTrace();
        }
        catch (IOException e) {
            TelaInicial.getLog("\n**** ATEN\u00c7\u00c3O ****\nErro ao gerar planilha CLASSIFICAO DE TRIBUTOS.xls: " + e.getMessage());
            e.printStackTrace();
        }
        catch (Exception e) {
            TelaInicial.getLog("\n**** ATEN\u00c7\u00c3O ****\nErro inesperado: " + e.getMessage());
            e.printStackTrace();
        }
    }

    private List<GrupoTributacao> obterGruposTributacaoComBaseNosProdutosDaEmpresa(List<Produto> listaDeProdutos) throws SQLException {
        int idEmpresa = 1;
        Empresa empresa = new EmpresaDao(this.conn).getEmpresa(idEmpresa);
        return new GrupoTributacaoDao(this.conn).obterGruposTributacaoComBaseNaLocalidadeDaEmpresa(listaDeProdutos, empresa);
    }

    private List<Cest> obterCestComBaseNosProdutos(List<Produto> listaDeProdutos) throws SQLException {
        return new CestDao(this.conn).obterCestsComBaseNosProdutos(listaDeProdutos);
    }

    private List<Ncm> obterNcmComBaseNosProdutos(List<Produto> listaDeProdutos) throws SQLException {
        return new NcmDao(this.conn).obterCestsComBaseNosProdutos(listaDeProdutos);
    }

    private void criarTabelaTemp(String dataHora) {
        boolean deletarTabelaTemp = true;
        try {
            new BancoDadosService(this.conn, deletarTabelaTemp, dataHora);
        }
        catch (SQLException e) {
            TelaInicial.getLog("\n**** ATEN\u00c7\u00c3O ****\nErro ao criar tabela temporaria dos produtos: " + e.getMessage());
            e.printStackTrace();
        }
        catch (IOException e) {
            TelaInicial.getLog("\n**** ATEN\u00c7\u00c3O ****\nErro no arquivo de backup 'dump.sql': " + e.getMessage());
            e.printStackTrace();
        }
        catch (InterruptedException e) {
            TelaInicial.getLog("\n**** ATEN\u00c7\u00c3O ****\nA\u00e7\u00e3o interrompida inesperadamente: " + e.getMessage());
            e.printStackTrace();
        }
        catch (Exception e) {
            TelaInicial.getLog("\n**** ATEN\u00c7\u00c3O ****\nErro inesperado: " + e.getMessage());
            e.printStackTrace();
        }
    }

    public static void getLog(String texto) {
        txtLogError.setText(txtLogError.getText() + texto + "\n");
    }

    public static void main(String[] args) {
        try {
            for (UIManager.LookAndFeelInfo info : UIManager.getInstalledLookAndFeels()) {
                if (!"Windows".equals(info.getName())) continue;
                UIManager.setLookAndFeel(info.getClassName());
                break;
            }
        }
        catch (ClassNotFoundException | IllegalAccessException | InstantiationException | UnsupportedLookAndFeelException ex) {
            Logger.getLogger(TelaInicial.class.getName()).log(Level.SEVERE, null, ex);
        }
        EventQueue.invokeLater(() -> {
            try {
                new TelaInicial().setVisible(true);
            }
            catch (Exception ex) {
                Logger.getLogger(TelaInicial.class.getName()).log(Level.SEVERE, null, ex);
            }
        });
    }
}

