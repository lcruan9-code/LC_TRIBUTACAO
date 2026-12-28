package lc_tributacao.view;

import com.formdev.flatlaf.FlatLightLaf;
import java.awt.BorderLayout;
import java.awt.Color;
import java.io.File;
import java.io.IOException;
import java.sql.Connection;
import java.sql.SQLException;
import java.util.List;
import java.util.logging.Level;
import java.util.logging.Logger;
import javax.swing.JFileChooser;
import javax.swing.JLabel;
import javax.swing.JOptionPane;
import javax.swing.SwingConstants;
import javax.swing.UIManager;
import javax.swing.UnsupportedLookAndFeelException;
import javax.swing.filechooser.FileNameExtensionFilter;
import lc_tributacao.controller.conexao.GenericMysqlDAO;
import lc_tributacao.controller.service.BancoDadosService;
import lc_tributacao.controller.service.ProdutoExportExcelService;
import lc_tributacao.controller.service.ProdutoImportExcelService;
import lc_tributacao.controller.service.RegistroGoogleService;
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

public class TelaInicial extends javax.swing.JFrame {

    private String filePath = "";
    private final Connection conn = new GenericMysqlDAO().getConnection();
    public static PainelEtapas painelEtapas;

    public TelaInicial() throws Exception {
        initComponents();
        this.lblCaminhoArq.setText(" Ex: Documentos\\AJUSTE - TRIBUTARIO.xls");
        this.lblCaminhoArq.setForeground(Color.GRAY);
        
        
        setTitle(lc_tributacao.util.Versao.getVersaoPrograma());
        // Icone da janela / barra de tarefas
        try {
            java.net.URL urlIcone = getClass().getResource("/lc_tributacao/imagem/icone.png");
            if (urlIcone != null) {
                setIconImage(new javax.swing.ImageIcon(urlIcone).getImage());
            }
        } catch (Exception ignoradoIcone) {
        }
        pack();
        setLocationRelativeTo(null);
       
        
        setFont(new java.awt.Font("Segoe UI", 0, 36)); // NOI18N
        
        btnImportar.setOpaque(true);
        btnImportar.setBackground(new java.awt.Color(63, 42, 115));
        btnImportar.setForeground(java.awt.Color.WHITE);
        btnImportar.putClientProperty("JButton.buttonType", "borderless");

        btnExportar.setForeground(new java.awt.Color(63, 42, 115));
        btnExportar.putClientProperty("JButton.buttonType", "borderless");

        // Painel de etapas dentro do container jScrollEtapas (definido no .form / GUI Builder).
        // A grade e desenhada por codigo (dinamica); o container e posicionavel no Design.
        painelEtapas = new PainelEtapas();
        jScrollEtapas.setViewportView(painelEtapas);
        jScrollEtapas.setBorder(javax.swing.BorderFactory.createLineBorder(new java.awt.Color(0xC4, 0xC4, 0xC4)));

        // Garante uso em telas pequenas (ex.: 1024x768): janela redimensionavel,
        // limitada a area util da tela, com rolagem automatica se nao couber.
        ajustarJanelaParaTela();
    }

    /**
     * Torna a janela utilizavel em qualquer resolucao, inclusive 1024x768.
     * - Habilita redimensionamento (o GUI Builder gera setResizable(false)).
     * - Limita o tamanho a area util da tela (desconta a barra de tarefas).
     * - Se o conteudo for maior que a tela, envolve tudo num JScrollPane para
     *   que os botoes continuem acessiveis por rolagem.
     * Feito aqui, fora do initComponents, para nao conflitar com o Design do NetBeans.
     */
    private void ajustarJanelaParaTela() {
        java.awt.Rectangle tela = java.awt.GraphicsEnvironment
                .getLocalGraphicsEnvironment().getMaximumWindowBounds();
        java.awt.Insets molduras = getInsets();
        java.awt.Dimension conteudo = getContentPane().getPreferredSize();
        int larguraJanela = conteudo.width + molduras.left + molduras.right;
        int alturaJanela = conteudo.height + molduras.top + molduras.bottom;

        // Folga inferior para os botoes nao ficarem cortados (cobre o titulo que o getInsets()
        // subestima antes da janela aparecer) + uma margem pequena. Ajustado para a janela
        // terminar logo abaixo dos botoes, sem sobra de espaco vazio.
        final int FOLGA_INFERIOR = 45;
        alturaJanela += FOLGA_INFERIOR;

        if (larguraJanela > tela.width || alturaJanela > tela.height) {
            java.awt.Container atual = getContentPane();
            javax.swing.JScrollPane rolagem = new javax.swing.JScrollPane(atual,
                    javax.swing.ScrollPaneConstants.VERTICAL_SCROLLBAR_AS_NEEDED,
                    javax.swing.ScrollPaneConstants.HORIZONTAL_SCROLLBAR_AS_NEEDED);
            rolagem.getVerticalScrollBar().setUnitIncrement(16);
            rolagem.setBorder(null);
            setContentPane(rolagem);
        }

        setResizable(true);
        setSize(Math.min(larguraJanela, tela.width), Math.min(alturaJanela, tela.height));
        setLocationRelativeTo(null);
    }

    @SuppressWarnings("unchecked")
    // <editor-fold defaultstate="collapsed" desc="Generated Code">//GEN-BEGIN:initComponents
    private void initComponents() {

        jPanel1 = new javax.swing.JPanel();
        lblImg = new javax.swing.JLabel();
        jLabel2 = new javax.swing.JLabel();
        jPanel2 = new javax.swing.JPanel();
        lblCaminhoArq = new javax.swing.JLabel();
        jScrollPane1 = new javax.swing.JScrollPane();
        txtLogError = new javax.swing.JTextArea();
        jLabel4 = new javax.swing.JLabel();
        btnImportar = new javax.swing.JButton();
        btnExportar = new javax.swing.JButton();
        progressBarValor = new javax.swing.JProgressBar();
        progressBarDescricao = new javax.swing.JProgressBar();
        jLabel6 = new javax.swing.JLabel();
        jScrollEtapas = new javax.swing.JScrollPane();

        setDefaultCloseOperation(javax.swing.WindowConstants.EXIT_ON_CLOSE);
        setCursor(new java.awt.Cursor(java.awt.Cursor.DEFAULT_CURSOR));
        setFont(new java.awt.Font("Segoe UI", 0, 36)); // NOI18N
        setMaximumSize(null);
        setResizable(false);

        jPanel1.setBackground(new java.awt.Color(63, 42, 115));

        lblImg.setHorizontalAlignment(javax.swing.SwingConstants.LEFT);
        lblImg.setIcon(new javax.swing.ImageIcon(getClass().getResource("/lc_tributacao/imagem/lc_logoSofthouse_para_fundo_escuro2.png"))); // NOI18N

        javax.swing.GroupLayout jPanel1Layout = new javax.swing.GroupLayout(jPanel1);
        jPanel1.setLayout(jPanel1Layout);
        jPanel1Layout.setHorizontalGroup(
            jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jPanel1Layout.createSequentialGroup()
                .addContainerGap()
                .addComponent(lblImg, javax.swing.GroupLayout.DEFAULT_SIZE, 935, Short.MAX_VALUE)
                .addContainerGap())
        );
        jPanel1Layout.setVerticalGroup(
            jPanel1Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addComponent(lblImg, javax.swing.GroupLayout.DEFAULT_SIZE, 65, Short.MAX_VALUE)
        );

        jLabel2.setFont(new java.awt.Font("Dialog", 0, 14)); // NOI18N
        jLabel2.setHorizontalAlignment(javax.swing.SwingConstants.LEFT);
        jLabel2.setText("Local do arquivo:");

        jPanel2.setBackground(new java.awt.Color(63, 42, 115));

        lblCaminhoArq.setFont(new java.awt.Font("Dialog", 1, 13)); // NOI18N

        javax.swing.GroupLayout jPanel2Layout = new javax.swing.GroupLayout(jPanel2);
        jPanel2.setLayout(jPanel2Layout);
        jPanel2Layout.setHorizontalGroup(
            jPanel2Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(jPanel2Layout.createSequentialGroup()
                .addComponent(lblCaminhoArq, javax.swing.GroupLayout.PREFERRED_SIZE, 929, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(0, 6, Short.MAX_VALUE))
        );
        jPanel2Layout.setVerticalGroup(
            jPanel2Layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addComponent(lblCaminhoArq, javax.swing.GroupLayout.PREFERRED_SIZE, 29, javax.swing.GroupLayout.PREFERRED_SIZE)
        );

        txtLogError.setColumns(20);
        txtLogError.setRows(5);
        txtLogError.setEnabled(false);
        txtLogError.setSelectedTextColor(new java.awt.Color(0, 0, 0));
        jScrollPane1.setViewportView(txtLogError);

        jLabel4.setFont(new java.awt.Font("Dialog", 0, 14)); // NOI18N
        jLabel4.setHorizontalAlignment(javax.swing.SwingConstants.LEFT);
        jLabel4.setText("Log:");

        btnImportar.setBackground(new java.awt.Color(63, 42, 115));
        btnImportar.setForeground(new java.awt.Color(255, 255, 255));
        btnImportar.setText("Importar");
        btnImportar.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                btnImportarActionPerformed(evt);
            }
        });

        btnExportar.setText("Exportar");
        btnExportar.addActionListener(new java.awt.event.ActionListener() {
            public void actionPerformed(java.awt.event.ActionEvent evt) {
                btnExportarActionPerformed(evt);
            }
        });

        progressBarValor.setStringPainted(true);

        progressBarDescricao.setStringPainted(true);

        jLabel6.setFont(new java.awt.Font("Dialog", 3, 9)); // NOI18N
        jLabel6.setHorizontalAlignment(javax.swing.SwingConstants.LEFT);
        jLabel6.setText("ORIGEM / ICMS_OBS_FISCAL / GENERO ");

        javax.swing.GroupLayout layout = new javax.swing.GroupLayout(getContentPane());
        getContentPane().setLayout(layout);
        layout.setHorizontalGroup(
            layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(layout.createSequentialGroup()
                .addGap(12, 12, 12)
                .addGroup(layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addComponent(jLabel4, javax.swing.GroupLayout.Alignment.TRAILING, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                    .addGroup(layout.createSequentialGroup()
                        .addGroup(layout.createParallelGroup(javax.swing.GroupLayout.Alignment.TRAILING, false)
                            .addComponent(progressBarValor, javax.swing.GroupLayout.Alignment.LEADING, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                            .addComponent(progressBarDescricao, javax.swing.GroupLayout.Alignment.LEADING, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                            .addComponent(jPanel2, javax.swing.GroupLayout.Alignment.LEADING, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addComponent(jLabel2, javax.swing.GroupLayout.Alignment.LEADING, javax.swing.GroupLayout.PREFERRED_SIZE, 922, javax.swing.GroupLayout.PREFERRED_SIZE)
                            .addComponent(jScrollEtapas, javax.swing.GroupLayout.Alignment.LEADING)
                            .addComponent(jScrollPane1, javax.swing.GroupLayout.Alignment.LEADING, javax.swing.GroupLayout.DEFAULT_SIZE, 937, Short.MAX_VALUE)
                            .addGroup(layout.createSequentialGroup()
                                .addComponent(btnExportar, javax.swing.GroupLayout.PREFERRED_SIZE, 120, javax.swing.GroupLayout.PREFERRED_SIZE)
                                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED, javax.swing.GroupLayout.DEFAULT_SIZE, Short.MAX_VALUE)
                                .addComponent(btnImportar, javax.swing.GroupLayout.PREFERRED_SIZE, 120, javax.swing.GroupLayout.PREFERRED_SIZE)))
                        .addGap(0, 0, Short.MAX_VALUE)))
                .addGap(12, 12, 12))
            .addGroup(layout.createSequentialGroup()
                .addComponent(jPanel1, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(0, 0, Short.MAX_VALUE))
        );
        layout.setVerticalGroup(
            layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
            .addGroup(layout.createSequentialGroup()
                .addComponent(jPanel1, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.UNRELATED)
                .addComponent(jLabel2, javax.swing.GroupLayout.PREFERRED_SIZE, 22, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jPanel2, javax.swing.GroupLayout.PREFERRED_SIZE, javax.swing.GroupLayout.DEFAULT_SIZE, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addGap(13, 13, 13)
                .addComponent(jLabel4)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jScrollPane1, javax.swing.GroupLayout.PREFERRED_SIZE, 46, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(jScrollEtapas, javax.swing.GroupLayout.PREFERRED_SIZE, 334, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(progressBarDescricao, javax.swing.GroupLayout.PREFERRED_SIZE, 25, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addComponent(progressBarValor, javax.swing.GroupLayout.PREFERRED_SIZE, 25, javax.swing.GroupLayout.PREFERRED_SIZE)
                .addPreferredGap(javax.swing.LayoutStyle.ComponentPlacement.RELATED)
                .addGroup(layout.createParallelGroup(javax.swing.GroupLayout.Alignment.LEADING)
                    .addComponent(btnExportar, javax.swing.GroupLayout.PREFERRED_SIZE, 35, javax.swing.GroupLayout.PREFERRED_SIZE)
                    .addComponent(btnImportar, javax.swing.GroupLayout.PREFERRED_SIZE, 35, javax.swing.GroupLayout.PREFERRED_SIZE))
                .addGap(12, 12, 12))
        );

        setSize(new java.awt.Dimension(977, 682));
        setLocationRelativeTo(null);
    }// </editor-fold>//GEN-END:initComponents

    private void btnExportarActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_btnExportarActionPerformed
        botaoExportar();
    }//GEN-LAST:event_btnExportarActionPerformed

    private void btnImportarActionPerformed(java.awt.event.ActionEvent evt) {//GEN-FIRST:event_btnImportarActionPerformed
        botaoImportar();
    }//GEN-LAST:event_btnImportarActionPerformed
    
    private void botaoExportar(){
    if (this.chamarTelaExportar()) {
            this.exportarProdutosParaXls();
        } else {
            JOptionPane.showMessageDialog(null, "<html><b>Atenção</b>...<br>Selecione um caminho para Exportar!</html>", "Atenção", 2);
        
    }}
    
    private void botaoImportar() {
        final String dataHoraBKP = DataHora.getDataHoraAtualFormatoBackup();
        if (this.chamarTelaImportar()) {
            final java.awt.Component frame = this;
            // Cursor de espera (ampulheta) enquanto roda backup + leitura + processo
            frame.setCursor(java.awt.Cursor.getPredefinedCursor(java.awt.Cursor.WAIT_CURSOR));
            new Thread() {
                @Override
                public void run() {
                    try {
                        criarTabelaTemp(dataHoraBKP);
                        importarProdutosDoExcel();
                    } finally {
                        javax.swing.SwingUtilities.invokeLater(new Runnable() {
                            @Override
                            public void run() {
                                frame.setCursor(java.awt.Cursor.getDefaultCursor());
                            }
                        });
                    }
                }
            }.start();
        }
    }
    
    private boolean chamarTelaImportar() {
        JFileChooser fileChooser = new JFileChooser();
        fileChooser.setFileFilter(new FileNameExtensionFilter("Arquivos Excel", "xls", "xlsx"));
        int returnValue = fileChooser.showOpenDialog(null);
        if (returnValue == 0) {
            File selectedFile = fileChooser.getSelectedFile();
            this.filePath = selectedFile.getAbsolutePath();
            this.lblCaminhoArq.setText(" " + this.filePath);
            this.lblCaminhoArq.setForeground(Color.GRAY);
            return true;
        }
        return false;
    }

    private boolean chamarTelaExportar() {
        JFileChooser fileChooser = new JFileChooser();
        fileChooser.setFileSelectionMode(1);
        int returnValue = fileChooser.showOpenDialog(null);
        if (returnValue == 0) {
            File selectedFile = fileChooser.getSelectedFile();
            this.filePath = selectedFile.getAbsolutePath();
            this.lblCaminhoArq.setText(" " + this.filePath + "\\CLASSIFICAO DE TRIBUTOS.xlsx");
            this.lblCaminhoArq.setForeground(Color.GRAY);
            return true;
        }
        return false;
    }

    private void importarProdutosDoExcel() {
        if (!this.filePath.isEmpty()) {
            try {
                ProdutoDao prodDao = new ProdutoDao(this.conn);
                ProdutoImportExcelService prodServic = new ProdutoImportExcelService(this.filePath);
                List<Produto> listaDeProdutos = prodServic.getProdutosDoArquivoExcel();
                // O CNPJ da planilha e o que liga a importacao a extracao; planilha antiga usa o do banco.
                final Empresa empresa = prodServic.getEmpresaDaPlanilha() != null
                        ? prodServic.getEmpresaDaPlanilha() : new EmpresaDao(this.conn).getEmpresaPadrao();
                final File planilha = new File(this.filePath);
                prodDao.iniciarProcesso(listaDeProdutos, () -> RegistroGoogleService.registrarImportacao(empresa, planilha));
            } catch (Exception e) {
                TelaInicial.getLog("\n**** ATENÇÃO ****\nErro ao importar/atualizar: " + e.getMessage());
                e.printStackTrace();
            }
        }
    }

    private void exportarProdutosParaXls() {
        try {
            ProdutoExportExcelService prodExportService = new ProdutoExportExcelService(this.conn);
            prodExportService.gerarProdutosXls(this.filePath);
        } catch (SQLException e) {
            TelaInicial.getLog("\n**** ATENÇÃO ****\n Erro na Query de consulta: " + e.getMessage());
            e.printStackTrace();
        } catch (IOException e) {
            TelaInicial.getLog("\n**** ATENÇÃO ****\nErro ao gerar planilha CLASSIFICAO DE TRIBUTOS.xls: " + e.getMessage());
            e.printStackTrace();
        } catch (Exception e) {
            TelaInicial.getLog("\n**** ATENÇÃO ****\nErro inesperado: " + e.getMessage());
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
        TelaInicial.progressBarDescricao.setString("Realizando backup de segurança (pode demorar em bases grandes)...");
        TelaInicial.progressBarValor.setIndeterminate(true);
        TelaInicial.progressBarDescricao.setIndeterminate(true);
        try {
            new BancoDadosService(this.conn, deletarTabelaTemp, dataHora);
        } catch (SQLException e) {
            TelaInicial.getLog("\n**** ATENÇÃO ****\nErro ao criar tabela temporaria dos produtos: " + e.getMessage());
            e.printStackTrace();
        } catch (IOException e) {
            TelaInicial.getLog("\n**** ATENÇÃO ****\nErro no arquivo de backup 'dump.sql': " + e.getMessage());
            e.printStackTrace();
        } catch (InterruptedException e) {
            TelaInicial.getLog("\n**** ATENÇÃO ****\nAção interrompida inesperadamente: " + e.getMessage());
            e.printStackTrace();
        } catch (Exception e) {
            TelaInicial.getLog("\n**** ATENÇÃO ****\nErro inesperado: " + e.getMessage());
            e.printStackTrace();
        } finally {
            TelaInicial.progressBarValor.setIndeterminate(false);
            TelaInicial.progressBarDescricao.setIndeterminate(false);
        }
    }

    /** Marca a etapa idx como ativa (anteriores concluidas) no painel + resumo. */
    public static void etapa(final int idx) {
        javax.swing.SwingUtilities.invokeLater(new Runnable() {
            @Override
            public void run() {
                if (painelEtapas != null) {
                    painelEtapas.atualizar(idx, 100);
                }
            }
        });
    }

    /** Marca todas as etapas como concluidas (fim do processo). */
    public static void etapasConcluir() {
        javax.swing.SwingUtilities.invokeLater(new Runnable() {
            @Override
            public void run() {
                if (painelEtapas != null) {
                    painelEtapas.concluirTudo();
                }
            }
        });
    }

    /** synchronized: o registro no Google escreve no log de outra thread. */
    public static synchronized void getLog(String texto) {
        txtLogError.setText(txtLogError.getText() + texto + "\n");
    }

    public static void main(String[] args) {
        // Planilhas .xlsx grandes (dezenas de milhares de linhas) excedem o limite
        // de seguranca padrao do POI (100MB por record). Eleva o teto para 1GB.
        org.apache.poi.util.IOUtils.setByteArrayMaxOverride(1000000000);
        // Desativa o escalonamento automatico do Java para DPI do Windows
        // Deixa o FlatLaf gerenciar o HiDPI corretamente
        System.setProperty("sun.java2d.uiScale", "1");
        try {
            UIManager.put("TitlePane.centerTitle",  true);
            UIManager.put("TitlePane.font",       new java.awt.Font("Segoe UI", java.awt.Font.PLAIN, 18));
            UIManager.put("TitlePane.foreground",  java.awt.Color.GRAY);
            UIManager.put("TitlePane.showIcon", false); // esconde o icone na barra de titulo (mantem na barra de tarefas / .exe)
            UIManager.setLookAndFeel( new FlatLightLaf() );
        } catch( Exception ex ) {
            System.err.println( "Failed to initialize LaF" );
        }
        // Obrigatorio para o FlatLaf gerenciar a barra de titulo (TitlePane.*)
        // Sem isso o Windows usa a barra nativa e ignora font/cor/centralizar
        javax.swing.JFrame.setDefaultLookAndFeelDecorated(true);
        java.awt.EventQueue.invokeLater(() -> {
            try {
                new TelaInicial().setVisible(true);
            } catch (Exception ex) {
                Logger.getLogger(TelaInicial.class.getName()).log(Level.SEVERE, null, ex);
            }
        });
        
        
    }

    // Variables declaration - do not modify//GEN-BEGIN:variables
    private javax.swing.JButton btnExportar;
    private javax.swing.JButton btnImportar;
    private javax.swing.JLabel jLabel2;
    private javax.swing.JLabel jLabel4;
    private javax.swing.JLabel jLabel6;
    private javax.swing.JPanel jPanel1;
    private javax.swing.JPanel jPanel2;
    private javax.swing.JScrollPane jScrollEtapas;
    private javax.swing.JScrollPane jScrollPane1;
    private javax.swing.JLabel lblCaminhoArq;
    public static javax.swing.JLabel lblImg;
    public static javax.swing.JProgressBar progressBarDescricao;
    public static javax.swing.JProgressBar progressBarValor;
    private static javax.swing.JTextArea txtLogError;
    // End of variables declaration//GEN-END:variables
}
