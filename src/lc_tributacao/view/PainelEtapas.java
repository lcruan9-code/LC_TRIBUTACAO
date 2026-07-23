package lc_tributacao.view;

import java.awt.BorderLayout;
import java.awt.Color;
import java.awt.Dimension;
import java.awt.Font;
import java.awt.Graphics;
import java.awt.Graphics2D;
import java.awt.GridLayout;
import java.awt.RenderingHints;
import javax.swing.JComponent;
import javax.swing.JLabel;
import javax.swing.JPanel;
import javax.swing.SwingConstants;
import javax.swing.border.EmptyBorder;

/**
 * Painel com a grade das etapas da importacao (2 colunas), cada etapa com
 * icone de status, nome, barra de progresso propria e percentual.
 *
 * Reflete as etapas REAIS executadas em ProdutoDao.iniciarProcesso (na mesma ordem).
 * E apenas apresentacao: nao contem nenhuma logica de negocio.
 */
public class PainelEtapas extends JPanel {

    private static final Color AZUL       = new Color(0x35, 0x75, 0xD4);
    private static final Color AZUL_TXT   = new Color(0x1A, 0x5C, 0xB5);
    private static final Color VERDE      = new Color(0x4C, 0xAF, 0x50);
    private static final Color VERDE_TXT  = new Color(0x2A, 0x7D, 0x2A);
    private static final Color CINZA       = new Color(0xCC, 0xCC, 0xCC);
    private static final Color CINZA_TXT   = new Color(0xBB, 0xBB, 0xBB);
    private static final Color CINZA_TRACK = new Color(0xE5, 0xE5, 0xE5);
    private static final Color TXT_NOME    = new Color(0x33, 0x33, 0x33);

    /** Nomes exibidos, na mesma ordem das chamadas em ProdutoDao.iniciarProcesso. */
    public static final String[] NOMES = {
        "Backup do banco",
        "Importando planilha",
        "Otimizando índices",
        "Inserindo NCMs faltantes",
        "Inserindo CESTs faltantes",
        "NCM",
        "CEST",
        "CST",
        "CFOP",
        "Origem",
        "Gênero",
        "PIS",
        "COFINS",
        "IPI",
        "ICMS",
        "ICMS RED BC",
        "ICMS FCP",
        "OBS FISCAL",
        "Normalizando trib.",
        "Recriando grupos",
        "Normalizando grupos",
        "Vinculando ao grupo",
        "Recriando IBS/CBS"
    };

    public static int totalEtapas() {
        return NOMES.length;
    }

    private final EtapaRow[] linhas = new EtapaRow[NOMES.length];

    public PainelEtapas() {
        setBackground(Color.WHITE);
        setBorder(new EmptyBorder(8, 10, 8, 10));
        setLayout(new GridLayout(0, 2, 14, 3));
        for (int i = 0; i < NOMES.length; i++) {
            linhas[i] = new EtapaRow(NOMES[i]);
            add(linhas[i]);
        }
    }

    /** Marca todas as etapas como pendentes (estado inicial). */
    public void resetar() {
        for (EtapaRow r : linhas) {
            r.setPendente();
        }
    }

    /**
     * Atualiza a grade: etapas antes de etapaIdx ficam concluidas, etapaIdx fica
     * ativa com o percentual informado, e as seguintes ficam pendentes.
     */
    public void atualizar(int etapaIdx, int pct) {
        for (int i = 0; i < linhas.length; i++) {
            if (i < etapaIdx) {
                linhas[i].setConcluida();
            } else if (i == etapaIdx) {
                linhas[i].setAtiva(pct);
            } else {
                linhas[i].setPendente();
            }
        }
    }

    /** Marca todas as etapas como concluidas (fim do processo). */
    public void concluirTudo() {
        for (EtapaRow r : linhas) {
            r.setConcluida();
        }
    }

    // ---- Linha de uma etapa: [icone] [nome + %] / [barra] ----
    private static final class EtapaRow extends JPanel {
        private final JLabel icone = new JLabel("○"); // circulo vazio
        private final JLabel nome;
        private final JLabel pct = new JLabel("0%");
        private final BarraFina barra = new BarraFina();
        private final Font fontePlana;
        private final Font fonteNegrito;

        EtapaRow(String texto) {
            setOpaque(false);
            setLayout(new BorderLayout(6, 0));

            icone.setForeground(CINZA);
            icone.setPreferredSize(new Dimension(14, 16));
            icone.setHorizontalAlignment(SwingConstants.CENTER);

            nome = new JLabel(texto);
            fontePlana = nome.getFont().deriveFont(Font.PLAIN, 11f);
            fonteNegrito = nome.getFont().deriveFont(Font.BOLD, 11f);
            nome.setFont(fontePlana);
            nome.setForeground(TXT_NOME);

            pct.setFont(pct.getFont().deriveFont(Font.BOLD, 10f));
            pct.setForeground(CINZA_TXT);
            pct.setHorizontalAlignment(SwingConstants.RIGHT);
            pct.setPreferredSize(new Dimension(36, 14));

            JPanel topo = new JPanel(new BorderLayout());
            topo.setOpaque(false);
            topo.add(nome, BorderLayout.CENTER);
            topo.add(pct, BorderLayout.EAST);

            JPanel centro = new JPanel(new BorderLayout(0, 2));
            centro.setOpaque(false);
            centro.add(topo, BorderLayout.CENTER);
            centro.add(barra, BorderLayout.SOUTH);

            add(icone, BorderLayout.WEST);
            add(centro, BorderLayout.CENTER);
            setPendente();
        }

        void setPendente() {
            icone.setText("○");
            icone.setForeground(CINZA);
            nome.setFont(fontePlana);
            pct.setText("0%");
            pct.setForeground(CINZA_TXT);
            barra.definir(0, CINZA);
        }

        void setAtiva(int p) {
            if (p < 0) p = 0;
            if (p > 100) p = 100;
            icone.setText("▶"); // triangulo (rodando)
            icone.setForeground(AZUL);
            nome.setFont(fonteNegrito);
            pct.setText(p + "%");
            pct.setForeground(AZUL_TXT);
            barra.definir(p, AZUL);
        }

        void setConcluida() {
            icone.setText("✓"); // check
            icone.setForeground(VERDE_TXT);
            nome.setFont(fontePlana);
            pct.setText("100%");
            pct.setForeground(VERDE_TXT);
            barra.definir(100, VERDE);
        }
    }

    // ---- Barra fina desenhada manualmente (controle total de altura/cor) ----
    private static final class BarraFina extends JComponent {
        private int pct = 0;
        private Color cor = CINZA;

        BarraFina() {
            setPreferredSize(new Dimension(120, 6));
            setMinimumSize(new Dimension(20, 6));
        }

        void definir(int p, Color c) {
            this.pct = p;
            this.cor = c;
            repaint();
        }

        @Override
        protected void paintComponent(Graphics g) {
            Graphics2D g2 = (Graphics2D) g.create();
            g2.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
            int w = getWidth();
            int h = getHeight();
            g2.setColor(CINZA_TRACK);
            g2.fillRoundRect(0, 0, w, h, h, h);
            int preenchido = (int) Math.round(w * (pct / 100.0));
            if (preenchido > 0) {
                g2.setColor(cor);
                g2.fillRoundRect(0, 0, preenchido, h, h, h);
            }
            g2.dispose();
        }
    }
}
