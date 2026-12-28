package lc_tributacao.controller.service;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.net.HttpURLConnection;
import java.net.URL;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.util.Base64;
import java.util.Properties;
import lc_tributacao.model.entities.Empresa;
import lc_tributacao.view.TelaInicial;

/**
 * Registra cada extracao/importacao no controle da LC Sistemas (Google Planilhas), com uma copia
 * da planilha. O envio vai para um Apps Script que so RECEBE (google/Codigo.gs): o programa nao
 * conhece o link da planilha, porque o .exe e publico e qualquer um conseguiria extrai-lo dele.
 *
 * Roda em segundo plano e nunca derruba a extracao/importacao: se falhar, so avisa no log.
 */
public final class RegistroGoogleService {

    /** Fora do git (.gitignore). Sem o arquivo, ou com url vazia, o registro fica desligado. */
    private static final String CONFIG = "/lc_tributacao/registro.properties";
    private static final int TIMEOUT_CONEXAO_MS = 20000;
    private static final int TIMEOUT_RESPOSTA_MS = 180000;
    private static final long ESPERA_AO_FECHAR_MS = 60000;

    private RegistroGoogleService() {
    }

    public static void registrarExtracao(Empresa empresa, File planilha) {
        iniciar("EXTRACAO", empresa, planilha);
    }

    public static void registrarImportacao(Empresa empresa, File planilha) {
        iniciar("IMPORTACAO", empresa, planilha);
    }

    private static void iniciar(final String tipo, final Empresa empresa, final File planilha) {
        final String url = lerUrl();
        if (url.isEmpty()) {
            return;
        }
        TelaInicial.getLog("Enviando CNPJ, razão social e cópia da planilha para o controle da LC Sistemas...");
        final Thread envio = new Thread("registro-google") {
            @Override
            public void run() {
                try {
                    enviar(url, tipo, empresa, Files.readAllBytes(planilha.toPath()));
                    TelaInicial.getLog("Registro no controle da LC Sistemas: OK");
                } catch (Exception e) {
                    TelaInicial.getLog("Aviso: não foi possível registrar no controle da LC Sistemas (" + e.getMessage() + "). A planilha não foi afetada.");
                    e.printStackTrace();
                }
            }
        };
        envio.start();
        // Se fecharem o programa no meio do envio, espera ele terminar antes de encerrar.
        Runtime.getRuntime().addShutdownHook(new Thread() {
            @Override
            public void run() {
                try {
                    envio.join(ESPERA_AO_FECHAR_MS);
                } catch (InterruptedException e) {
                    Thread.currentThread().interrupt();
                }
            }
        });
    }

    private static String lerUrl() {
        try (InputStream in = RegistroGoogleService.class.getResourceAsStream(CONFIG)) {
            if (in == null) {
                return "";
            }
            Properties config = new Properties();
            config.load(in);
            return config.getProperty("url", "").trim();
        } catch (IOException e) {
            e.printStackTrace();
            return "";
        }
    }

    static void enviar(String url, String tipo, Empresa empresa, byte[] planilha) throws IOException {
        byte[] inicio = ("{\"tipo\":\"" + tipo
                + "\",\"cnpj\":\"" + escaparJson(empresa.getCnpj())
                + "\",\"razao\":\"" + escaparJson(empresa.getRazaoSocial())
                + "\",\"arquivo\":\"").getBytes(StandardCharsets.UTF_8);
        byte[] arquivo = Base64.getEncoder().encode(planilha);
        byte[] fim = "\"}".getBytes(StandardCharsets.UTF_8);

        HttpURLConnection post = abrir(url);
        post.setRequestMethod("POST");
        post.setDoOutput(true);
        post.setRequestProperty("Content-Type", "application/json; charset=utf-8");
        post.setFixedLengthStreamingMode(inicio.length + arquivo.length + fim.length);
        try (OutputStream out = post.getOutputStream()) {
            out.write(inicio);
            out.write(arquivo);
            out.write(fim);
        }

        // O Apps Script processa o POST e devolve a resposta por redirect, a ser lida com GET.
        // Seguido a mao porque o HttpURLConnection nao segue redirect em modo streaming.
        HttpURLConnection resposta = post;
        String destino = post.getHeaderField("Location");
        if (post.getResponseCode() / 100 == 3 && destino != null) {
            resposta = abrir(destino);
        }
        int status = resposta.getResponseCode();
        if (status != HttpURLConnection.HTTP_OK) {
            throw new IOException("o Google respondeu HTTP " + status);
        }
        if (!lerTexto(resposta.getInputStream()).contains("\"ok\":true")) {
            throw new IOException("o Google recebeu, mas não confirmou o registro");
        }
    }

    private static HttpURLConnection abrir(String url) throws IOException {
        HttpURLConnection conexao = (HttpURLConnection) new URL(url).openConnection();
        conexao.setInstanceFollowRedirects(false);
        conexao.setConnectTimeout(TIMEOUT_CONEXAO_MS);
        conexao.setReadTimeout(TIMEOUT_RESPOSTA_MS);
        return conexao;
    }

    private static String lerTexto(InputStream entrada) throws IOException {
        try (InputStream in = entrada) {
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            byte[] buffer = new byte[4096];
            int lidos;
            while ((lidos = in.read(buffer)) != -1) {
                out.write(buffer, 0, lidos);
            }
            return new String(out.toByteArray(), StandardCharsets.UTF_8);
        }
    }

    private static String escaparJson(String texto) {
        StringBuilder sb = new StringBuilder(texto.length());
        for (char c : texto.toCharArray()) {
            if (c == '"' || c == '\\') {
                sb.append('\\').append(c);
            } else if (c < 0x20) {
                sb.append(' ');
            } else {
                sb.append(c);
            }
        }
        return sb.toString();
    }
}
