import org.apache.poi.sl.usermodel.PictureData;
import org.apache.poi.xslf.usermodel.*;
import org.apache.poi.util.IOUtils;

import javax.swing.*;
import java.awt.*;
import java.io.*;
import java.util.*;
import java.util.List;
import java.util.regex.*;

public class SlideGenGUI extends JFrame {

    public SlideGenGUI() {
        // 1. CONFIGURACIÓN DE LA VENTANA
        setTitle("SlideGen - Automatización de Catálogos");
        setSize(450, 200);
        setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
        setLocationRelativeTo(null); // Centrar en la pantalla
        setLayout(new BorderLayout(10, 10));

        // 2. CREACIÓN DE LOS ELEMENTOS (UI)
        JPanel panelPrincipal = new JPanel(new BorderLayout(10, 10));
        panelPrincipal.setBorder(BorderFactory.createEmptyBorder(20, 20, 20, 20));

        JLabel lblInstrucciones = new JLabel("Selecciona la carpeta que contiene las fotos del catálogo:", SwingConstants.CENTER);
        JButton btnSeleccionar = new JButton("Abrir explorador y generar PowerPoint");
        JLabel lblEstado = new JLabel("Estado: Esperando selección...", SwingConstants.CENTER);
        lblEstado.setForeground(Color.GRAY);

        // 3. ACCIÓN DEL BOTÓN
        btnSeleccionar.addActionListener(e -> {
            JFileChooser chooser = new JFileChooser();
            chooser.setDialogTitle("Elegir carpeta de fotos");
            chooser.setFileSelectionMode(JFileChooser.DIRECTORIES_ONLY); // Solo permite seleccionar carpetas

            int resultado = chooser.showOpenDialog(this);

            if (resultado == JFileChooser.APPROVE_OPTION) {
                File carpetaSeleccionada = chooser.getSelectedFile();

                // Le damos feedback al usuario de que está cargando
                lblEstado.setText("Estado: Generando presentación, por favor espera...");
                lblEstado.setForeground(Color.BLUE);
                btnSeleccionar.setEnabled(false);

                // Ejecutamos la lógica en un hilo separado para no congelar la ventana
                SwingUtilities.invokeLater(() -> {
                    try {
                        String rutaSalida = carpetaSeleccionada.getAbsolutePath() + "/Catalogo_Generado.pptx";
                        generarCatalogo(carpetaSeleccionada, rutaSalida);

                        lblEstado.setText("Estado: ¡Éxito! Archivo guardado en la carpeta.");
                        lblEstado.setForeground(new Color(0, 153, 0)); // Verde oscuro
                        JOptionPane.showMessageDialog(this, "¡PowerPoint creado correctamente!\nSe guardó dentro de la carpeta seleccionada.", "Éxito", JOptionPane.INFORMATION_MESSAGE);
                    } catch (Exception ex) {
                        lblEstado.setText("Estado: Ocurrió un error.");
                        lblEstado.setForeground(Color.RED);
                        JOptionPane.showMessageDialog(this, "Error al generar el archivo: " + ex.getMessage(), "Error", JOptionPane.ERROR_MESSAGE);
                    } finally {
                        btnSeleccionar.setEnabled(true);
                    }
                });
            }
        });

        // 4. ENSAMBLAR LA VENTANA
        panelPrincipal.add(lblInstrucciones, BorderLayout.NORTH);
        panelPrincipal.add(btnSeleccionar, BorderLayout.CENTER);
        panelPrincipal.add(lblEstado, BorderLayout.SOUTH);

        add(panelPrincipal);
    }

    // --- LA LÓGICA DE GENERACIÓN SE MANTIENE EXACTAMENTE IGUAL ---
    public static void generarCatalogo(File carpeta, String rutaSalida) throws Exception {
        Pattern pattern = Pattern.compile("^(\\d+)(?:\\((\\d+)\\))?\\.(jpg|jpeg|png)$", Pattern.CASE_INSENSITIVE);
        Map<Integer, List<File>> productos = new TreeMap<>();

        for (File archivo : carpeta.listFiles()) {
            if (archivo.isFile()) {
                Matcher matcher = pattern.matcher(archivo.getName());
                if (matcher.matches()) {
                    int lote = Integer.parseInt(matcher.group(1));
                    productos.putIfAbsent(lote, new ArrayList<>());
                    productos.get(lote).add(archivo);
                }
            }
        }

        if (productos.isEmpty()) {
            throw new Exception("No se encontraron imágenes con el formato correcto (ej: 1.jpg, 1(2).jpg).");
        }

        for (List<File> fotosLote : productos.values()) {
            fotosLote.sort(Comparator.comparing(File::getName));
        }

        try (XMLSlideShow ppt = new XMLSlideShow()) {
            for (Map.Entry<Integer, List<File>> entry : productos.entrySet()) {
                int lote = entry.getKey();
                List<File> fotos = entry.getValue();

                XSLFSlide slide = ppt.createSlide();

                XSLFTextBox txtLote = slide.createTextBox();
                txtLote.setAnchor(new Rectangle(20, 20, 400, 50));
                txtLote.addNewTextParagraph().addNewTextRun().setText("LOTE: " + lote);

                XSLFTextBox txtDesc = slide.createTextBox();
                txtDesc.setAnchor(new Rectangle(20, 70, 400, 100));
                txtDesc.addNewTextParagraph().addNewTextRun().setText("[Nombre del Producto]\n[Descripción...]");

                XSLFTextBox txtPrecio = slide.createTextBox();
                txtPrecio.setAnchor(new Rectangle(20, 450, 300, 50));
                txtPrecio.addNewTextParagraph().addNewTextRun().setText("Base $: ____________");

                int imgCount = 0;
                for (File foto : fotos) {
                    byte[] pictureData = IOUtils.toByteArray(new FileInputStream(foto));
                    XSLFPictureData pd = ppt.addPicture(pictureData, PictureData.PictureType.JPEG);
                    XSLFPictureShape picture = slide.createPicture(pd);

                    if (imgCount == 0) {
                        picture.setAnchor(new Rectangle(350, 50, 350, 350));
                    } else {
                        int offsetX = 350 + ((imgCount - 1) * 120);
                        picture.setAnchor(new Rectangle(offsetX, 420, 100, 100));
                    }
                    imgCount++;
                }
            }

            try (FileOutputStream out = new FileOutputStream(rutaSalida)) {
                ppt.write(out);
            }
        }
    }

    // PUNTO DE ENTRADA DE LA APP
    public static void main(String[] args) {
        // Ejecutamos la UI asegurando que corra en el hilo correcto de Swing
        SwingUtilities.invokeLater(() -> {
            SlideGenGUI app = new SlideGenGUI();
            app.setVisible(true);
        });
    }
}