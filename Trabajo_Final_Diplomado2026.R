# ============================================================
# app.R (RStudio) | Recuperos por Contenedor + Documentación
# ============================================================

# install.packages(c("shiny","readxl","dplyr","janitor","stringr","scales"))

library(shiny)
library(readxl)
library(dplyr)
library(janitor)
library(stringr)
library(scales)

# -----------------------------
# Costos y parámetros fijos
# -----------------------------
COSTO_CAMION <- 196350      # CLP por camión
COSTO_PROC_CONT <- 5950     # CLP por contenedor procesado
IVA <- 0.19                 # 19%

# -----------------------------
# Rutas (Windows Desktop)
# -----------------------------
desktop <- file.path(Sys.getenv("USERPROFILE"), "Desktop")

# Base Excel
excel_name <- "Consolidado DLI 04-02-2026_columnas_R.xlsx"
excel_path <- file.path(desktop, excel_name)

# Documentos
pdf_informe <- file.path(desktop, "Modelo_Valorizacion_Liquidacion_Mermas_Diplomado2026.pdf")
bpm_bizagi  <- file.path(desktop, "Proceso Recupero y Liquidación Diplomado.bpm")
bpmn_file   <- file.path(desktop, "Flujograma_Modelo_Valorizacion_Mermas.bpmn")
png_out     <- file.path(desktop, "Flujograma_Modelo_Valorizacion_Mermas.png")

# -----------------------------
# Helpers
# -----------------------------
clp <- function(x) {
  scales::dollar(x, accuracy = 1, prefix = "$ ", big.mark = ".", decimal.mark = ",")
}
pct <- function(x) ifelse(is.na(x), "NA", paste0(round(x * 100, 2), "%"))

open_file_win <- function(path) {
  if (!file.exists(path)) return(FALSE)
  shell.exec(path)
  TRUE
}

ui <- fluidPage(
  titlePanel("Recuperos por Contenedor | Blue Express"),
  
  tabsetPanel(
    # ========================================================
    # TAB 1: APP
    # ========================================================
    tabPanel("App",
             fluidRow(
               column(
                 4,
                 wellPanel(
                   h4("Fuente de datos"),
                   tags$div(tags$b("Ruta:"), tags$code(excel_path)),
                   actionButton("reload", "Recargar Excel"),
                   br(), br(),
                   uiOutput("file_status")
                 )
               ),
               column(
                 8,
                 wellPanel(
                   h4("Parámetros de cálculo"),
                   fluidRow(
                     column(4, numericInput("pct_recupero", "Porcentaje de recupero (%)", value = 30, min = 0, max = 100, step = 0.1)),
                     column(4, numericInput("pct_basura", "Porcentaje de basura (%)", value = 10, min = 0, max = 100, step = 0.1)),
                     column(4, numericInput("camiones", "Cantidad de camiones (N°)", value = 1, min = 0, step = 1))
                   ),
                   tags$hr(),
                   tags$small(
                     "Notas: (1) Recupero bruto = Valorización * %recupero. ",
                     "(2) Recupero ajustado = Recupero bruto * (1 - %basura). ",
                     "(3) Costos = camiones*$196.350 + contenedores*$5.950. ",
                     "(4) Neto sin IVA: (Recupero después de costos) / 1.19."
                   )
                 )
               )
             ),
             
             fluidRow(
               column(
                 4,
                 wellPanel(
                   h4("Filtro por fecha + selección"),
                   uiOutput("fechas_ui"),
                   tags$hr(),
                   textInput("contenedor_manual", "Digitar N° contenedor (agregar)", placeholder = "Ej: 8114698841"),
                   actionButton("add_cont", "Agregar a selección"),
                   tags$hr(),
                   uiOutput("contenedores_ui"),
                   checkboxInput("select_all", "Seleccionar todos (según filtro)", value = FALSE),
                   tags$hr(),
                   h5("Promedio por contenedor (selección)"),
                   verbatimTextOutput("promedio_contenedor")
                 )
               ),
               column(
                 8,
                 wellPanel(
                   h4("Resultados"),
                   tableOutput("tabla_resultados"),
                   tags$hr(),
                   h4("Detalle por contenedor (valorización sumada)"),
                   tableOutput("tabla_detalle")
                 )
               )
             )
    ),
    
    # ========================================================
    # TAB 2: DOCUMENTACIÓN
    # ========================================================
    tabPanel("Documentación",
             h4("Documentos del proyecto (PDF + Bizagi/BPMN)"),
             uiOutput("docs_status"),
             br(),
             fluidRow(
               column(
                 4,
                 actionButton("open_pdf", "Abrir PDF del informe"),
                 br(), br(),
                 actionButton("open_bpm", "Abrir Bizagi (.bpm)"),
                 br(), br(),
                 actionButton("open_bpmn", "Abrir BPMN (.bpmn)"),
                 br(), br(),
                 actionButton("export_bpmn_png", "Generar imagen PNG del BPMN")
               ),
               column(
                 8,
                 h5("Vista previa (PNG)"),
                 uiOutput("bpmn_preview")
               )
             ),
             br(),
             tags$small("Si falla la generación de PNG, instala una vez: npm install -g bpmn-to-image (requiere Node.js).")
    )
  )
)

server <- function(input, output, session) {
  
  # -----------------------------
  # Cargar Excel
  # -----------------------------
  data_raw <- reactiveVal(NULL)
  
  read_excel_safe <- function(path) {
    if (!file.exists(path)) return(NULL)
    df <- read_excel(path, sheet = 1) %>% clean_names()
    if (!"contenedor" %in% names(df) && "contendor" %in% names(df)) df <- df %>% rename(contenedor = contendor)
    df
  }
  
  observeEvent(TRUE, { data_raw(read_excel_safe(excel_path)) }, once = TRUE)
  observeEvent(input$reload, { data_raw(read_excel_safe(excel_path)) })
  
  output$file_status <- renderUI({
    df <- data_raw()
    if (is.null(df)) {
      tags$div(style="color:#b00020;",
               "❌ No se encontró el Excel en el Escritorio. Verifica: ", tags$code(excel_name))
    } else {
      tags$div(style="color:#1b5e20;",
               "✅ Excel cargado. Filas: ", nrow(df), " | Columnas: ", ncol(df))
    }
  })
  
  # -----------------------------
  # Base por línea + fecha
  # -----------------------------
  base_lineas <- reactive({
    df <- data_raw()
    validate(
      need(!is.null(df), "No hay datos cargados."),
      need(all(c("contenedor","n_de_os","valorizacion") %in% names(df)),
           "El Excel debe tener columnas: contenedor, n_de_os, valorizacion.")
    )
    
    fecha_col <- if ("fecha_reporte" %in% names(df)) "fecha_reporte" else if ("fecha" %in% names(df)) "fecha" else NA_character_
    validate(need(!is.na(fecha_col), "El Excel debe tener fecha_reporte o fecha."))
    
    df %>%
      mutate(
        contenedor = as.character(contenedor),
        n_de_os = as.character(n_de_os),
        valorizacion = suppressWarnings(as.numeric(valorizacion)),
        fecha_base = as.Date(.data[[fecha_col]])
      ) %>%
      filter(!is.na(contenedor), contenedor != "", !is.na(valorizacion), !is.na(fecha_base))
  })
  
  output$fechas_ui <- renderUI({
    bl <- base_lineas()
    dateRangeInput(
      "rango_fechas",
      "Rango de fechas (según fecha_reporte/fecha)",
      start = min(bl$fecha_base, na.rm = TRUE),
      end   = max(bl$fecha_base, na.rm = TRUE),
      min   = min(bl$fecha_base, na.rm = TRUE),
      max   = max(bl$fecha_base, na.rm = TRUE),
      format = "yyyy-mm-dd"
    )
  })
  
  lineas_filtradas <- reactive({
    bl <- base_lineas()
    rf <- input$rango_fechas
    validate(need(!is.null(rf) && length(rf) == 2, "Selecciona un rango de fechas."))
    bl %>% filter(fecha_base >= as.Date(rf[1]) & fecha_base <= as.Date(rf[2]))
  })
  
  base_contenedor <- reactive({
    lf <- lineas_filtradas()
    lf %>%
      group_by(contenedor) %>%
      summarise(
        total_valorizacion = sum(valorizacion, na.rm = TRUE),
        os_distintas = n_distinct(n_de_os),
        lineas = n(),
        primera_fecha = min(fecha_base, na.rm = TRUE),
        ultima_fecha = max(fecha_base, na.rm = TRUE),
        .groups = "drop"
      ) %>%
      arrange(desc(total_valorizacion))
  })
  
  output$contenedores_ui <- renderUI({
    bc <- base_contenedor()
    selectizeInput(
      "contenedores",
      "Contenedores (filtrados por fecha)",
      choices = bc$contenedor,
      selected = head(bc$contenedor, 10),
      multiple = TRUE,
      options = list(placeholder = "Selecciona contenedores...", maxOptions = 5000)
    )
  })
  
  observeEvent(input$select_all, {
    bc <- base_contenedor()
    if (isTRUE(input$select_all)) {
      updateSelectizeInput(session, "contenedores", selected = bc$contenedor, server = TRUE)
    } else {
      updateSelectizeInput(session, "contenedores", selected = head(bc$contenedor, 10), server = TRUE)
    }
  })
  
  observeEvent(input$add_cont, {
    bc <- base_contenedor()
    cont <- str_squish(input$contenedor_manual)
    if (is.null(cont) || cont == "") {
      showNotification("Digita un número de contenedor.", type = "warning")
      return()
    }
    if (!cont %in% bc$contenedor) {
      showNotification("Ese contenedor no existe dentro del rango de fechas seleccionado.", type = "error")
      return()
    }
    nuevos <- unique(c(input$contenedores, cont))
    updateSelectizeInput(session, "contenedores", selected = nuevos, server = TRUE)
    showNotification("Contenedor agregado a la selección.", type = "message")
  })
  
  resultados <- reactive({
    bc <- base_contenedor()
    sel <- input$contenedores
    validate(need(!is.null(sel) && length(sel) > 0, "Selecciona al menos 1 contenedor."))
    
    bc_sel <- bc %>% filter(contenedor %in% sel)
    
    n_cont <- nrow(bc_sel)
    total_val <- sum(bc_sel$total_valorizacion, na.rm = TRUE)
    
    pct_rec <- input$pct_recupero / 100
    pct_bas <- input$pct_basura / 100
    
    recupero_bruto <- total_val * pct_rec
    recupero_ajustado <- recupero_bruto * (1 - pct_bas)
    
    costo_camiones <- input$camiones * COSTO_CAMION
    costo_procesamiento <- n_cont * COSTO_PROC_CONT
    costo_total <- costo_camiones + costo_procesamiento
    
    recupero_post_costos <- recupero_ajustado - costo_total
    neto_sin_iva <- recupero_post_costos / (1 + IVA)
    
    list(
      bc_sel = bc_sel,
      n_cont = n_cont,
      total_val = total_val,
      recupero_bruto = recupero_bruto,
      recupero_ajustado = recupero_ajustado,
      costo_camiones = costo_camiones,
      costo_procesamiento = costo_procesamiento,
      costo_total = costo_total,
      recupero_post_costos = recupero_post_costos,
      neto_sin_iva = neto_sin_iva,
      pct_ajustado_val = if (total_val > 0) recupero_ajustado / total_val else NA_real_,
      pct_post_val     = if (total_val > 0) recupero_post_costos / total_val else NA_real_,
      pct_neto_val     = if (total_val > 0) neto_sin_iva / total_val else NA_real_
    )
  })
  
  output$promedio_contenedor <- renderText({
    r <- resultados()
    clp(mean(r$bc_sel$total_valorizacion, na.rm = TRUE))
  })
  
  output$tabla_resultados <- renderTable({
    r <- resultados()
    data.frame(
      Concepto = c(
        "Contenedores seleccionados",
        "Valorización total",
        "Recupero bruto (Valorización * %recupero)",
        "Recupero ajustado por basura",
        "Costo camiones",
        "Costo procesamiento (contenedor * $5.950)",
        "Costo total",
        "Recupero después de costos",
        "Neto SIN IVA (19%)",
        "Porc. recuperación vs valorización (ajustado)",
        "Porc. recuperación vs valorización (post costos)",
        "Porc. recuperación vs valorización (neto sin IVA)"
      ),
      Valor = c(
        r$n_cont,
        clp(r$total_val),
        clp(r$recupero_bruto),
        clp(r$recupero_ajustado),
        clp(r$costo_camiones),
        clp(r$costo_procesamiento),
        clp(r$costo_total),
        clp(r$recupero_post_costos),
        clp(r$neto_sin_iva),
        pct(r$pct_ajustado_val),
        pct(r$pct_post_val),
        pct(r$pct_neto_val)
      ),
      check.names = FALSE
    )
  }, striped = TRUE, bordered = TRUE, spacing = "s", width = "100%")
  
  output$tabla_detalle <- renderTable({
    r <- resultados()
    r$bc_sel %>%
      mutate(
        total_valorizacion = round(total_valorizacion, 0),
        primera_fecha = as.character(primera_fecha),
        ultima_fecha = as.character(ultima_fecha)
      )
  }, striped = TRUE, bordered = TRUE, spacing = "s", width = "100%")
  
  # ============================================================
  # DOCUMENTACIÓN (PDF + BPM + BPMN + PNG)
  # ============================================================
  output$docs_status <- renderUI({
    tagList(
      tags$ul(
        tags$li(if (file.exists(pdf_informe)) "✅ PDF informe encontrado" else paste0("❌ Falta: ", basename(pdf_informe))),
        tags$li(if (file.exists(bpm_bizagi))  "✅ Bizagi .bpm encontrado" else paste0("❌ Falta: ", basename(bpm_bizagi))),
        tags$li(if (file.exists(bpmn_file))   "✅ BPMN .bpmn encontrado" else paste0("❌ Falta: ", basename(bpmn_file))),
        tags$li(if (file.exists(png_out))     "✅ PNG generado (vista previa disponible)" else "ℹ️ PNG aún no generado")
      ),
      tags$small("Coloca los archivos en el Escritorio con estos nombres, o ajusta las variables en app.R.")
    )
  })
  
  observeEvent(input$open_pdf,  { if (!open_file_win(pdf_informe)) showNotification("No encontré el PDF.", type="error") })
  observeEvent(input$open_bpm,  { if (!open_file_win(bpm_bizagi))  showNotification("No encontré el .bpm.", type="error") })
  observeEvent(input$open_bpmn, { if (!open_file_win(bpmn_file))   showNotification("No encontré el .bpmn.", type="error") })
  
  observeEvent(input$export_bpmn_png, {
    if (!file.exists(bpmn_file)) {
      showNotification("No encontré el .bpmn en el Escritorio.", type = "error"); return()
    }
    cmd <- Sys.which("bpmn-to-image")
    if (!nzchar(cmd)) {
      showNotification("Falta 'bpmn-to-image'. Instala con: npm install -g bpmn-to-image", type = "error", duration = 10)
      return()
    }
    command <- sprintf('bpmn-to-image "%s:%s"', bpmn_file, png_out)
    status <- system(command)
    if (status == 0 && file.exists(png_out)) {
      showNotification("PNG generado en el Escritorio.", type = "message")
    } else {
      showNotification("No se pudo generar el PNG. Revisa Node/npm y bpmn-to-image.", type = "error", duration = 10)
    }
  })
  
  output$bpmn_preview <- renderUI({
    if (!file.exists(png_out)) {
      return(tags$div(style="color:#666;", "Aún no hay PNG. Presiona “Generar imagen PNG del BPMN”."))
    }
    www_dir <- file.path(tempdir(), "www")
    dir.create(www_dir, showWarnings = FALSE)
    file.copy(png_out, file.path(www_dir, "bpmn.png"), overwrite = TRUE)
    addResourcePath("docs", www_dir)
    tags$img(src = "docs/bpmn.png", style = "max-width:100%; height:auto; border:1px solid #ddd;")
  })
}

shinyApp(ui, server)





