import javafx.application.Application
import javafx.application.Platform
import javafx.geometry.Insets
import javafx.geometry.Pos
import javafx.scene.Scene
import javafx.scene.control.*
import javafx.scene.layout.*
import javafx.stage.FileChooser
import javafx.stage.Stage
import org.apache.poi.ss.usermodel.*
import java.io.File
import java.io.FileInputStream
import java.io.FileOutputStream
import java.util.*
import kotlin.concurrent.thread
import com.itextpdf.kernel.colors.ColorConstants
import com.itextpdf.kernel.colors.DeviceRgb
import com.itextpdf.kernel.pdf.PdfDocument
import com.itextpdf.kernel.pdf.PdfWriter
import com.itextpdf.layout.Document
import com.itextpdf.layout.element.Paragraph
import com.itextpdf.layout.element.Table
import com.itextpdf.layout.element.Cell
import com.itextpdf.layout.properties.UnitValue

class ExcelGraderGUI : Application() {

    private lateinit var filePathField: TextField
    private lateinit var browseButton: Button
    private lateinit var processButton: Button
    private lateinit var exportExcelButton: Button
    private lateinit var exportPdfButton: Button
    private lateinit var statusTextArea: TextArea
    private lateinit var progressBar: ProgressBar
    private lateinit var progressLabel: Label
    private lateinit var clearButton: Button
    private var selectedFile: File? = null
    private var processedWorkbook: Workbook? = null
    private var processedData: List<ProcessedRow> = emptyList()

    data class ProcessedRow(val rowNumber: Int, val name: String, val score: Double?, val grade: String)

    override fun start(primaryStage: Stage) {
        primaryStage.title = "Excel Grade Calculator"

        // Create main layout
        val mainLayout = BorderPane()
        mainLayout.padding = Insets(20.0)
        mainLayout.style = "-fx-background-color: #f5f5f5;"

        // Create top section with file selection
        val topSection = createFileSelectionSection()
        mainLayout.top = topSection

        // Create center section for status
        val centerSection = createStatusSection()
        mainLayout.center = centerSection

        // Create bottom section with action buttons
        val bottomSection = createBottomSection()
        mainLayout.bottom = bottomSection

        // Create scene
        val scene = Scene(mainLayout, 1000.0, 700.0)
        primaryStage.scene = scene

        // Apply CSS
        scene.stylesheets.add(createInlineStyle())

        primaryStage.show()
    }

    private fun createInlineStyle(): String {
        return "data:text/css," + """
            .title {
                -fx-font-size: 28px;
                -fx-font-weight: bold;
                -fx-text-fill: #2c3e50;
            }
            .subtitle {
                -fx-font-size: 14px;
                -fx-text-fill: #7f8c8d;
            }
            .section-title {
                -fx-font-size: 16px;
                -fx-font-weight: bold;
                -fx-text-fill: #34495e;
                -fx-padding: 0 0 10 0;
            }
            .button-primary {
                -fx-background-color: #3498db;
                -fx-text-fill: white;
                -fx-font-size: 14px;
                -fx-padding: 8 15 8 15;
                -fx-cursor: hand;
                -fx-background-radius: 4px;
            }
            .button-primary:hover {
                -fx-background-color: #2980b9;
            }
            .button-success {
                -fx-background-color: #27ae60;
                -fx-text-fill: white;
                -fx-font-size: 14px;
                -fx-font-weight: bold;
                -fx-padding: 10 20 10 20;
                -fx-cursor: hand;
                -fx-background-radius: 4px;
            }
            .button-success:hover {
                -fx-background-color: #229954;
            }
            .button-success:disabled {
                -fx-background-color: #95a5a6;
                -fx-cursor: default;
            }
            .button-excel {
                -fx-background-color: #1e8449;
                -fx-text-fill: white;
                -fx-font-size: 14px;
                -fx-font-weight: bold;
                -fx-padding: 10 20 10 20;
                -fx-cursor: hand;
                -fx-background-radius: 4px;
            }
            .button-excel:hover {
                -fx-background-color: #0b5e2e;
            }
            .button-pdf {
                -fx-background-color: #e67e22;
                -fx-text-fill: white;
                -fx-font-size: 14px;
                -fx-font-weight: bold;
                -fx-padding: 10 20 10 20;
                -fx-cursor: hand;
                -fx-background-radius: 4px;
            }
            .button-pdf:hover {
                -fx-background-color: #d35400;
            }
            .button-clear {
                -fx-background-color: #e74c3c;
                -fx-text-fill: white;
                -fx-font-size: 12px;
                -fx-padding: 5 10 5 10;
                -fx-cursor: hand;
                -fx-background-radius: 4px;
            }
            .button-clear:hover {
                -fx-background-color: #c0392b;
            }
            .status-area {
                -fx-font-family: 'Consolas', monospace;
                -fx-font-size: 12px;
                -fx-background-color: #f8f9fa;
                -fx-border-color: #dee2e6;
                -fx-border-radius: 4px;
            }
            .progress-label {
                -fx-font-size: 12px;
                -fx-text-fill: #6c757d;
            }
            .text-field {
                -fx-pref-height: 35px;
                -fx-font-size: 14px;
                -fx-border-color: #ced4da;
                -fx-border-radius: 4px;
                -fx-padding: 5 10 5 10;
            }
            .text-field:focused {
                -fx-border-color: #3498db;
            }
        """.trimIndent()
    }

    private fun createFileSelectionSection(): VBox {
        val vbox = VBox(10.0)
        vbox.padding = Insets(0.0, 0.0, 20.0, 0.0)

        val titleLabel = Label("Excel Grade Calculator")
        titleLabel.styleClass.add("title")

        val subtitleLabel = Label("Automatically calculate grades from scores in Excel files")
        subtitleLabel.styleClass.add("subtitle")

        val fileSelectionBox = HBox(10.0)
        fileSelectionBox.alignment = Pos.CENTER_LEFT

        filePathField = TextField()
        filePathField.promptText = "Select an Excel file..."
        filePathField.isEditable = false
        HBox.setHgrow(filePathField, Priority.ALWAYS)

        browseButton = Button("📁 Browse")
        browseButton.styleClass.add("button-primary")
        browseButton.setOnAction { browseFile() }

        clearButton = Button("🗑️ Clear")
        clearButton.styleClass.add("button-clear")
        clearButton.setOnAction { clearStatus() }

        fileSelectionBox.children.addAll(filePathField, browseButton, clearButton)

        vbox.children.addAll(titleLabel, subtitleLabel, fileSelectionBox)
        return vbox
    }

    private fun createStatusSection(): VBox {
        val vbox = VBox(10.0)
        VBox.setVgrow(vbox, Priority.ALWAYS)

        val statusLabel = Label("Processing Status")
        statusLabel.styleClass.add("section-title")

        statusTextArea = TextArea()
        statusTextArea.isEditable = false
        statusTextArea.prefHeight = 400.0
        statusTextArea.styleClass.add("status-area")
        VBox.setVgrow(statusTextArea, Priority.ALWAYS)

        val progressBox = VBox(5.0)
        progressBar = ProgressBar(0.0)
        progressBar.prefWidth = Double.MAX_VALUE
        progressBar.isVisible = false

        progressLabel = Label("")
        progressLabel.styleClass.add("progress-label")

        progressBox.children.addAll(progressBar, progressLabel)

        vbox.children.addAll(statusLabel, statusTextArea, progressBox)
        return vbox
    }

    private fun createBottomSection(): VBox {
        val vbox = VBox(15.0)
        vbox.padding = Insets(20.0, 0.0, 0.0, 0.0)

        // Button container
        val buttonContainer = HBox(15.0)
        buttonContainer.alignment = Pos.CENTER

        processButton = Button("🔄 Process & Calculate Grades")
        processButton.styleClass.add("button-success")
        processButton.prefWidth = 250.0
        processButton.setOnAction { processExcelFile() }

        exportExcelButton = Button("📊 Export to Excel")
        exportExcelButton.styleClass.add("button-excel")
        exportExcelButton.prefWidth = 180.0
        exportExcelButton.isDisable = true
        exportExcelButton.setOnAction { exportToExcel() }

        exportPdfButton = Button("📄 Export to PDF")
        exportPdfButton.styleClass.add("button-pdf")
        exportPdfButton.prefWidth = 180.0
        exportPdfButton.isDisable = true
        exportPdfButton.setOnAction { exportToPdf() }

        buttonContainer.children.addAll(processButton, exportExcelButton, exportPdfButton)

        vbox.children.add(buttonContainer)
        return vbox
    }

    private fun browseFile() {
        val fileChooser = FileChooser()
        fileChooser.title = "Select Excel File"
        fileChooser.extensionFilters.addAll(
            FileChooser.ExtensionFilter("Excel Files", "*.xlsx", "*.xls"),
            FileChooser.ExtensionFilter("All Files", "*.*")
        )

        val file = fileChooser.showOpenDialog(null)
        if (file != null) {
            selectedFile = file
            filePathField.text = file.absolutePath
            appendStatus("✓ File selected: ${file.name}")
            appendStatus("  Path: ${file.parent}")
            // Reset export buttons
            exportExcelButton.isDisable = true
            exportPdfButton.isDisable = true
            processedWorkbook = null
            processedData = emptyList()
        }
    }

    private fun clearStatus() {
        statusTextArea.clear()
        appendStatus("Status cleared. Ready for new file selection.")
    }

    private fun processExcelFile() {
        val file = selectedFile
        if (file == null) {
            showAlert("No File Selected", "Please select an Excel file first.", Alert.AlertType.WARNING)
            return
        }

        // Disable UI elements during processing
        processButton.isDisable = true
        browseButton.isDisable = true
        clearButton.isDisable = true
        exportExcelButton.isDisable = true
        exportPdfButton.isDisable = true
        progressBar.isVisible = true
        progressBar.progress = 0.0
        progressLabel.text = "Initializing..."

        // Process in background thread
        thread {
            try {
                processExcelFileInBackground(file)
            } catch (e: Exception) {
                Platform.runLater {
                    showAlert("Error", "Failed to process file:\n${e.message}", Alert.AlertType.ERROR)
                    appendStatus("❌ ERROR: ${e.message}")
                    e.printStackTrace()
                }
            } finally {
                Platform.runLater {
                    processButton.isDisable = false
                    browseButton.isDisable = false
                    clearButton.isDisable = false
                    progressBar.isVisible = false
                    progressLabel.text = ""
                }
            }
        }
    }

    private fun processExcelFileInBackground(file: File) {
        fun separator() = "-".repeat(50)

        Platform.runLater {
            appendStatus("\n" + separator())
            appendStatus("Starting to process: ${file.name}")
            appendStatus(separator())
            progressBar.progress = 0.1
        }

        FileInputStream(file).use { fileInputStream ->
            val workbook = WorkbookFactory.create(fileInputStream)
            val sheet = workbook.getSheetAt(0)

            Platform.runLater {
                appendStatus("✓ Worksheet: ${sheet.sheetName}")
                appendStatus("✓ Total rows: ${sheet.lastRowNum}")
                progressBar.progress = 0.2
            }

            // Find column indices
            val headerRow = sheet.getRow(0) ?: throw Exception("No header row found")
            var nameColIndex = -1
            var scoreColIndex = -1
            var gradeColIndex = -1

            for (i in 0 until headerRow.lastCellNum.toInt()) {
                val cell = headerRow.getCell(i)
                if (cell != null) {
                    val cellValue = cell.stringCellValue.lowercase(Locale.getDefault())
                    when {
                        cellValue.contains("name") -> nameColIndex = i
                        cellValue.contains("score") -> scoreColIndex = i
                        cellValue.contains("grade") -> gradeColIndex = i
                    }
                }
            }

            if (nameColIndex == -1 || scoreColIndex == -1 || gradeColIndex == -1) {
                val missingColumns = mutableListOf<String>()
                if (nameColIndex == -1) missingColumns.add("'Name'")
                if (scoreColIndex == -1) missingColumns.add("'Score'")
                if (gradeColIndex == -1) missingColumns.add("'Grade'")
                throw Exception("Missing required columns: ${missingColumns.joinToString(", ")}")
            }

            Platform.runLater {
                appendStatus("✓ Found columns:")
                appendStatus("  • Name column: Column ${nameColIndex + 1}")
                appendStatus("  • Score column: Column ${scoreColIndex + 1}")
                appendStatus("  • Grade column: Column ${gradeColIndex + 1}")
                progressBar.progress = 0.3
            }

            // Process each row and collect data
            val processedRows = mutableListOf<ProcessedRow>()
            var rowCount = 0
            var processedCount = 0
            var invalidScores = 0
            val totalRows = sheet.lastRowNum

            for (i in 1..totalRows) {
                val row = sheet.getRow(i) ?: continue
                rowCount++

                val progress = 0.3 + (0.5 * (i.toDouble() / totalRows.toDouble()))
                Platform.runLater {
                    progressBar.progress = progress
                    progressLabel.text = "Processing row $i of $totalRows (${(progress * 100).toInt()}%)"
                }

                val nameCell = row.getCell(nameColIndex)
                val scoreCell = row.getCell(scoreColIndex)

                if (nameCell == null || scoreCell == null) {
                    appendStatus("⚠ Warning: Row ${i + 1} - missing name or score, skipping")
                    continue
                }

                val name = try {
                    nameCell.stringCellValue
                } catch (e: Exception) {
                    "Unknown"
                }

                val scoreValue = when (scoreCell.cellType) {
                    CellType.NUMERIC -> scoreCell.numericCellValue
                    CellType.STRING -> {
                        try {
                            scoreCell.stringCellValue.toDouble()
                        } catch (e: NumberFormatException) {
                            null
                        }
                    }
                    else -> null
                }

                val grade = if (scoreValue == null) {
                    invalidScores++
                    "Invalid"
                } else {
                    when {
                        scoreValue >= 90.0 -> "A"
                        scoreValue >= 80.0 -> "B"
                        scoreValue >= 70.0 -> "C"
                        scoreValue >= 60.0 -> "D"
                        else -> "F"
                    }
                }

                // Write grade to workbook
                var gradeCell = row.getCell(gradeColIndex)
                if (gradeCell == null) {
                    gradeCell = row.createCell(gradeColIndex)
                }
                gradeCell.setCellValue(grade)

                processedRows.add(ProcessedRow(i + 1, name, scoreValue, grade))
                processedCount++

                if (processedCount % 50 == 0 && processedCount > 0) {
                    Platform.runLater {
                        appendStatus("  • Processed $processedCount rows...")
                    }
                }
            }

            Platform.runLater {
                appendStatus("\n✓ Processing complete!")
                appendStatus("📊 Statistics:")
                appendStatus("  • Total rows processed: $processedCount")
                appendStatus("  • Invalid scores: $invalidScores")
                progressBar.progress = 0.9
            }

            // Store processed data for export
            processedWorkbook = workbook
            processedData = processedRows

            Platform.runLater {
                appendStatus("\n✅ Grades calculated successfully!")
                appendStatus("💡 You can now export the results:")
                appendStatus("  • Click 'Export to Excel' to save as Excel file")
                appendStatus("  • Click 'Export to PDF' to save as PDF report")
                progressBar.progress = 1.0

                // Enable export buttons
                exportExcelButton.isDisable = false
                exportPdfButton.isDisable = false

                showAlert(
                    "Processing Complete",
                    "✅ Grades calculated successfully!\n\n" +
                            "📊 Statistics:\n" +
                            "  • Processed: $processedCount students\n" +
                            "  • Invalid scores: $invalidScores\n\n" +
                            "Click 'Export to Excel' or 'Export to PDF' to save your results.",
                    Alert.AlertType.INFORMATION
                )
            }
        }
    }

    private fun exportToExcel() {
        val workbook = processedWorkbook
        if (workbook == null) {
            showAlert("No Data", "Please process a file first.", Alert.AlertType.WARNING)
            return
        }

        val fileChooser = FileChooser()
        fileChooser.title = "Save Excel File"
        val originalName = selectedFile?.nameWithoutExtension ?: "report"
        fileChooser.initialFileName = "graded_$originalName.xlsx"
        fileChooser.extensionFilters.add(FileChooser.ExtensionFilter("Excel Files", "*.xlsx"))

        val file = fileChooser.showSaveDialog(null)
        if (file != null) {
            try {
                FileOutputStream(file).use { fileOut ->
                    workbook.write(fileOut)
                }
                appendStatus("\n✅ Excel file exported successfully!")
                appendStatus("  Saved to: ${file.absolutePath}")
                showAlert("Export Successful", "Excel file saved to:\n${file.absolutePath}", Alert.AlertType.INFORMATION)
            } catch (e: Exception) {
                showAlert("Export Failed", "Failed to save Excel file:\n${e.message}", Alert.AlertType.ERROR)
                appendStatus("❌ Export failed: ${e.message}")
            }
        }
    }

    private fun exportToPdf() {
        if (processedData.isEmpty()) {
            showAlert("No Data", "Please process a file first.", Alert.AlertType.WARNING)
            return
        }

        val fileChooser = FileChooser()
        fileChooser.title = "Save PDF Report"
        val originalName = selectedFile?.nameWithoutExtension ?: "report"
        fileChooser.initialFileName = "grade_report_$originalName.pdf"
        fileChooser.extensionFilters.add(FileChooser.ExtensionFilter("PDF Files", "*.pdf"))

        val file = fileChooser.showSaveDialog(null)
        if (file != null) {
            try {
                generatePdfReport(file)
                appendStatus("\n✅ PDF report exported successfully!")
                appendStatus("  Saved to: ${file.absolutePath}")
                showAlert("Export Successful", "PDF report saved to:\n${file.absolutePath}", Alert.AlertType.INFORMATION)
            } catch (e: Exception) {
                showAlert("Export Failed", "Failed to save PDF file:\n${e.message}", Alert.AlertType.ERROR)
                appendStatus("❌ Export failed: ${e.message}")
                e.printStackTrace()
            }
        }
    }

    private fun generatePdfReport(file: File) {
        val writer = PdfWriter(file)
        val pdfDoc = PdfDocument(writer)
        val document = Document(pdfDoc)

        // Add title - using Float values explicitly
        document.add(Paragraph("Grade Report").setFontSize(20f).setBold())
        document.add(Paragraph("Generated: ${Date()}").setFontSize(10f))
        document.add(Paragraph("Source File: ${selectedFile?.name ?: "Unknown"}").setFontSize(10f))
        document.add(Paragraph(" "))

        // Create table with 4 columns
        val table = Table(4)
        table.setWidth(UnitValue.createPercentValue(100f))

        // Add headers
        val headers = listOf("Row", "Name", "Score", "Grade")
        headers.forEach { header ->
            table.addCell(Cell().add(Paragraph(header).setBold()))
        }

        // Add data
        processedData.forEach { row ->
            table.addCell(Cell().add(Paragraph(row.rowNumber.toString())))
            table.addCell(Cell().add(Paragraph(row.name)))
            table.addCell(Cell().add(Paragraph(row.score?.toString() ?: "Invalid")))

            // Create grade cell with color using DeviceRgb to avoid color constant issues
            val gradeCell = Cell().add(Paragraph(row.grade))
            when (row.grade) {
                "A" -> gradeCell.setBackgroundColor(DeviceRgb(76, 175, 80))  // Green
                "B" -> gradeCell.setBackgroundColor(DeviceRgb(139, 195, 74)) // Light Green
                "C" -> gradeCell.setBackgroundColor(DeviceRgb(255, 235, 59))  // Yellow
                "D" -> gradeCell.setBackgroundColor(DeviceRgb(255, 152, 0))   // Orange
                "F" -> gradeCell.setBackgroundColor(DeviceRgb(244, 67, 54))   // Red
                else -> gradeCell.setBackgroundColor(DeviceRgb(158, 158, 158)) // Gray
            }
            table.addCell(gradeCell)
        }

        document.add(table)

        // Add statistics
        document.add(Paragraph(" "))
        document.add(Paragraph("Statistics:").setBold())
        val gradeCounts = processedData.groupBy { it.grade }.mapValues { it.value.size }
        gradeCounts.forEach { (grade, count) ->
            document.add(Paragraph("  • Grade $grade: $count students"))
        }

        // Add average score
        val validScores = processedData.mapNotNull { it.score }
        if (validScores.isNotEmpty()) {
            val average = validScores.average()
            document.add(Paragraph(" "))
            document.add(Paragraph("Average Score: ${String.format("%.2f", average)}").setBold())
        }

        document.close()
    }

    private fun appendStatus(message: String) {
        Platform.runLater {
            statusTextArea.appendText("$message\n")
            statusTextArea.selectPositionCaret(statusTextArea.length)
            statusTextArea.deselect()
        }
    }

    private fun showAlert(title: String, message: String, type: Alert.AlertType = Alert.AlertType.INFORMATION) {
        Platform.runLater {
            val alert = Alert(type)
            alert.title = title
            alert.headerText = null
            alert.contentText = message
            alert.showAndWait()
        }
    }
}

fun main() {
    Application.launch(ExcelGraderGUI::class.java)
}