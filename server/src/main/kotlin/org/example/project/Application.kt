package org.example.project

import io.ktor.server.application.*
import io.ktor.server.engine.*
import io.ktor.server.netty.*
import io.ktor.server.request.*
import io.ktor.server.response.*
import io.ktor.server.routing.*
import io.ktor.server.plugins.contentnegotiation.*
import io.ktor.serialization.jackson.*
import io.ktor.http.*
import io.ktor.http.content.forEachPart
import io.ktor.http.content.streamProvider
import org.apache.poi.xssf.usermodel.XSSFWorkbook
import technology.tabula.ObjectExtractor
import technology.tabula.Page
import org.apache.pdfbox.pdmodel.PDDocument
import java.io.File
import java.io.FileInputStream
import java.io.FileOutputStream


fun main() {
    val port = System.getenv("PORT")?.toInt() ?: 8080
    embeddedServer(Netty, port = port, host = "0.0.0.0", module = Application::module)
        .start(wait = true) }

fun Application.module() {
    install(ContentNegotiation) { jackson() }

    routing {
        post("/upload-pdf") {
            val multipart = call.receiveMultipart()
            var excelFile: File? = null

            multipart.forEachPart { part ->
                if (part is io.ktor.http.content.PartData.FileItem) {
                    val fileBytes = part.streamProvider().readBytes()
                    val tempPdf = File.createTempFile("upload", ".pdf")
                    tempPdf.writeBytes(fileBytes)
                    excelFile = convertPdfToExcel(tempPdf)
                }
                part.dispose()
            }

            if (excelFile != null) {
                call.response.header(
                    HttpHeaders.ContentDisposition,
                    ContentDisposition.Attachment.withParameter(
                        ContentDisposition.Parameters.FileName, excelFile!!.name
                    ).toString()
                )
                call.respondFile(excelFile!!)
            } else {
                call.respond(HttpStatusCode.BadRequest, "No PDF uploaded")
            }
        }

        get("/") {
            call.respondText("Ktor PDF-to-Excel server running...")
        }
    }
}

fun convertPdfToExcel(pdfFile: File): File {
    PDDocument.load(FileInputStream(pdfFile)).use { document ->
        val extractor = ObjectExtractor(document)
        val basicAlgorithm = technology.tabula.extractors.BasicExtractionAlgorithm()
        val workbook = XSSFWorkbook()
        val sheet = workbook.createSheet("Statement")

        // Header row without "Details" and "Ref No./Cheque No"
        val header = sheet.createRow(0)
        header.createCell(0).setCellValue("Date")
        header.createCell(1).setCellValue("Debit")
        header.createCell(2).setCellValue("Credit")
        header.createCell(3).setCellValue("Balance")

        var rowIndex = 1

        for (pageIndex in 1..document.numberOfPages) {
            val page: Page = extractor.extract(pageIndex)
            val tables = basicAlgorithm.extract(page)

            for (table in tables) {
                for (row in table.rows) {
                    val cells = row.map {
                        it.text
                            .replace("\u00A0", " ")
                            .replace(Regex("^\\s+"), "")
                    }
                    if (cells.isEmpty()) continue

                    // Skip PDF header row
                    if (cells.any { it.equals("Date", true) } && cells.any { it.equals("Balance", true) }) {
                        continue
                    }

                    val date = fixFirstChar(cells.getOrNull(0) ?: "")
                    val debit = fixFirstChar(cells.getOrNull(3) ?: "")
                    val credit = fixFirstChar(cells.getOrNull(4) ?: "")
                    val balance = fixFirstChar(cells.getOrNull(5) ?: "")

                    if (date.isNotBlank() && balance.isNotBlank()) {
                        val excelRow = sheet.createRow(rowIndex++)
                        excelRow.createCell(0).setCellValue(date)
                        excelRow.createCell(1).setCellValue(debit)
                        excelRow.createCell(2).setCellValue(credit)
                        excelRow.createCell(3).setCellValue(balance)
                    }
                }
            }
        }

        for (i in 0..3) {
            sheet.autoSizeColumn(i)
        }

        val excelFile = File.createTempFile("statement", ".xlsx")
        FileOutputStream(excelFile).use { workbook.write(it) }
        workbook.close()
        return excelFile
    }
}

/**
 * Fixes missing capital letter cases but does NOT modify numbers.
 */
fun fixFirstChar(value: String): String {
    if (value.isBlank()) return value

    // If first letter should be uppercase (likely a word)
    if (value.length > 2 && value[0].isLowerCase()) {
        val firstUpper = value[0].uppercaseChar()
        return "$firstUpper${value.substring(1)}"
    }

    return value
}
