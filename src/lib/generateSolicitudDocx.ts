import JSZip from "jszip"

type RequirementState = Record<
  string,
  { checked: boolean; quantity: string; details: string }
>

type FormState = {
  area: string
  eventDate: string
  startTime: string
  endTime: string
  eventName: string
  eventScope: "Interno" | "Externo"
  location: string
  attendees: string
  responsibleName: string
  responsibleArea: string
  parkingRequired: boolean
  parkingCount: string
  setupType: string
  setupOther: string
  serviceSpecs: string
}

type PhysicalRequirement = {
  key: string
  label: string
  hasQuantity?: boolean
  quantityLabel?: string
  hasText?: boolean
}

type RequirementRow = {
  label: string
  quantity: string
  details: string
}

const TEMPLATE_URL = "/solicitud-servicios-template.docx"
const BLANK_VALUE = "No especificado"
const PRIMARY_FILL = "D9E2F3"
const SECONDARY_FILL = "F4F6F8"
const BORDER_COLOR = "9AA5B1"
const TEXT_DARK = "1F2937"

function escapeXml(value: string) {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;")
}

function normalizeValue(value?: string) {
  const trimmed = value?.trim()
  return trimmed ? trimmed : BLANK_VALUE
}

function formatDate(value: string) {
  if (!value) return BLANK_VALUE
  const [year, month, day] = value.split("-")
  return `${day}/${month}/${year}`
}

function paragraphXml(
  text: string,
  options?: {
    bold?: boolean
    center?: boolean
    size?: number
    color?: string
    spacingAfter?: number
    spacingBefore?: number
  }
) {
  const alignment = options?.center ? '<w:jc w:val="center"/>' : ""
  const bold = options?.bold ? "<w:b/>" : ""
  const size = options?.size ?? 22
  const color = options?.color ? `<w:color w:val="${options.color}"/>` : ""
  const spacingAfter = options?.spacingAfter ?? 120
  const spacingBefore = options?.spacingBefore ?? 0

  return `
    <w:p>
      <w:pPr>
        ${alignment}
        <w:spacing w:before="${spacingBefore}" w:after="${spacingAfter}"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          ${bold}
          ${color}
          <w:sz w:val="${size}"/>
          <w:szCs w:val="${size}"/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(text)}</w:t>
      </w:r>
    </w:p>
  `
}

function sectionTitleXml(title: string, subtitle?: string) {
  return `
    <w:p>
      <w:pPr>
        <w:spacing w:before="120" w:after="100"/>
        <w:shd w:fill="${PRIMARY_FILL}" w:val="clear"/>
        <w:ind w:left="90" w:right="90"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:b/>
          <w:color w:val="${TEXT_DARK}"/>
          <w:sz w:val="24"/>
          <w:szCs w:val="24"/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(title)}</w:t>
      </w:r>
    </w:p>
    ${
      subtitle
        ? paragraphXml(subtitle, {
            size: 19,
            color: "5B6572",
            spacingAfter: 140,
          })
        : ""
    }
  `
}

function cellParagraphXml(
  text: string,
  options?: { bold?: boolean; size?: number; color?: string }
) {
  const bold = options?.bold ? "<w:b/>" : ""
  const size = options?.size ?? 21
  const color = options?.color ? `<w:color w:val="${options.color}"/>` : ""

  return `
    <w:p>
      <w:pPr>
        <w:spacing w:after="0"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          ${bold}
          ${color}
          <w:sz w:val="${size}"/>
          <w:szCs w:val="${size}"/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(text)}</w:t>
      </w:r>
    </w:p>
  `
}

function tableCellXml({
  content,
  width,
  fill,
  bold,
}: {
  content: string
  width: number
  fill?: string
  bold?: boolean
}) {
  return `
    <w:tc>
      <w:tcPr>
        <w:tcW w:w="${width}" w:type="dxa"/>
        <w:tcBorders>
          <w:top w:val="single" w:sz="8" w:color="${BORDER_COLOR}"/>
          <w:left w:val="single" w:sz="8" w:color="${BORDER_COLOR}"/>
          <w:bottom w:val="single" w:sz="8" w:color="${BORDER_COLOR}"/>
          <w:right w:val="single" w:sz="8" w:color="${BORDER_COLOR}"/>
        </w:tcBorders>
        ${fill ? `<w:shd w:fill="${fill}" w:val="clear"/>` : ""}
        <w:tcMar>
          <w:top w:w="120" w:type="dxa"/>
          <w:left w:w="120" w:type="dxa"/>
          <w:bottom w:w="120" w:type="dxa"/>
          <w:right w:w="120" w:type="dxa"/>
        </w:tcMar>
        <w:vAlign w:val="center"/>
      </w:tcPr>
      ${
        content.includes("<w:p")
          ? content
          : cellParagraphXml(content, {
              bold,
              color: bold ? TEXT_DARK : undefined,
            })
      }
    </w:tc>
  `
}

function tableXml(rows: Array<Array<{ content: string; width: number; fill?: string; bold?: boolean }>>) {
  return `
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="0" w:type="auto"/>
        <w:tblLayout w:type="fixed"/>
        <w:tblBorders>
          <w:top w:val="single" w:sz="8" w:color="${BORDER_COLOR}"/>
          <w:left w:val="single" w:sz="8" w:color="${BORDER_COLOR}"/>
          <w:bottom w:val="single" w:sz="8" w:color="${BORDER_COLOR}"/>
          <w:right w:val="single" w:sz="8" w:color="${BORDER_COLOR}"/>
          <w:insideH w:val="single" w:sz="8" w:color="${BORDER_COLOR}"/>
          <w:insideV w:val="single" w:sz="8" w:color="${BORDER_COLOR}"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid>
        ${rows[0].map((cell) => `<w:gridCol w:w="${cell.width}"/>`).join("")}
      </w:tblGrid>
      ${rows
        .map(
          (row) => `
            <w:tr>
              ${row
                .map((cell) =>
                  tableCellXml({
                    content: cell.content,
                    width: cell.width,
                    fill: cell.fill,
                    bold: cell.bold,
                  })
                )
                .join("")}
            </w:tr>
          `
        )
        .join("")}
    </w:tbl>
    ${paragraphXml("", { spacingAfter: 80 })}
  `
}

function infoTableXml(rows: Array<[string, string]>) {
  const tableRows = rows.map(([label, value], index) => [
    { content: label, width: 3000, fill: index % 2 === 0 ? SECONDARY_FILL : "FFFFFF", bold: true },
    { content: value, width: 6500, fill: "FFFFFF" },
  ])

  return tableXml(tableRows)
}

function requirementRows(
  requirements: RequirementState,
  physicalRequirements: readonly PhysicalRequirement[]
) {
  const selected = physicalRequirements
    .filter((requirement) => requirements[requirement.key]?.checked)
    .map((requirement) => {
      const item = requirements[requirement.key]
      return {
        label: requirement.label,
        quantity: item.quantity.trim() || "Sí",
        details: item.details.trim() || "Solicitado sin especificación adicional",
      }
    })

  return selected.length > 0
    ? selected
    : [
        {
          label: BLANK_VALUE,
          quantity: "-",
          details: "No se capturaron requerimientos físicos.",
        },
      ]
}

function requirementsTableXml(rows: RequirementRow[]) {
  return tableXml([
    [
      { content: "Elemento", width: 3600, fill: PRIMARY_FILL, bold: true },
      { content: "Cantidad / Marca", width: 1900, fill: PRIMARY_FILL, bold: true },
      { content: "Especificación", width: 4000, fill: PRIMARY_FILL, bold: true },
    ],
    ...rows.map((row, index) => [
      { content: row.label, width: 3600, fill: index % 2 === 0 ? "FFFFFF" : SECONDARY_FILL },
      { content: row.quantity, width: 1900, fill: index % 2 === 0 ? "FFFFFF" : SECONDARY_FILL },
      { content: row.details, width: 4000, fill: index % 2 === 0 ? "FFFFFF" : SECONDARY_FILL },
    ]),
  ])
}

function noteBoxXml(title: string, lines: string[]) {
  const content = lines
    .map((line) => cellParagraphXml(line, { size: 21 }))
    .join("")

  return tableXml([
    [{ content: title, width: 9500, fill: PRIMARY_FILL, bold: true }],
    [{ content, width: 9500, fill: "FFFFFF" }],
  ])
}

function signatureTableXml() {
  return tableXml([
    [
      {
        content: `${cellParagraphXml("RECIBIÓ", { bold: true })}${paragraphXml(
          "______________________________",
          { center: true, spacingBefore: 200, spacingAfter: 60 }
        )}${paragraphXml("NOMBRE, FIRMA, FECHA Y HORA", {
          center: true,
          size: 18,
          spacingAfter: 40,
        })}${paragraphXml("ADMINISTRACIÓN", {
          center: true,
          size: 18,
          bold: true,
          spacingAfter: 0,
        })}`,
        width: 4750,
        fill: "FFFFFF",
      },
      {
        content: `${cellParagraphXml("SOLICITANTE", { bold: true })}${paragraphXml(
          "______________________________",
          { center: true, spacingBefore: 200, spacingAfter: 60 }
        )}${paragraphXml("NOMBRE Y FIRMA", {
          center: true,
          size: 18,
          spacingAfter: 40,
        })}${paragraphXml("PERSONA QUE SOLICITA", {
          center: true,
          size: 18,
          bold: true,
          spacingAfter: 0,
        })}`,
        width: 4750,
        fill: "FFFFFF",
      },
    ],
  ])
}

function buildDocumentXml(
  templateDocumentXml: string,
  form: FormState,
  requirements: RequirementState,
  physicalRequirements: readonly PhysicalRequirement[]
) {
  const bodyOpenMatch = templateDocumentXml.match(/(<\?xml[\s\S]*?<w:body>)/)
  const sectPrMatch = templateDocumentXml.match(/(<w:sectPr[\s\S]*<\/w:sectPr>)/)

  if (!bodyOpenMatch || !sectPrMatch) {
    throw new Error("No se pudo leer la estructura base de la plantilla.")
  }

  const setupValue =
    form.setupType === "Otro"
      ? `Otro - ${normalizeValue(form.setupOther)}`
      : normalizeValue(form.setupType)

  const parkingValue = form.parkingRequired
    ? `Sí. Personas con acceso: ${normalizeValue(form.parkingCount)}`
    : "No"

  const content = [
    paragraphXml("SOLICITUD DE SERVICIOS", {
      bold: true,
      center: true,
      size: 28,
      spacingAfter: 180,
    }),
    infoTableXml([["Área", normalizeValue(form.area)]]),
    sectionTitleXml("DATOS DEL EVENTO"),
    infoTableXml([
      ["Fecha del evento", formatDate(form.eventDate)],
      ["Hora de inicio", normalizeValue(form.startTime)],
      ["Hora de término", normalizeValue(form.endTime)],
      [
        "Nombre del evento (Interno o externo)",
        `${normalizeValue(form.eventName)} - ${form.eventScope}`,
      ],
      ["Lugar", normalizeValue(form.location)],
      ["Número de personas", normalizeValue(form.attendees)],
      ["Nombre del Responsable", normalizeValue(form.responsibleName)],
      ["Área responsable del evento", normalizeValue(form.responsibleArea)],
      [
        "Estacionamiento",
        parkingValue,
      ],
    ]),
    sectionTitleXml(
      "REQUERIMIENTOS FÍSICOS",
      "Seleccione la opción deseada."
    ),
    infoTableXml([["Tipo de acomodo", setupValue]]),
    requirementsTableXml(requirementRows(requirements, physicalRequirements)),
    sectionTitleXml("REQUERIMIENTOS DE SERVICIO Y MANTENIMIENTO"),
    noteBoxXml(
      "Especificaciones",
      normalizeValue(form.serviceSpecs).split(/\r?\n/)
    ),
    signatureTableXml(),
  ].join("")

  return `${bodyOpenMatch[1]}${content}${sectPrMatch[1]}</w:body></w:document>`
}

export async function generateSolicitudDocx(params: {
  form: FormState
  requirements: RequirementState
  physicalRequirements: readonly PhysicalRequirement[]
}) {
  const response = await fetch(TEMPLATE_URL)

  if (!response.ok) {
    throw new Error("No fue posible cargar la plantilla del documento.")
  }

  const templateBuffer = await response.arrayBuffer()
  const zip = await JSZip.loadAsync(templateBuffer)
  const templateDocumentXml = await zip.file("word/document.xml")?.async("string")

  if (!templateDocumentXml) {
    throw new Error("La plantilla no contiene word/document.xml.")
  }

  zip.file(
    "word/document.xml",
    buildDocumentXml(
      templateDocumentXml,
      params.form,
      params.requirements,
      params.physicalRequirements
    )
  )

  const blob = await zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  })

  const safeName = normalizeValue(params.form.eventName)
    .replace(/[^\w\s-]/g, "")
    .trim()
    .replace(/\s+/g, "-")
    .toLowerCase()

  const url = URL.createObjectURL(blob)
  const link = document.createElement("a")

  link.href = url
  link.download = `solicitud-servicios-${safeName || "evento"}-${params.form.eventDate || "sin-fecha"}.docx`
  link.click()

  URL.revokeObjectURL(url)
}

export type { FormState, PhysicalRequirement, RequirementState }
