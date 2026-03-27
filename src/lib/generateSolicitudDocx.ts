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

const TEMPLATE_URL = "/solicitud-servicios-template.docx"
const BLANK_VALUE = "No especificado"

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

function paragraphXml(text: string, options?: { bold?: boolean; center?: boolean }) {
  const alignment = options?.center ? '<w:jc w:val="center"/>' : ""
  const bold = options?.bold ? "<w:b/>" : ""

  return `
    <w:p>
      <w:pPr>
        ${alignment}
        <w:spacing w:after="120"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          ${bold}
          <w:sz w:val="22"/>
          <w:szCs w:val="22"/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(text)}</w:t>
      </w:r>
    </w:p>
  `
}

function fieldXml(label: string, value: string) {
  return `
    <w:p>
      <w:pPr>
        <w:spacing w:after="80"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:b/>
          <w:sz w:val="22"/>
          <w:szCs w:val="22"/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(label)}: </w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:sz w:val="22"/>
          <w:szCs w:val="22"/>
        </w:rPr>
        <w:t xml:space="preserve">${escapeXml(value)}</w:t>
      </w:r>
    </w:p>
  `
}

function multilineFieldXml(label: string, lines: string[]) {
  return `
    <w:p>
      <w:pPr>
        <w:spacing w:after="80"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:b/>
          <w:sz w:val="22"/>
          <w:szCs w:val="22"/>
        </w:rPr>
        <w:t>${escapeXml(label)}:</w:t>
      </w:r>
    </w:p>
    ${lines.map((line) => paragraphXml(`- ${line}`)).join("")}
  `
}

function formatRequirementList(
  requirements: RequirementState,
  physicalRequirements: readonly PhysicalRequirement[]
) {
  const selected = physicalRequirements
    .filter((requirement) => requirements[requirement.key]?.checked)
    .map((requirement) => {
      const item = requirements[requirement.key]
      const details: string[] = []

      if (item.quantity.trim()) {
        details.push(
          `${requirement.quantityLabel ?? "Cantidad"}: ${item.quantity.trim()}`
        )
      }

      if (item.details.trim()) {
        details.push(item.details.trim())
      }

      return details.length > 0
        ? `${requirement.label} (${details.join(" | ")})`
        : requirement.label
    })

  return selected.length > 0 ? selected : [BLANK_VALUE]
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
    paragraphXml("SOLICITUD DE SERVICIOS", { bold: true, center: true }),
    fieldXml("Área", normalizeValue(form.area)),
    paragraphXml("DATOS DEL EVENTO", { bold: true }),
    fieldXml("Fecha del evento", formatDate(form.eventDate)),
    fieldXml("Hora de inicio", normalizeValue(form.startTime)),
    fieldXml("Hora de término", normalizeValue(form.endTime)),
    fieldXml(
      "Nombre del evento (Interno o externo)",
      `${normalizeValue(form.eventName)} - ${form.eventScope}`
    ),
    fieldXml("Lugar", normalizeValue(form.location)),
    fieldXml("Número de personas", normalizeValue(form.attendees)),
    fieldXml("Nombre del Responsable", normalizeValue(form.responsibleName)),
    fieldXml("Área responsable del evento", normalizeValue(form.responsibleArea)),
    fieldXml(
      "Especificar si requiere acceso al estacionamiento y para cuántas personas",
      parkingValue
    ),
    paragraphXml("REQUERIMIENTOS FÍSICOS", { bold: true }),
    paragraphXml("(Seleccione la opción deseada)"),
    fieldXml("Tipo de acomodo", setupValue),
    multilineFieldXml(
      "Elementos solicitados",
      formatRequirementList(requirements, physicalRequirements)
    ),
    paragraphXml("REQUERIMIENTOS DE SERVICIO Y MANTENIMIENTO", { bold: true }),
    multilineFieldXml("Especificaciones", [
      ...normalizeValue(form.serviceSpecs).split(/\r?\n/),
    ]),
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
