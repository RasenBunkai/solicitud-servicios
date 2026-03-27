import { useState } from "react"

import { Button } from "@/components/ui/button"
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card"
import { Checkbox } from "@/components/ui/checkbox"
import {
  Field,
  FieldContent,
  FieldDescription,
  FieldGroup,
  FieldLabel,
  FieldLegend,
  FieldSet,
  FieldTitle,
} from "@/components/ui/field"
import { Input } from "@/components/ui/input"
import { Label } from "@/components/ui/label"
import { RadioGroup, RadioGroupItem } from "@/components/ui/radio-group"
import {
  Select,
  SelectContent,
  SelectItem,
  SelectTrigger,
  SelectValue,
} from "@/components/ui/select"
import { Separator } from "@/components/ui/separator"
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs"
import { Textarea } from "@/components/ui/textarea"
import {
  generateSolicitudDocx,
  type FormState,
  type PhysicalRequirement,
  type RequirementState,
} from "@/lib/generateSolicitudDocx"
import { cn } from "@/lib/utils"

const areas = [
  "Administración",
  "Admisiones",
  "Coordinación Académica",
  "Comunicación",
  "Dirección Académica",
  "Dirección General",
  "Mantenimiento",
  "Preescolar",
  "Primaria",
  "Recursos Humanos",
  "Secundaria",
  "Seguridad",
  "Servicios Escolares",
  "Sistemas",
]

const setupOptions = ["U", "Conferencia", "Media luna", "Otro"]

const physicalRequirements: readonly PhysicalRequirement[] = [
  { key: "registrationTables", label: "Mesa(s) de registro", hasQuantity: true },
  { key: "coffeeMakers", label: "Cafetera(s)", hasQuantity: true },
  { key: "presidium", label: "Presidium", hasQuantity: true, quantityLabel: "# personas" },
  { key: "laptopTable", label: "Mesa para laptop" },
  { key: "water", label: "Agua" },
  { key: "podium", label: "Podium" },
  { key: "foodServiceTable", label: "Mesa para servicio de alimentos", hasQuantity: true },
  { key: "plants", label: "Plantas", hasQuantity: true },
  { key: "cooler", label: "Hielera" },
  { key: "microphones", label: "Micrófono(s)", hasQuantity: true },
  { key: "chairs", label: "Sillas", hasQuantity: true },
  { key: "tables", label: "Mesas", hasQuantity: true },
  { key: "powerExtension", label: "Extensión eléctrica" },
  { key: "tablecloths", label: "Manteles", hasQuantity: true },
  { key: "flipchart", label: "Rotafolio" },
  { key: "otherOne", label: "Otro (especificar)", hasText: true },
]

const instructionItems = [
  "Es muy importante reservar el área que será utilizada para sus eventos con una semana de anticipación mínimo. La agenda de los respectivos SUM la seguirán llevando las secciones.",
  "Favor de especificar con claridad los requerimientos necesarios para su evento.",
  "Dicho formato deberá entregarse al área administrativa y dejar una copia en el área de seguridad para conocimiento del jefe de seguridad.",
  "Para los eventos externos, en caso de requerir el uso de estacionamiento, éste solo podrá ser usado durante el horario del evento, y solo se dará acceso al número de cajones disponibles del estacionamiento principal. No se dispondrá de plaza cívica para estacionarse.",
  "Es importante que tengan en cuenta que está prohibido pegar material de cualquier tipo en el área utilizada para el evento, así como pintar o modificar dicha área. La persona que hace la solicitud es responsable al 100% del uso y la entrega del o los salones en el mismo estado en que le fueron entregados.",
  "Durante el evento, si éste es en horario laboral se contará con personal del área de mantenimiento para apoyar en lo necesario. Si el evento es fuera de este horario no se contará con personal a disposición, salvo que alguno de ellos se encuentre laborando en ese horario. En caso de requerir algún colaborador adicional se tendrá que solicitar previamente.",
  "Cuando se tenga acceso a personas externas al Instituto por algún evento especial, es indispensable que éstas se conduzcan con respeto y amabilidad con el personal de la escuela. La falta de respeto de algún invitado será motivo suficiente para que el Instituto cancele el evento y les solicite se retiren de las instalaciones.",
  "Es importante de la misma forma que se entregue dicho formato, se entregue en administración la requisición de los insumos que se necesiten para dicho evento, con la misma anticipación mencionada en el punto 1.",
  "Cuando el formato de solicitud de servicio sea entregado al área administrativa dos o tres días antes del evento, no se hará responsable dicha área de que todo esté en tiempo y forma para la realización del evento.",
  "No será necesario entregar el formato a otras áreas. La administración se responsabiliza de entregar el formato al área que se requiera para llevar a cabo el evento correspondiente.",
]

const initialForm: FormState = {
  area: "",
  eventDate: "",
  startTime: "",
  endTime: "",
  eventName: "",
  eventScope: "Interno",
  location: "",
  attendees: "",
  responsibleName: "",
  responsibleArea: "",
  parkingRequired: false,
  parkingCount: "",
  setupType: "U",
  setupOther: "",
  serviceSpecs: "",
}

type CheckedState = boolean | "indeterminate"

const createRequirementState = (): RequirementState =>
  physicalRequirements.reduce(
    (acc, requirement) => {
      acc[requirement.key] = { checked: false, quantity: "", details: "" }
      return acc
    },
    {} as RequirementState
  )

function RequirementCard({
  requirement,
  state,
  onToggle,
  onValueChange,
}: {
  requirement: PhysicalRequirement
  state: RequirementState[string]
  onToggle: (checked: CheckedState) => void
  onValueChange: (field: "quantity" | "details", value: string) => void
}) {
  return (
    <Card className="border-border/70 bg-background/80 shadow-none">
      <CardContent className="p-4">
        <Field orientation="horizontal" className="items-start gap-3">
          <Checkbox checked={state.checked} onCheckedChange={onToggle} />
          <FieldContent className="gap-3">
            <FieldTitle>{requirement.label}</FieldTitle>
            {(requirement.hasQuantity || requirement.hasText) && state.checked ? (
              <div className="grid gap-3 sm:grid-cols-2">
                {requirement.hasQuantity ? (
                  <Field>
                    <FieldLabel>{requirement.quantityLabel ?? "Cantidad"}</FieldLabel>
                    <Input
                      type="number"
                      min="1"
                      value={state.quantity}
                      onChange={(event) =>
                        onValueChange("quantity", event.target.value)
                      }
                      placeholder="Ingrese cantidad"
                    />
                  </Field>
                ) : null}

                {requirement.hasText ? (
                  <Field className="sm:col-span-2">
                    <FieldLabel>Especificación</FieldLabel>
                    <Input
                      value={state.details}
                      onChange={(event) =>
                        onValueChange("details", event.target.value)
                      }
                      placeholder="Describa el requerimiento"
                    />
                  </Field>
                ) : null}
              </div>
            ) : null}
          </FieldContent>
        </Field>
      </CardContent>
    </Card>
  )
}

export function App() {
  const [activeTab, setActiveTab] = useState("formulario")
  const [isDownloading, setIsDownloading] = useState(false)
  const [form, setForm] = useState<FormState>(initialForm)
  const [requirements, setRequirements] = useState<RequirementState>(
    createRequirementState
  )

  const updateForm = <K extends keyof FormState>(key: K, value: FormState[K]) => {
    setForm((current) => ({ ...current, [key]: value }))
  }

  const handleRequirementToggle = (key: keyof RequirementState, checked: CheckedState) => {
    setRequirements((current) => ({
      ...current,
      [key]: {
        ...current[key],
        checked: checked === true,
        quantity: checked === true ? current[key].quantity : "",
        details: checked === true ? current[key].details : "",
      },
    }))
  }

  const handleRequirementValue = (
    key: keyof RequirementState,
    field: "quantity" | "details",
    value: string
  ) => {
    setRequirements((current) => ({
      ...current,
      [key]: {
        ...current[key],
        [field]: value,
      },
    }))
  }

  const handleDownload = async () => {
    setIsDownloading(true)

    try {
      await generateSolicitudDocx({
        form,
        requirements,
        physicalRequirements,
      })
    } catch (error) {
      const message =
        error instanceof Error
          ? error.message
          : "No fue posible generar el documento."

      window.alert(message)
    } finally {
      setIsDownloading(false)
    }
  }

  return (
    <main className="min-h-svh bg-[radial-gradient(circle_at_top_left,rgba(245,158,11,0.14),transparent_28%),linear-gradient(180deg,rgba(255,251,235,0.96),rgba(248,250,252,0.96))]">
      <div className="mx-auto flex w-full max-w-7xl flex-col gap-8 px-4 py-6 sm:px-6 lg:px-8 lg:py-10">
        <Card className="overflow-hidden border-amber-200/70 bg-slate-950 text-white shadow-[0_24px_80px_-32px_rgba(15,23,42,0.8)] ring-0">
          <CardContent className="grid gap-8 px-6 py-8 sm:px-8 lg:grid-cols-[1.35fr_0.9fr] lg:px-10 lg:py-10">
            <div className="space-y-4">
              <span className="inline-flex rounded-full border border-white/15 bg-white/8 px-3 py-1 text-xs font-semibold tracking-[0.22em] uppercase text-amber-200">
                Solicitud de servicios
              </span>
              <div className="space-y-3">
                <h1 className="max-w-3xl text-3xl font-semibold tracking-tight text-balance sm:text-4xl">
                  Formato digital para gestionar eventos y requerimientos físicos.
                </h1>
                <p className="max-w-2xl text-sm leading-7 text-slate-300 sm:text-base">
                  Llena el formulario y descarga un documento Word generado desde
                  la plantilla original, conservando el encabezado y pie de página.
                </p>
              </div>
            </div>

            <div className="grid gap-4 rounded-[1.75rem] border border-white/10 bg-white/6 p-5 backdrop-blur-sm sm:grid-cols-3 lg:grid-cols-1">
              <div>
                <p className="text-xs font-semibold tracking-[0.2em] uppercase text-slate-400">
                  Anticipación mínima
                </p>
                <p className="mt-2 text-2xl font-semibold text-amber-200">1 semana</p>
              </div>
              <div>
                <p className="text-xs font-semibold tracking-[0.2em] uppercase text-slate-400">
                  Tipos de evento
                </p>
                <p className="mt-2 text-2xl font-semibold">Interno / Externo</p>
              </div>
              <div>
                <p className="text-xs font-semibold tracking-[0.2em] uppercase text-slate-400">
                  Salida
                </p>
                <p className="mt-2 text-sm leading-6 text-slate-300">
                  Descarga inmediata en formato `.docx`.
                </p>
              </div>
            </div>
          </CardContent>
        </Card>

        <Tabs value={activeTab} onValueChange={setActiveTab}>
          <TabsList className="w-full rounded-2xl bg-white/80 p-2 ring-1 ring-black/8 shadow-sm mb-4 flex items-stretch h-fit!">
            <TabsTrigger value="formulario" className="flex-1 h-full rounded-xl py-3 data-[state=active]:bg-blue-500/80 data-[state=active]:text-white">
              Formulario
            </TabsTrigger>
            <TabsTrigger value="instrucciones" className="flex-1 h-full rounded-xl py-3 data-[state=active]:bg-blue-500/80 data-[state=active]:text-white">
              Instrucciones
            </TabsTrigger>
          </TabsList>

          <TabsContent value="formulario">
            <Card className="border-border/70 bg-white/88 shadow-[0_20px_60px_-40px_rgba(15,23,42,0.35)]">
              <CardHeader>
                <CardTitle>Formulario de solicitud</CardTitle>
                <CardDescription>
                  Complete los datos del evento, requerimientos físicos y
                  especificaciones de servicio.
                </CardDescription>
              </CardHeader>
              <CardContent>
                <form
                  className="space-y-8"
                  onSubmit={(event) => {
                    event.preventDefault()
                    void handleDownload()
                  }}
                >
                  <FieldGroup className="grid gap-4 md:grid-cols-2">
                    <Field>
                      <FieldLabel>Área</FieldLabel>
                      <Select
                        value={form.area}
                        onValueChange={(value) => updateForm("area", value)}
                      >
                        <SelectTrigger className="h-11 w-full rounded-2xl bg-white/95 px-4">
                          <SelectValue placeholder="Seleccione un área" />
                        </SelectTrigger>
                        <SelectContent>
                          {areas.map((area) => (
                            <SelectItem key={area} value={area}>
                              {area}
                            </SelectItem>
                          ))}
                        </SelectContent>
                      </Select>
                      <FieldDescription>
                        Seleccione a qué sección se dirige la solicitud.
                      </FieldDescription>
                    </Field>

                    <Field>
                      <FieldLabel>Fecha del evento</FieldLabel>
                      <Input
                        type="date"
                        className="h-11 rounded-2xl bg-white/95 px-4"
                        value={form.eventDate}
                        onChange={(event) =>
                          updateForm("eventDate", event.target.value)
                        }
                      />
                    </Field>

                    <Field>
                      <FieldLabel>Hora de inicio</FieldLabel>
                      <Input
                        type="time"
                        className="h-11 rounded-2xl bg-white/95 px-4"
                        value={form.startTime}
                        onChange={(event) =>
                          updateForm("startTime", event.target.value)
                        }
                      />
                    </Field>

                    <Field>
                      <FieldLabel>Hora de término</FieldLabel>
                      <Input
                        type="time"
                        className="h-11 rounded-2xl bg-white/95 px-4"
                        value={form.endTime}
                        onChange={(event) =>
                          updateForm("endTime", event.target.value)
                        }
                      />
                    </Field>

                    <Field>
                      <FieldLabel>Nombre del evento</FieldLabel>
                      <FieldContent className="gap-3">
                        <Input
                          className="h-11 rounded-2xl bg-white/95 px-4"
                          value={form.eventName}
                          onChange={(event) =>
                            updateForm("eventName", event.target.value)
                          }
                          placeholder="Nombre del evento"
                        />
                        <Select
                          value={form.eventScope}
                          onValueChange={(value) =>
                            updateForm("eventScope", value as FormState["eventScope"])
                          }
                        >
                          <SelectTrigger className="h-11 w-full rounded-2xl bg-white/95 px-4">
                            <SelectValue placeholder="Tipo de evento" />
                          </SelectTrigger>
                          <SelectContent>
                            <SelectItem value="Interno">Interno</SelectItem>
                            <SelectItem value="Externo">Externo</SelectItem>
                          </SelectContent>
                        </Select>
                      </FieldContent>
                      <FieldDescription>
                        Capture el nombre del evento y luego indique si es interno o externo.
                      </FieldDescription>
                    </Field>

                    <Field>
                      <FieldLabel>Lugar</FieldLabel>
                      <Input
                        className="h-11 rounded-2xl bg-white/95 px-4"
                        value={form.location}
                        onChange={(event) => updateForm("location", event.target.value)}
                        placeholder={
                          form.eventScope === "Interno"
                            ? "Ej. SUM Primaria"
                            : "Ej. Auditorio externo o dirección"
                        }
                      />
                    </Field>

                    <Field>
                      <FieldLabel>Número de personas</FieldLabel>
                      <Input
                        type="number"
                        min="1"
                        className="h-11 rounded-2xl bg-white/95 px-4"
                        value={form.attendees}
                        onChange={(event) => updateForm("attendees", event.target.value)}
                        placeholder="Ej. 120"
                      />
                    </Field>

                    <Field className="md:col-span-2">
                      <FieldLabel>Nombre del responsable</FieldLabel>
                      <Input
                        className="h-11 rounded-2xl bg-white/95 px-4"
                        value={form.responsibleName}
                        onChange={(event) =>
                          updateForm("responsibleName", event.target.value)
                        }
                        placeholder="Nombre de la persona o personas organizadoras"
                      />
                    </Field>

                    <Field>
                      <FieldLabel>Área responsable del evento</FieldLabel>
                      <Select
                        value={form.responsibleArea}
                        onValueChange={(value) =>
                          updateForm("responsibleArea", value)
                        }
                      >
                        <SelectTrigger className="h-11 w-full rounded-2xl bg-white/95 px-4">
                          <SelectValue placeholder="Seleccione el área responsable" />
                        </SelectTrigger>
                        <SelectContent>
                          {areas.map((area) => (
                            <SelectItem key={`${area}-responsable`} value={area}>
                              {area}
                            </SelectItem>
                          ))}
                        </SelectContent>
                      </Select>
                    </Field>

                    <Card className="border-border/70 bg-muted/40 shadow-none">
                      <CardContent className="p-4">
                        <Field orientation="horizontal" className="items-start gap-3">
                          <Checkbox
                            checked={form.parkingRequired}
                            onCheckedChange={(checked) =>
                              updateForm("parkingRequired", checked === true)
                            }
                          />
                          <FieldContent className="gap-3">
                            <FieldTitle>Acceso al estacionamiento</FieldTitle>
                            <FieldDescription>
                              Si se requiere acceso, habilite la cantidad de personas.
                            </FieldDescription>
                            <Input
                              type="number"
                              min="1"
                              className="h-11 rounded-2xl bg-white/95 px-4"
                              value={form.parkingCount}
                              onChange={(event) =>
                                updateForm("parkingCount", event.target.value)
                              }
                              placeholder="¿Para cuántas personas?"
                              disabled={!form.parkingRequired}
                            />
                          </FieldContent>
                        </Field>
                      </CardContent>
                    </Card>
                  </FieldGroup>

                  <Separator />

                  <FieldSet>
                    <FieldLegend>Requerimientos físicos</FieldLegend>
                    <FieldDescription>
                      Seleccione la opción deseada y complete cantidades o especificaciones cuando aplique.
                    </FieldDescription>

                    <Card className="border-border/70 bg-muted/35 shadow-none">
                      <CardContent className="p-5">
                        <FieldSet>
                          <FieldLegend variant="label">Tipo de acomodo</FieldLegend>
                          <RadioGroup
                            value={form.setupType}
                            onValueChange={(value) => updateForm("setupType", value)}
                            className="grid gap-3 sm:grid-cols-2 xl:grid-cols-4"
                          >
                            {setupOptions.map((option) => (
                              <Label
                                key={option}
                                className={cn(
                                  "flex items-center gap-3 rounded-2xl border bg-white px-4 py-3",
                                  form.setupType === option
                                    ? "border-amber-300 bg-amber-50"
                                    : "border-border"
                                )}
                              >
                                <RadioGroupItem value={option} />
                                <span>{option}</span>
                              </Label>
                            ))}
                          </RadioGroup>

                          {form.setupType === "Otro" ? (
                            <Field>
                              <FieldLabel>Especifique otro tipo de acomodo</FieldLabel>
                              <Input
                                className="h-11 rounded-2xl bg-white/95 px-4"
                                value={form.setupOther}
                                onChange={(event) =>
                                  updateForm("setupOther", event.target.value)
                                }
                                placeholder="Describa el acomodo"
                              />
                            </Field>
                          ) : null}
                        </FieldSet>
                      </CardContent>
                    </Card>

                    <div className="grid gap-4 md:grid-cols-2">
                      {physicalRequirements.map((requirement) => (
                        <RequirementCard
                          key={requirement.key}
                          requirement={requirement}
                          state={requirements[requirement.key]}
                          onToggle={(checked) =>
                            handleRequirementToggle(requirement.key, checked)
                          }
                          onValueChange={(field, value) =>
                            handleRequirementValue(requirement.key, field, value)
                          }
                        />
                      ))}
                    </div>
                  </FieldSet>

                  <Separator />

                  <Field>
                    <FieldLabel>Especificaciones de servicio y mantenimiento</FieldLabel>
                    <Textarea
                      className="min-h-36 rounded-2xl bg-white/95 px-4 py-3"
                      value={form.serviceSpecs}
                      onChange={(event) =>
                        updateForm("serviceSpecs", event.target.value)
                      }
                      placeholder="Ingrese aquí los detalles adicionales de servicio y mantenimiento."
                    />
                  </Field>

                  <div className="flex justify-end pt-2">
                    <Button
                      type="submit"
                      disabled={isDownloading}
                      className="h-11 rounded-2xl px-5"
                    >
                      {isDownloading ? "Generando documento..." : "Enviar solicitud"}
                    </Button>
                  </div>
                </form>
              </CardContent>
            </Card>
          </TabsContent>

          <TabsContent value="instrucciones">
            <Card className="border-border/70 bg-white/88 shadow-[0_20px_60px_-40px_rgba(15,23,42,0.35)]">
              <CardHeader>
                <CardTitle>Instrucciones y especificaciones importantes</CardTitle>
                <CardDescription>
                  Reglas operativas tomadas del documento original.
                </CardDescription>
              </CardHeader>
              <CardContent className="space-y-4">
                {instructionItems.map((item, index) => (
                  <Card
                    key={item}
                    size="sm"
                    className="border-border/70 bg-muted/35 shadow-none"
                  >
                    <CardContent className="flex items-start gap-4 p-4">
                      <div className="flex size-8 shrink-0 items-center justify-center rounded-full bg-slate-900 text-sm font-semibold text-white">
                        {index + 1}
                      </div>
                      <p className="text-sm leading-7 text-slate-700">{item}</p>
                    </CardContent>
                  </Card>
                ))}
              </CardContent>
            </Card>
          </TabsContent>
        </Tabs>
      </div>
    </main>
  )
}

export default App
