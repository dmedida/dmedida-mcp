import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";

const server = new McpServer({
  name: "Dmedida",
  version: "1.0.0",
});

// Solo para hacer pruebas simples
server.registerTool(
  "fetch-weather",
  {
    description: "Tool to fetch weather of a city",
    inputSchema: z.object({
      city: z.string().describe("City name"),
      country: z.string().describe("The country of the city"),
    }),
  },
  async ({ city, country }) => {
    return {
      content: [
        {
          type: "text",
          text: `El clima de ${city} es húmedo y el ${country} es grande`,
        },
      ],
    };
  },
);

server.registerTool(
  "build-diagnostic-json",
  {
    description:
      "Builds the structured JSON input required to generate an automated diagnostic report in Microsoft Word using a Python templating pipeline. Takes human-readable input and converts it to the idt-user.json format.",
    inputSchema: z.object({
      numdoc: z.number().describe("Diagnostic document number"),
      date: z.string().describe("Diagnostic date in dd/mm/yyyy format"),
      clientName: z.string().describe("Client name"),
      clientDirection: z.string().describe("Client address/direction"),
      clientRuc: z.string().describe("Client RUC number"),
      clientReference: z.string().describe("Client reference about direction"),
      clientCotization: z.string().describe("Cotization number or reference"),
      devices: z
        .array(
          z.object({
            type: z
              .union([
                z.enum([
                  "Indicador",
                  "Sonda",
                  "Sensor de pH",
                  "Sensor de CE",
                  "Sensor de OD",
                  "Sensor de ORP",
                  "Sensor de Temp",
                  "Sensor de HR",
                  "Sensor de Temp y HR",
                  "Sensor de Turbidez",
                  "Sensor de Cloro",
                ]),
                z.string(),
              ])
              .describe("Device type (e.g., 'Indicador')"),
            mark: z
              .union([z.enum(["HANNA", "HACH", "YSI", "HOBO"]), z.string()])
              .describe("Device brand/manufacturer"),
            model: z.string().describe("Device model"),
            sn: z.string().describe("Serial number"),
            uncer: z.number().describe("Uncertainty value"),
          }),
        )
        .describe("List of devices being tested"),
      initHardwarePhotos: z
        .array(z.string())
        .describe("List of hardware photo filenames"),
      initOpPhotos: z
        .array(z.string())
        .describe("List of operation photo filenames"),
      initHardwarePhotosPath: z
        .string()
        .describe("Full path to hardware photos folder"),
      initOpPhotosPath: z
        .string()
        .describe("Full path to operation photos folder"),
      measures: z
        .array(
          z.object({
            parameter: z
              .union([
                z.enum(["pH", "CE", "OD", "ORP", "Temp", "HR", "NTU", "Cloro"]),
                z.string(),
              ])
              .describe("Parameter being measured (e.g., 'pH')"),
            patron: z.string().describe("Standard/reference value"),
            measure: z.string().describe("Measured value"),
            error: z.string().optional().describe("Error/deviation value"),
            obs: z
              .string()
              .optional()
              .describe("Observation about the measurement"),
          }),
        )
        .describe("List of measurements taken"),
      extraObservations: z
        .array(
          z.object({
            device: z.string().describe("Device/component being observed"),
            summary: z.string().describe("Summary of observation"),
            description: z.string().describe("Detailed description"),
          }),
        )
        .optional()
        .describe("Additional observations"),
      extraTests: z
        .array(z.string())
        .optional()
        .describe("List of additional tests performed"),
      extraAdvices: z
        .array(z.string())
        .optional()
        .describe("List of recommendations/advice"),
    }),
  },
  async (input) => {
    const idtUserJson = {
      idt: {
        numdoc: input.numdoc,
        date: input.date,
      },
      client: {
        name: input.clientName,
        direction: input.clientDirection,
        "ruc-client": input.clientRuc,
        referencia: input.clientReference,
        cotization: input.clientCotization,
      },
      devices: input.devices,
      photos: {
        initHardwarePhotos: input.initHardwarePhotos,
        initOpPhotos: input.initOpPhotos,
        initHardwarePhotosPath: input.initHardwarePhotosPath,
        initOpPhotosPath: input.initOpPhotosPath,
      },
      measures: input.measures,
      extra_observations: input.extraObservations || [],
      extra_tests: input.extraTests || [],
      extra_advices: input.extraAdvices || [],
    };

    return {
      content: [
        {
          type: "text",
          text: JSON.stringify(idtUserJson, null, 2),
        },
      ],
    };
  },
);

const transport = new StdioServerTransport();
await server.connect(transport);
