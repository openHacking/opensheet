export function contractSchemas(core, z) {
  return {
    'schemas/workbook.schema.json': z.toJSONSchema(core.workbookFileSchema),
    'schemas/workbook-validation.schema.json': z.toJSONSchema(core.validationWorkbookFileSchema),
    'schemas/workbook-conditional.schema.json': z.toJSONSchema(core.conditionalWorkbookFileSchema),
    'schemas/workbook-named-ranges.schema.json': z.toJSONSchema(core.namedRangeWorkbookFileSchema),
    'schemas/commands.schema.json': {
      $schema: 'https://json-schema.org/draft/2020-12/schema',
      oneOf: Object.entries(core.commandSchemas).map(([type, payload]) => ({
        type: 'object',
        required: ['type', 'payload'],
        properties: { type: { const: type }, payload: z.toJSONSchema(payload) },
        additionalProperties: false,
      })),
    },
  };
}

export const contractJSON = (value) => JSON.stringify(value, null, 2) + '\n';
