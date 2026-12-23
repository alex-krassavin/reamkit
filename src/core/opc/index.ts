export { OpcPackage } from '@/core/opc/package';
export type { Relationship } from '@/core/opc/relationships';
export {
  REL_OFFICE_DOCUMENT,
  REL_CORE_PROPERTIES,
  REL_EXTENDED_PROPERTIES,
} from '@/core/opc/relationship-types';
export { corePropertiesXml, parseCoreProperties } from '@/core/opc/core-properties';
export type { CoreProperties } from '@/core/opc/core-properties';
export { openElement, withoutComments } from '@/core/opc/child-elements';
export type { ElementText, OpenedElement } from '@/core/opc/child-elements';
export { PartCollection, PartKeeper, leadTo } from '@/core/opc/stored-parts';
export type { StoredPart, StoredRelationship } from '@/core/opc/stored-parts';
export { transitional, transitionalPart } from '@/core/opc/strict-names';
export { isOoxmlRel } from '@/core/opc/relationship-types';
export { buildOpcPackage, relsPathFor } from '@/core/opc/opc-writer';
export type { OpcPart, OpcPartRelationships, OpcWriteOptions } from '@/core/opc/opc-writer';
