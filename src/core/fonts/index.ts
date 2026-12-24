export {
  companionOf,
  companionScale,
  fetchFontSet,
  fetchScriptFont,
  isFamilyKey,
  isScriptKey,
  isSubstituteFace,
  hasMetricTwin,
  knowsFamily,
  resolveFamilyKey,
  resolveFamilyStyle,
  scriptFaceWidthScale,
  scriptWidthScale,
  clearFontCache,
} from '@/core/fonts/remote-fonts';
export { scriptForCodepoint, scriptsInFlow } from '@/core/fonts/scripts';
export type {
  Companion,
  FamilyKey,
  FamilyStyle,
  FetchFontSetOptions,
  FetchLike,
  ScriptKey,
  SubstituteKey,
} from '@/core/fonts/remote-fonts';
