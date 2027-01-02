/**
 * A reference to a sheet that isn't there is #REF!.
 *
 * Univer gives such a reference the address it asks for and one cell with an error, so
 * ROW(NoSuchSheet!W3) was 3. The cells it read were also kept under the sheet of the formula, so
 * NoSuchSheet!W3 could get the value of W3, and W3 the error.
 */
import {
  AstRootNodeFactory,
  ErrorType,
  ErrorValueObject,
  LexerNode,
  type BaseAstNode,
  type BaseReferenceObject,
} from '@univerjs/engine-formula'

/** What all nodes of a formula have in common, which Univer doesn't export. */
function sharedByNodes(): BaseAstNode {
  const token = new LexerNode()
  token.setToken('R_1')
  const root = new AstRootNodeFactory().checkAndCreateNodeType(token)
  const shared = root && Object.getPrototypeOf(Object.getPrototypeOf(root))
  if (!shared || !Object.hasOwn(shared, 'setValue'))
    throw new Error('Univer no longer has the formula node patched here')
  return shared
}

function isMissing(reference: BaseReferenceObject): boolean {
  return Boolean(reference.getForcedSheetName()) && !reference.getForcedSheetId()
}

export function installMissingSheetFix(): { dispose(): void } {
  const nodes = sharedByNodes()
  const { setValue } = nodes
  const set: BaseAstNode['setValue'] = function (this: BaseAstNode, value) {
    const missing = value?.isReferenceObject() && isMissing(value as BaseReferenceObject)
    setValue.call(this, missing ? ErrorValueObject.create(ErrorType.REF) : value)
  }
  nodes.setValue = set
  return {
    dispose() {
      if (nodes.setValue === set) nodes.setValue = setValue
    },
  }
}
