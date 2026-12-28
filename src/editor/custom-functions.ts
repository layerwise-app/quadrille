import {
  BaseFunction,
  ErrorType,
  ErrorValueObject,
  BooleanValueObject,
  FunctionType,
  NumberValueObject,
  StringValueObject,
  type BaseReferenceObject,
  type BaseValueObject,
  type FunctionVariantType,
  type IFunctionInfo
} from '@univerjs/engine-formula';
import { functions } from '~/functions';
import {
  FormulaError,
  type Argument,
  type CellValue,
  type SheetFunction
} from '~/functions/types';
import type { Range } from '~/xlsx/refs';

/** What functions can ask about the workbook; set by the formula worker. */
export const facts: {
  isStamped: (sheetId: string, range: Range) => boolean;
} = { isStamped: () => false };

/** Today as Excel counts days: January 1, 1900, is 1. */
export function todaySerial(now = new Date()): number {
  return (
    Math.round(
      Date.UTC(now.getFullYear(), now.getMonth(), now.getDate()) / 86_400_000
    ) + 25_569
  );
}

function plain(object: BaseValueObject | null): CellValue {
  if (!object || object.isNull()) return null;
  if (object.isError()) throw object;
  return object.getValue() as CellValue;
}

function readArgument(variant: FunctionVariantType): Argument {
  const object = variant.isReferenceObject()
    ? (variant as BaseReferenceObject).toArrayValueObject()
    : (variant as BaseValueObject);
  if (!object.isArray()) return plain(object);
  const rows = (
    object as unknown as { getArrayValue(): (BaseValueObject | null)[][] }
  ).getArrayValue();
  return rows.map((row) => row.map(plain));
}

function write(value: CellValue): BaseValueObject {
  if (typeof value === 'number') return NumberValueObject.create(value);
  if (typeof value === 'boolean') return BooleanValueObject.create(value);
  return StringValueObject.create(value ?? '');
}

/** Wraps a function from src/functions for the formula engine. */
function executor(definition: SheetFunction): typeof BaseFunction {
  const required = definition.arguments.filter((a) => !a.optional).length;
  return class extends BaseFunction {
    override needsReferenceObject = true;
    override minParams = required;
    override maxParams = definition.arguments.length;

    override calculate(...variants: FunctionVariantType[]) {
      let place: { sheetId: string; range: Range } | null = null;
      try {
        const args = definition.arguments.map((argument, i): Argument => {
          const variant = variants[i];
          if (!variant) return null;
          if (variant.isError()) throw variant;
          if (!argument.address) return readArgument(variant);
          if (!variant.isReferenceObject()) throw new FormulaError('#VALUE!');
          const reference = variant as BaseReferenceObject;
          const range = reference.getRangePosition();
          place = {
            sheetId:
              reference.getForcedSheetId() ||
              reference.getDefaultSheetId() ||
              '',
            range
          };
          return 'range';
        });
        return write(
          definition.run(args, {
            today: todaySerial(),
            isStamped: () =>
              place !== null && facts.isStamped(place.sheetId, place.range)
          })
        );
      } catch (error) {
        if (error instanceof FormulaError)
          return ErrorValueObject.create(error.code as ErrorType);
        if (error instanceof ErrorValueObject) return error;
        return ErrorValueObject.create(ErrorType.VALUE);
      }
    }
  } as unknown as typeof BaseFunction;
}

export const functionExecutors = functions.map(
  (f) => [executor(f), f.name] as [typeof BaseFunction, string]
);

export const functionDescriptions: IFunctionInfo[] = functions.map((f) => ({
  functionName: f.name,
  functionType: FunctionType.User,
  description: f.description,
  abstract: f.description.split('. ')[0]!.replace(/\.$/, ''),
  functionParameter: f.arguments.map((a) => ({
    name: a.name,
    detail: a.description,
    example: a.example,
    require: a.optional ? 0 : 1,
    repeat: 0
  }))
}));
