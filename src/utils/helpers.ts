// eslint-disable-next-line @typescript-eslint/no-explicit-any
export function assert(test: boolean, ...rest: any[]): void | Error {
  if (!test) {
    throw new Error('Error: ' + JSON.stringify(rest));
  }
}

// /**
//  * Type assertion version of assert - narrows the type when the assertion passes
//  */
// export function assertType<T>(
//   value: unknown,
//   test: (value: unknown) => value is T,
//   message?: string
// ): asserts value is T {
//   if (!test(value)) {
//     throw new Error(message || `Type assertion failed`);
//   }
// }
