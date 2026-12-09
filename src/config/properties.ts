// Properties type is used in implementations that use this module

export function getProperty(propertyKey: string, errorIfMissing = false): string {
  const property = PropertiesService.getScriptProperties().getProperty(propertyKey);
  if (errorIfMissing && !property) {
    throw missingPropertyErrorMessage(propertyKey);
  } else {
    return property ? property : '';
  }
}

function missingPropertyErrorMessage(property: string) {
  return (
    'No ' +
    property +
    ' script property: Set a calendar email address as the value for a `' +
    property +
    '` key as a "Script Property" (from the script editor on `script.google.com` > ' +
    '"Project properties" ' +
    '> "Script properties")'
  );
}
