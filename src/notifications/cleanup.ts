import type { Properties } from '../types';
import { NAG_CLEANUP_INTERVAL_MS, NAG_PROPERTY_PREFIX } from '../config/constants';

/**
 * Clear event nag timestamp properties.
 * A periodic cleanup function run by a timed trigger.
 */
export function clearOldNagTimestamps(): void {
  const cutoffTime: number = new Date().getTime() - NAG_CLEANUP_INTERVAL_MS;
  const scriptProperties = PropertiesService.getScriptProperties();
  const properties: Properties = scriptProperties.getProperties() as Properties;
  Object.keys(properties)
    .filter((key: string) => key.match(new RegExp('^' + NAG_PROPERTY_PREFIX)))
    .map((key: string) => {
      if (!isNaN(Number(properties[key])) && Number(properties[key]) < cutoffTime) {
        scriptProperties.deleteProperty(key);
      }
    });
}
