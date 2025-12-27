/**
 * Result interface for provisioning operations
 */
export interface IProvisioningResult {
  success: boolean;
  message: string;
  details?: string[];
}
