/**
 * Friendly Error Handler
 *
 * Converts technical error messages into user-friendly messages
 * while preserving technical details for logging and support.
 */

import { toast } from "@/hooks/use-toast";

export interface FriendlyError {
  title: string;
  message: string;
  action?: string;
  severity: 'error' | 'warning' | 'info';
  technicalDetails?: string;
}

/**
 * Convert any error into a user-friendly error message
 *
 * @param error - Error object from catch block
 * @returns FriendlyError with user-friendly title and message
 *
 * @example
 * ```typescript
 * try {
 *   await graphApi.createContainer(name);
 * } catch (error) {
 *   const friendlyError = getFriendlyErrorMessage(error);
 *   toast({
 *     variant: friendlyError.severity === 'error' ? 'destructive' : 'default',
 *     title: friendlyError.title,
 *     description: friendlyError.message,
 *   });
 *   console.error('Technical details:', friendlyError.technicalDetails);
 * }
 * ```
 */
export function getFriendlyErrorMessage(error: unknown): FriendlyError {
  // Extract error information
  const errorInfo = extractErrorInfo(error);
  const { errorCode, message, statusCode } = errorInfo;

  // Azure AD Authentication Errors (AADSTS prefix)

  // Session expired / interaction required
  if (
    errorCode.includes('AADSTS160021') ||
    errorCode.includes('AADSTS50058') ||
    message.includes('interaction_required') ||
    message.includes('user session which does not exist')
  ) {
    return {
      title: 'Session Expired',
      message: 'Your login session has expired. Please sign out and sign back in to continue.',
      action: 'Sign out and sign in again',
      severity: 'warning',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // MFA/Additional authentication required
  if (errorCode.includes('AADSTS50076') || errorCode.includes('AADSTS50079')) {
    return {
      title: 'Additional Verification Required',
      message: 'Your organization requires multi-factor authentication. Please complete the verification process to continue.',
      action: 'Complete MFA verification',
      severity: 'warning',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // Admin consent required
  if (
    errorCode.includes('AADSTS65001') ||
    errorCode.includes('AADSTS65004') ||
    errorCode.includes('AADSTS65005') ||
    message.includes('consent_required') ||
    message.includes('has not consented')
  ) {
    return {
      title: 'Admin Consent Required',
      message: 'An administrator must grant permissions for this application before you can use it. Please contact your IT administrator.',
      action: 'Contact your IT administrator',
      severity: 'error',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // Invalid token
  if (errorCode.includes('AADSTS50013') || errorCode.includes('AADSTS700016')) {
    return {
      title: 'Authentication Error',
      message: 'Your authentication token is invalid. Please sign out and sign back in.',
      action: 'Sign out and sign in again',
      severity: 'warning',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // Account disabled or locked
  if (errorCode.includes('AADSTS50057') || errorCode.includes('AADSTS50128')) {
    return {
      title: 'Account Disabled',
      message: 'Your account has been disabled. Please contact your IT administrator for assistance.',
      action: 'Contact your IT administrator',
      severity: 'error',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // Password expired
  if (errorCode.includes('AADSTS50055')) {
    return {
      title: 'Password Expired',
      message: 'Your password has expired. Please update your password and try again.',
      action: 'Update your password',
      severity: 'warning',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // HTTP Status Code Errors

  // 401 Unauthorized
  if (statusCode === 401 || message.includes('401') || message.includes('Unauthorized')) {
    return {
      title: 'Authentication Required',
      message: 'Your session has expired. Please sign in again to continue.',
      action: 'Sign in again',
      severity: 'warning',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // 403 Forbidden
  if (statusCode === 403 || message.includes('403') || message.includes('Forbidden')) {
    return {
      title: 'Access Denied',
      message: "You don't have permission to perform this action. Please contact your administrator if you believe this is an error.",
      action: 'Contact your administrator',
      severity: 'error',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // 404 Not Found
  if (statusCode === 404 || message.includes('404') || message.includes('Not Found')) {
    return {
      title: 'Not Found',
      message: 'The requested resource could not be found. It may have been deleted or moved.',
      severity: 'error',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // 409 Conflict
  if (statusCode === 409 || message.includes('409') || message.includes('Conflict')) {
    return {
      title: 'Item Already Exists',
      message: 'An item with this name already exists. Please choose a different name.',
      severity: 'warning',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // 413 Payload Too Large
  if (statusCode === 413 || message.includes('413') || message.includes('Payload Too Large')) {
    return {
      title: 'File Too Large',
      message: 'The file you are trying to upload is too large. Maximum file size is 250 GB.',
      severity: 'error',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // 429 Too Many Requests
  if (statusCode === 429 || message.includes('429') || message.includes('Too Many Requests')) {
    return {
      title: 'Too Many Requests',
      message: 'You are making too many requests. Please wait a moment and try again.',
      action: 'Wait and retry',
      severity: 'warning',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // 500 Internal Server Error
  if (statusCode === 500 || message.includes('500') || message.includes('Internal Server Error')) {
    return {
      title: 'Service Temporarily Unavailable',
      message: 'Microsoft services are experiencing issues. Please try again in a few moments.',
      action: 'Try again later',
      severity: 'error',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // 502 Bad Gateway
  if (statusCode === 502 || message.includes('502') || message.includes('Bad Gateway')) {
    return {
      title: 'Service Temporarily Unavailable',
      message: 'The service is temporarily unavailable. Please try again in a few moments.',
      action: 'Try again later',
      severity: 'error',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // 503 Service Unavailable
  if (statusCode === 503 || message.includes('503') || message.includes('Service Unavailable')) {
    return {
      title: 'Service Temporarily Unavailable',
      message: 'The service is temporarily down for maintenance. Please try again later.',
      action: 'Try again later',
      severity: 'error',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // 504 Gateway Timeout
  if (statusCode === 504 || message.includes('504') || message.includes('Gateway Timeout')) {
    return {
      title: 'Request Timeout',
      message: 'The request took too long to complete. Please try again.',
      action: 'Try again',
      severity: 'warning',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // Network Errors
  if (
    message.includes('Network Error') ||
    message.includes('Failed to fetch') ||
    message.includes('ERR_INTERNET_DISCONNECTED') ||
    message.includes('ERR_CONNECTION')
  ) {
    return {
      title: 'Connection Error',
      message: 'Unable to connect to the service. Please check your internet connection and try again.',
      action: 'Check connection and retry',
      severity: 'error',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // Timeout Errors
  if (message.includes('timeout') || message.includes('ETIMEDOUT')) {
    return {
      title: 'Request Timeout',
      message: 'The request took too long to complete. Please check your internet connection and try again.',
      action: 'Check connection and retry',
      severity: 'warning',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // SharePoint Specific Errors
  if (message.includes('ContainerType') || message.includes('container type')) {
    return {
      title: 'Configuration Error',
      message: 'The application is not properly configured. Please contact your IT administrator.',
      action: 'Contact your IT administrator',
      severity: 'error',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // Quota Exceeded
  if (message.includes('quota') || message.includes('storage') || message.includes('insufficient space')) {
    return {
      title: 'Storage Quota Exceeded',
      message: 'You have exceeded your storage quota. Please delete some files or contact your administrator to increase your quota.',
      action: 'Free up space or contact administrator',
      severity: 'error',
      technicalDetails: formatTechnicalDetails(errorInfo),
    };
  }

  // Default Generic Error
  return {
    title: 'Something Went Wrong',
    message: 'An unexpected error occurred. Please try again or contact support if the problem persists.',
    action: 'Try again',
    severity: 'error',
    technicalDetails: formatTechnicalDetails(errorInfo),
  };
}

/**
 * Extract error information from various error types
 */
interface ErrorInfo {
  errorCode: string;
  message: string;
  statusCode: number | null;
  traceId?: string;
  correlationId?: string;
  timestamp?: string;
  rawError: unknown;
}

function extractErrorInfo(error: unknown): ErrorInfo {
  const info: ErrorInfo = {
    errorCode: '',
    message: '',
    statusCode: null,
    rawError: error,
  };

  if (!error) {
    return info;
  }

  // Type guard for error with response (axios error)
  if (typeof error === 'object' && 'response' in error) {
    const axiosError = error as {
      response?: {
        status?: number;
        data?: {
          error?: {
            code?: string;
            message?: string;
          };
        };
      };
      message?: string;
    };

    info.statusCode = axiosError.response?.status || null;
    info.errorCode = axiosError.response?.data?.error?.code || '';
    info.message = axiosError.response?.data?.error?.message || axiosError.message || '';
  }

  // Type guard for standard Error
  if (error instanceof Error) {
    info.message = error.message || '';
  }

  // Type guard for Azure AD MSAL errors
  if (typeof error === 'object' && 'errorCode' in error) {
    const msalError = error as {
      errorCode?: string;
      errorMessage?: string;
      message?: string;
      subError?: string;
      timestamp?: string;
      traceId?: string;
      correlationId?: string;
    };

    info.errorCode = msalError.errorCode || msalError.subError || '';
    info.message = msalError.errorMessage || msalError.message || '';
    info.traceId = msalError.traceId;
    info.correlationId = msalError.correlationId;
    info.timestamp = msalError.timestamp;
  }

  // Extract AADSTS error codes from message
  if (info.message && !info.errorCode) {
    const aadstsMatch = info.message.match(/AADSTS\d+/);
    if (aadstsMatch) {
      info.errorCode = aadstsMatch[0];
    }
  }

  return info;
}

/**
 * Format technical details for logging or support
 */
function formatTechnicalDetails(errorInfo: ErrorInfo): string {
  const parts: string[] = [];

  if (errorInfo.errorCode) {
    parts.push(`Error Code: ${errorInfo.errorCode}`);
  }

  if (errorInfo.statusCode) {
    parts.push(`HTTP Status: ${errorInfo.statusCode}`);
  }

  if (errorInfo.traceId) {
    parts.push(`Trace ID: ${errorInfo.traceId}`);
  }

  if (errorInfo.correlationId) {
    parts.push(`Correlation ID: ${errorInfo.correlationId}`);
  }

  if (errorInfo.timestamp) {
    parts.push(`Timestamp: ${errorInfo.timestamp}`);
  }

  if (errorInfo.message && !parts.some(p => p.includes(errorInfo.message))) {
    parts.push(`Details: ${errorInfo.message}`);
  }

  return parts.length > 0 ? parts.join('\n') : 'No additional details available';
}

/**
 * Check if error is a session expiry / authentication error
 * Useful for triggering automatic sign-out/sign-in flow
 */
export function isSessionExpiredError(error: unknown): boolean {
  const errorInfo = extractErrorInfo(error);

  return (
    errorInfo.errorCode.includes('AADSTS160021') ||
    errorInfo.errorCode.includes('AADSTS50058') ||
    errorInfo.message.includes('interaction_required') ||
    errorInfo.message.includes('user session which does not exist') ||
    errorInfo.statusCode === 401
  );
}

/**
 * Check if error requires admin consent
 */
export function isConsentError(error: unknown): boolean {
  const errorInfo = extractErrorInfo(error);

  return (
    errorInfo.errorCode.includes('AADSTS65001') ||
    errorInfo.errorCode.includes('AADSTS65004') ||
    errorInfo.errorCode.includes('AADSTS65005') ||
    errorInfo.message.includes('consent_required') ||
    errorInfo.message.includes('has not consented')
  );
}

/**
 * Check if error is a permission/access denied error
 */
export function isForbiddenError(error: unknown): boolean {
  const errorInfo = extractErrorInfo(error);

  return errorInfo.statusCode === 403 || errorInfo.message.includes('Forbidden');
}

/**
 * Log error to console in development, with technical details
 * In production, this could be sent to a logging service
 */
export function logError(context: string, error: unknown, additionalInfo?: Record<string, unknown>): void {
  const friendlyError = getFriendlyErrorMessage(error);

  if (process.env.NODE_ENV === 'development') {
    console.group(`❌ Error: ${context}`);
    console.error('User sees:', friendlyError.title, '-', friendlyError.message);
    console.error('Technical details:', friendlyError.technicalDetails);
    if (additionalInfo) {
      console.error('Additional context:', additionalInfo);
    }
    console.error('Raw error:', error);
    console.groupEnd();
  } else {
    // In production, you would send to logging service (e.g., Application Insights)
    console.error(`Error in ${context}:`, friendlyError.technicalDetails);
  }
}

/**
 * Show error toast notification with user-friendly message
 * Automatically formats error using getFriendlyErrorMessage
 *
 * @param error - Error object from catch block
 *
 * @example
 * ```typescript
 * try {
 *   await graphApi.uploadFile(...);
 * } catch (error) {
 *   logError("Failed to upload file", error);
 *   showErrorToast(error);
 * }
 * ```
 */
export function showErrorToast(error: unknown): void {
  const friendlyError = getFriendlyErrorMessage(error);

  toast({
    variant: friendlyError.severity === 'error' ? "destructive" : "default",
    title: friendlyError.title,
    description: friendlyError.message,
  });
}

/**
 * Show success toast notification
 *
 * @param title - Success message title
 * @param description - Optional success message description
 *
 * @example
 * ```typescript
 * await graphApi.uploadFile(...);
 * showSuccessToast("Upload Complete", "File uploaded successfully");
 * ```
 */
export function showSuccessToast(title: string, description?: string): void {
  toast({
    title,
    description,
  });
}

/**
 * Show warning toast notification
 *
 * @param title - Warning message title
 * @param description - Warning message description
 *
 * @example
 * ```typescript
 * showWarningToast("File Size Limit", "File size should not exceed 250GB");
 * ```
 */
export function showWarningToast(title: string, description: string): void {
  toast({
    variant: "default",
    title,
    description,
  });
}

/**
 * Show info toast notification (for non-error information)
 *
 * @param title - Info message title
 * @param description - Info message description
 *
 * @example
 * ```typescript
 * showInfoToast("Processing", "Your file is being processed");
 * ```
 */
export function showInfoToast(title: string, description: string): void {
  toast({
    title,
    description,
  });
}
