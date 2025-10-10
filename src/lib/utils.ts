import { clsx, type ClassValue } from "clsx";
import { twMerge } from "tailwind-merge";

export function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

/**
 * Format a date/time string to a human-readable format
 * - "Just now" for less than 1 minute ago
 * - "X minutes ago" for less than 1 hour ago
 * - "Today at HH:MM AM/PM" for today
 * - "Yesterday at HH:MM AM/PM" for yesterday
 * - "Day, Mon DD, HH:MM AM/PM" for within 7 days
 * - "Mon DD, YYYY" for older dates
 */
export const formatDateTime = (dateString: string): string => {
  const date = new Date(dateString);
  const now = new Date();
  const diffMs = now.getTime() - date.getTime();
  const diffMins = Math.floor(diffMs / 60000);
  const diffHours = Math.floor(diffMs / 3600000);
  const diffDays = Math.floor(diffMs / 86400000);

  // Just now / minutes ago
  if (diffMins < 1) return "Just now";
  if (diffMins < 60) return `${diffMins} minute${diffMins !== 1 ? 's' : ''} ago`;

  // Today
  if (diffHours < 24 && date.getDate() === now.getDate()) {
    return `Today at ${date.toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit', hour12: true })}`;
  }

  // Yesterday
  const yesterday = new Date(now);
  yesterday.setDate(yesterday.getDate() - 1);
  if (date.getDate() === yesterday.getDate() && date.getMonth() === yesterday.getMonth()) {
    return `Yesterday at ${date.toLocaleTimeString('en-US', { hour: 'numeric', minute: '2-digit', hour12: true })}`;
  }

  // This week (within 7 days)
  if (diffDays < 7) {
    return date.toLocaleDateString('en-US', {
      weekday: 'short',
      month: 'short',
      day: 'numeric',
      hour: 'numeric',
      minute: '2-digit',
      hour12: true
    });
  }

  // Older dates
  return date.toLocaleDateString('en-US', {
    month: 'short',
    day: 'numeric',
    year: 'numeric'
  });
};

/**
 * Safely extract error message from unknown error object
 * Handles Graph API errors, standard Errors, and unknown types
 */
export const getErrorMessage = (error: unknown): string => {
  if (error && typeof error === 'object' && 'response' in error) {
    const response = (error as { response?: { data?: { error?: { message?: string } } } }).response;
    return response?.data?.error?.message || "An error occurred";
  }
  if (error instanceof Error) {
    return error.message;
  }
  return "An error occurred";
};

/**
 * Check if an error is a consent required error
 */
export const isConsentError = (error: unknown): boolean => {
  if (error && typeof error === 'object') {
    const err = error as { errorCode?: string; message?: string };
    return err?.errorCode === "consent_required" ||
           err?.message?.includes("AADSTS65001") ||
           err?.message?.includes("has not consented") ||
           false;
  }
  return false;
};

/**
 * Check if an error is a 403 Forbidden error
 */
export const isForbiddenError = (error: unknown): boolean => {
  if (error && typeof error === 'object' && 'response' in error) {
    const response = (error as { response?: { status?: number } }).response;
    return response?.status === 403;
  }
  return false;
};
