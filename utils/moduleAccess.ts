export const ADMIN_ONLY_MODULE_IDS = new Set([27, 28]);

export const canAccessModule = (moduleId: number, isAdmin: boolean): boolean => {
  return isAdmin || !ADMIN_ONLY_MODULE_IDS.has(moduleId);
};
