export function magnifierWidth(stageWidth) {
  return Math.max(1, Math.min(720, (Number(stageWidth) || 732) - 12));
}
