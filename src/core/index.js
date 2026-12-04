/**
 * @fileoverview Ponto único de entrada (Barrel File) do Core de Negócio do Motor de Cota Diária.
 *
 * Reúne todas as constantes, normalizadores, motor de cálculo diário, agregações de RH/Liderança
 * e gerador do Pacote de Integração ERP em JavaScript 100% puro e agnóstico de UI.
 */

export * from "./constants.js";
export * from "./normalizers.js";
export * from "./engine.js";
export * from "./aggregations.js";
export * from "./integrationPackage.js";
