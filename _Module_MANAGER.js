/**
 * =================================================================================================
 * Module_MANAGER - O Coração do Ecossistema "TIMPESTAMP ARCHITECTURE"
 * Sistema centralizado para registro e acesso a todos os módulos, garantindo
 * disponibilidade e consistência em qualquer contexto de execução.
 *                                     Versão: 1.0
 * =================================================================================================
 */
const Module_MANAGER = (() => {
  const MODULOS_REGISTRADOS = new Map();

  const registrar = (nomeModulo, instanciaModulo) => {
    if (!nomeModulo || typeof instanciaModulo !== 'object') {
      console.error(`[MANAGER] Tentativa de registro inválida para: ${nomeModulo}`);
      return;
    }
    if (MODULOS_REGISTRADOS.has(nomeModulo)) {
        console.warn(`[MANAGER] ⚠️ Módulo '${nomeModulo}' está sendo registrado novamente.`);
    }
    MODULOS_REGISTRADOS.set(nomeModulo, instanciaModulo);
    console.log(`[MANAGER] ✅ Módulo '${nomeModulo}' registrado com sucesso.`);
  };

  const get = (nomeModulo) => {
    if (!MODULOS_REGISTRADOS.has(nomeModulo)) {
      console.error(`[MANAGER] ❌ Módulo '${nomeModulo}' não foi encontrado. Módulos disponíveis: [${listar().join(', ')}]`);
      return null;
    }
    return MODULOS_REGISTRADOS.get(nomeModulo);
  };

  const listar = () => Array.from(MODULOS_REGISTRADOS.keys());

  return { registrar, get, listar, info: { nome: 'Module_MANAGER', versao: '1.0' } };
})();