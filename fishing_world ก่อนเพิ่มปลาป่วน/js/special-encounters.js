window.SpecialEncounters = (function () {
  const registry = [];

  /**
   * Register a special spot for return-travel random encounters.
   * @param {{ id: string, titleTh: string, titleEn: string, weight?: number, isEligible: () => boolean, mountEncounter: (bodyEl: HTMLElement, options: object) => void }} entry
   */
  function register(entry) {
    if (!entry || !entry.id || typeof entry.isEligible !== "function" || typeof entry.mountEncounter !== "function") {
      return;
    }
    const idx = registry.findIndex((item) => item.id === entry.id);
    if (idx >= 0) {
      registry[idx] = entry;
    } else {
      registry.push(entry);
    }
  }

  function getEligible() {
    return registry.filter((entry) => {
      try {
        return !!entry.isEligible();
      } catch (e) {
        return false;
      }
    });
  }

  function pickRandomEligible() {
    const eligible = getEligible();
    if (!eligible.length) return null;
    let totalWeight = 0;
    for (const item of eligible) {
      const w = Number(item.weight);
      totalWeight += w > 0 ? w : 1;
    }
    let roll = Math.random() * totalWeight;
    for (const item of eligible) {
      const w = Number(item.weight);
      roll -= w > 0 ? w : 1;
      if (roll <= 0) return item;
    }
    return eligible[eligible.length - 1];
  }

  return {
    register,
    getEligible,
    pickRandomEligible,
    list: () => registry.slice(),
  };
})();
