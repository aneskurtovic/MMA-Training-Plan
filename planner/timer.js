globalThis.createRestTimer = function createRestTimer(onTick) {
  let deadline = 0;
  let interval;
  function tick() {
    const seconds = Math.max(0, Math.ceil((deadline - Date.now()) / 1000));
    if (!seconds) clearInterval(interval);
    onTick(seconds, deadline !== 0 && seconds === 0);
  }
  return {
    start(seconds) {
      clearInterval(interval);
      deadline = Date.now() + seconds * 1000;
      interval = setInterval(tick, 250);
      tick();
    },
    stop() {
      deadline = 0;
      tick();
    },
    refresh: tick,
  };
};
