export type SoundCue = "sortTick" | "sortComplete" | "done" | "reopen";

interface Voice {
  group: "tick" | "chime";
  stop: () => void;
}

const MASTER_VOLUME = 0.55;
const MAX_VOICES = 4;
const MAX_CHIME_VOICES = 2;
const MIN_TICK_GAP_SEC = 0.036;
const MIN_CHIME_GAP_SEC = 0.04;

let ctx: AudioContext | null = null;
let masterGain: GainNode | null = null;
let reverbNode: ConvolverNode | null = null;
let noiseBuffer: AudioBuffer | null = null;

const activeVoices: Voice[] = [];
let lastTickAt = -1;
let lastDoneAt = -1;

function buildWarmReverbIR(audioCtx: AudioContext, durationSec = 1.75, decayPower = 2.6): AudioBuffer {
  const sr = audioCtx.sampleRate;
  const len = Math.floor(sr * durationSec);
  const preDelay = Math.floor(sr * 0.015);
  const ir = audioCtx.createBuffer(2, len, sr);

  for (let ch = 0; ch < 2; ch++) {
    const data = ir.getChannelData(ch);
    let lp1 = 0;
    let lp2 = 0;
    for (let i = preDelay; i < len; i++) {
      const t = (i - preDelay) / (len - preDelay);
      const onset = Math.min(1, (i - preDelay) / (sr * 0.014));
      const decay = Math.pow(1 - t, decayPower);
      const alpha = 0.26 - t * 0.15;
      lp1 += alpha * (Math.random() * 2 - 1 - lp1);
      lp2 += alpha * (lp1 - lp2);
      data[i] = lp2 * decay * onset * 0.92;
    }
  }
  return ir;
}

function ensureAudio(): AudioContext | null {
  if (typeof window === "undefined") return null;
  if (!ctx) {
    const AudioCtx =
      window.AudioContext || (window as unknown as { webkitAudioContext?: typeof AudioContext }).webkitAudioContext;
    if (!AudioCtx) return null;

    ctx = new AudioCtx();

    const comp = ctx.createDynamicsCompressor();
    comp.threshold.value = -12;
    comp.knee.value = 18;
    comp.ratio.value = 5;
    comp.attack.value = 0.003;
    comp.release.value = 0.1;

    masterGain = ctx.createGain();
    masterGain.gain.value = MASTER_VOLUME;

    reverbNode = ctx.createConvolver();
    reverbNode.buffer = buildWarmReverbIR(ctx);

    const hpf = ctx.createBiquadFilter();
    hpf.type = "highpass";
    hpf.frequency.value = 155;

    const lpf = ctx.createBiquadFilter();
    lpf.type = "lowpass";
    lpf.frequency.value = 2600;

    const reverbReturn = ctx.createGain();
    reverbReturn.gain.value = 0.92;

    reverbNode.connect(hpf);
    hpf.connect(lpf);
    lpf.connect(reverbReturn);
    reverbReturn.connect(masterGain);

    masterGain.connect(comp);
    comp.connect(ctx.destination);

    // Pre-bake 0.4s mono white noise buffer (zero per-tick buffer allocations)
    const len = Math.floor(ctx.sampleRate * 0.4);
    noiseBuffer = ctx.createBuffer(1, len, ctx.sampleRate);
    const ch = noiseBuffer.getChannelData(0);
    for (let i = 0; i < len; i++) ch[i] = Math.random() * 2 - 1;
  }

  if (ctx.state === "suspended") {
    void ctx.resume().catch(() => {});
  }
  return ctx;
}

function applyEnvelope(param: AudioParam, t: number, peak: number, attack: number, decay: number) {
  param.setValueAtTime(0.0001, t);
  param.linearRampToValueAtTime(peak, t + attack);
  param.exponentialRampToValueAtTime(0.0001, t + attack + decay);
}

/**
 * Allocates a bounded voice group; steals the oldest voice in its category (or overall)
 * when caps are hit so rapid bursts or spamming never exhaust audio nodes or muddy the mix.
 */
function createVoiceGroup(audioCtx: AudioContext, group: Voice["group"], durationSec: number) {
  if (group === "chime") {
    let chimeCount = activeVoices.filter((v) => v.group === "chime").length;
    while (chimeCount >= MAX_CHIME_VOICES) {
      const idx = activeVoices.findIndex((v) => v.group === "chime");
      if (idx === -1) break;
      activeVoices.splice(idx, 1)[0].stop();
      chimeCount--;
    }
  }
  while (activeVoices.length >= MAX_VOICES) {
    activeVoices.shift()?.stop();
  }

  const dryBus = audioCtx.createGain();
  const wetBus = audioCtx.createGain();
  dryBus.connect(masterGain!);
  wetBus.connect(reverbNode!);

  const sources: AudioScheduledSourceNode[] = [];
  let released = false;
  let cleanupTimer: number | null = null;

  const dispose = () => {
    if (released) return;
    released = true;
    if (cleanupTimer !== null) {
      window.clearTimeout(cleanupTimer);
      cleanupTimer = null;
    }
    const idx = activeVoices.indexOf(voice);
    if (idx !== -1) activeVoices.splice(idx, 1);
    for (const s of sources) {
      try {
        s.stop();
      } catch {
        // Already stopped
      }
      s.disconnect();
    }
    dryBus.disconnect();
    wetBus.disconnect();
  };

  const voice: Voice = {
    group,
    stop() {
      if (released) return;
      const now = audioCtx.currentTime;
      dryBus.gain.cancelScheduledValues(now);
      dryBus.gain.setValueAtTime(Math.max(0.0001, dryBus.gain.value), now);
      dryBus.gain.exponentialRampToValueAtTime(0.0001, now + 0.012);
      wetBus.gain.cancelScheduledValues(now);
      wetBus.gain.setValueAtTime(Math.max(0.0001, wetBus.gain.value), now);
      wetBus.gain.exponentialRampToValueAtTime(0.0001, now + 0.012);
      window.setTimeout(dispose, 18);
    },
  };

  activeVoices.push(voice);
  cleanupTimer = window.setTimeout(dispose, Math.ceil((durationSec + 0.1) * 1000));

  const route = (node: AudioNode, reverbSend = 0) => {
    node.connect(dryBus);
    if (reverbSend > 0.001) {
      const send = audioCtx.createGain();
      send.gain.value = reverbSend;
      node.connect(send);
      send.connect(wetBus);
    }
  };

  const tone = (
    t: number,
    opts: {
      type?: OscillatorType;
      freq: number;
      freqEnd?: number;
      rampDur?: number;
      peak: number;
      attack: number;
      decay: number;
      detune?: number;
      reverbSend?: number;
    }
  ) => {
    const osc = audioCtx.createOscillator();
    osc.type = opts.type ?? "sine";
    osc.frequency.setValueAtTime(opts.freq, t);
    if (opts.freqEnd !== undefined) {
      osc.frequency.exponentialRampToValueAtTime(opts.freqEnd, t + (opts.rampDur ?? opts.attack + opts.decay));
    }
    if (opts.detune) osc.detune.setValueAtTime(opts.detune, t);

    const g = audioCtx.createGain();
    applyEnvelope(g.gain, t, opts.peak, opts.attack, opts.decay);
    osc.connect(g);
    route(g, opts.reverbSend);

    osc.start(t);
    osc.stop(t + opts.attack + opts.decay + 0.04);
    sources.push(osc);
  };

  const noise = (
    t: number,
    opts: { filterType: BiquadFilterType; freq: number; q: number; peak: number; attack: number; decay: number }
  ) => {
    if (!noiseBuffer) return;
    const src = audioCtx.createBufferSource();
    src.buffer = noiseBuffer;

    const filt = audioCtx.createBiquadFilter();
    filt.type = opts.filterType;
    filt.frequency.setValueAtTime(opts.freq, t);
    filt.Q.value = opts.q;

    const g = audioCtx.createGain();
    applyEnvelope(g.gain, t, opts.peak, opts.attack, opts.decay);

    src.connect(filt);
    filt.connect(g);
    route(g, 0);

    const offset = Math.random() * 0.25;
    src.start(t, offset, opts.attack + opts.decay + 0.02);
    sources.push(src);
  };

  const rhodes = (t: number, freq: number, peak: number, decay: number, reverbSend: number) => {
    const carrier = audioCtx.createOscillator();
    const mod = audioCtx.createOscillator();
    const modGain = audioCtx.createGain();
    const filt = audioCtx.createBiquadFilter();
    const out = audioCtx.createGain();

    carrier.type = "sine";
    carrier.frequency.setValueAtTime(freq, t);
    mod.type = "sine";
    mod.frequency.setValueAtTime(freq * 3, t);
    modGain.gain.setValueAtTime(freq * 0.45, t);
    modGain.gain.exponentialRampToValueAtTime(0.01, t + 0.055);

    filt.type = "lowpass";
    filt.frequency.setValueAtTime(1900, t);
    filt.frequency.exponentialRampToValueAtTime(680, t + decay);

    applyEnvelope(out.gain, t, peak, 0.005, decay);

    mod.connect(modGain);
    modGain.connect(carrier.frequency);
    carrier.connect(filt);
    filt.connect(out);
    route(out, reverbSend);

    carrier.start(t);
    mod.start(t);
    carrier.stop(t + decay + 0.05);
    mod.stop(t + 0.1);
    sources.push(carrier, mod);
  };

  const shimmerBell = (t: number, freq: number, peak: number, decay: number, reverbSend: number) => {
    tone(t, { freq, peak, attack: 0.005, decay, reverbSend });
    tone(t, { freq: freq * 2, peak: peak * 0.22, attack: 0.004, decay: decay * 0.45, reverbSend: reverbSend * 0.7 });
    tone(t, { freq: freq * 3, peak: peak * 0.035, attack: 0.003, decay: decay * 0.2, reverbSend: reverbSend * 0.4 });
    tone(t, { freq, detune: 3.2, peak: peak * 0.32, attack: 0.007, decay: decay * 1.08, reverbSend: reverbSend * 1.15 });
    tone(t, { freq, detune: -3.2, peak: peak * 0.26, attack: 0.008, decay: decay * 1.02, reverbSend: reverbSend * 1.15 });
    noise(t, { filterType: "lowpass", freq: Math.min(1600, freq * 3), q: 0.7, peak: peak * 0.1, attack: 0.001, decay: 0.009 });
  };

  return { tone, noise, rhodes, shimmerBell };
}

// --- Sound Cues ---

/** A1: Mechanical Detent (watch crown / scroll wheel) */
function playSortTick(audioCtx: AudioContext) {
  const now = audioCtx.currentTime;
  if (now - lastTickAt < MIN_TICK_GAP_SEC) return;
  lastTickAt = now;

  const p = 1 + (Math.random() - 0.5) * 0.035;
  const v = createVoiceGroup(audioCtx, "tick", 0.05);
  v.noise(now, { filterType: "bandpass", freq: 3100 * p, q: 4.5, peak: 0.22, attack: 0.0008, decay: 0.01 });
  v.tone(now, {
    type: "triangle",
    freq: 1450 * p,
    freqEnd: 460 * p,
    rampDur: 0.008,
    peak: 0.14,
    attack: 0.0008,
    decay: 0.012,
  });
}

/** Soft V -> I resolve (G4 -> C5) at end of Sort */
function playSortComplete(audioCtx: AudioContext) {
  const t = audioCtx.currentTime + 0.09;
  const v = createVoiceGroup(audioCtx, "chime", 0.65);
  v.tone(t, { freq: 392.0, peak: 0.13, attack: 0.006, decay: 0.24, reverbSend: 0.2 });
  v.tone(t + 0.06, { freq: 523.25, peak: 0.14, attack: 0.006, decay: 0.44, reverbSend: 0.45 });
}

/** R6: Plagal "Put to Rest" Cadence (IV -> I in G, Just Intonation, stereo hall bloom on resolution) */
function playDone(audioCtx: AudioContext) {
  const now = audioCtx.currentTime;
  if (now - lastDoneAt < MIN_CHIME_GAP_SEC) return;
  lastDoneAt = now;

  const G3 = 196.0;
  const gap = 0.104;
  const r = 0.6;
  const v = createVoiceGroup(audioCtx, "chime", gap + 1.05);

  // Beat 1 — Subdominant IV: C4 (4/3) + E4 (5/3), warm & dry
  v.rhodes(now, G3 * (4 / 3), 0.19, gap + 0.09, r * 0.15);
  v.rhodes(now, G3 * (5 / 3), 0.15, gap + 0.09, r * 0.15);

  // Beat 2 — Tonic I: G3 + Just 5th D4 (3/2) + wide Just 10th B4 (5/2) shimmer in stereo hall
  v.rhodes(now + gap, G3, 0.23, 0.72, r * 0.65);
  v.rhodes(now + gap, G3 * (3 / 2), 0.16, 0.76, r * 0.95);
  v.shimmerBell(now + gap, G3 * (5 / 2), 0.18, 0.9, r * 1.3);
}

/** Reopen: gentle I -> V half-cadence (C4 -> G3) */
function playReopen(audioCtx: AudioContext) {
  const now = audioCtx.currentTime;
  const v = createVoiceGroup(audioCtx, "chime", 0.3);
  v.tone(now, { freq: 261.63, peak: 0.13, attack: 0.004, decay: 0.09, reverbSend: 0.08 });
  v.tone(now + 0.06, { freq: 196.0, peak: 0.12, attack: 0.004, decay: 0.15, reverbSend: 0.12 });
}

const CUE_HANDLERS: Record<SoundCue, (audioCtx: AudioContext) => void> = {
  sortTick: playSortTick,
  sortComplete: playSortComplete,
  done: playDone,
  reopen: playReopen,
};

/** Call once on the first user gesture so async callbacks (e.g. Sort/PATCH) play immediately. */
export function unlockSfx() {
  try {
    ensureAudio();
  } catch {
    // Ignore audio initialization failures
  }
}

export function playSfx(cue: SoundCue) {
  try {
    const audioCtx = ensureAudio();
    if (!audioCtx || (cue === "sortTick" && audioCtx.state !== "running")) return;
    CUE_HANDLERS[cue](audioCtx);
  } catch {
    // Never let audio errors interrupt app behavior
  }
}

/** Diagnostic helper for verifying voice-cap invariants in tests. */
export const getActiveVoiceCount = () => activeVoices.length;
