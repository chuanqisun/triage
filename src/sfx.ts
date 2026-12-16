import type { SoundCue } from "./store.ts";

interface Voice {
  group: "tick" | "chime";
  stop: () => void;
}

const MASTER_VOLUME = 0.55;
const MAX_VOICES = 4;
const MAX_CHIME_VOICES = 2;
const MIN_TICK_GAP_SEC = 0.036;
const MIN_CHIME_GAP_SEC = 0.04;
const BELL_PARTIALS: ReadonlyArray<[number, number, number, number, number, number]> = [
  [1, 0, 1, 0.005, 1, 1],
  [2, 0, 0.22, 0.004, 0.45, 0.7],
  [3, 0, 0.035, 0.003, 0.2, 0.4],
  [1, 3.2, 0.32, 0.007, 1.08, 1.15],
  [1, -3.2, 0.26, 0.008, 1.02, 1.15],
];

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
      const alpha = 0.26 - t * 0.15;
      lp1 += alpha * (Math.random() * 2 - 1 - lp1);
      lp2 += alpha * (lp1 - lp2);
      data[i] = lp2 * Math.pow(1 - t, decayPower) * onset * 0.92;
    }
  }
  return ir;
}

function ensureAudio(): AudioContext | null {
  if (typeof AudioContext === "undefined") return null;
  if (!ctx) {
    ctx = new AudioContext();
    const comp = new DynamicsCompressorNode(ctx, {
      threshold: -12,
      knee: 18,
      ratio: 5,
      attack: 0.003,
      release: 0.1,
    });
    masterGain = new GainNode(ctx, { gain: MASTER_VOLUME });
    reverbNode = new ConvolverNode(ctx, { buffer: buildWarmReverbIR(ctx) });
    reverbNode
      .connect(new BiquadFilterNode(ctx, { type: "highpass", frequency: 155 }))
      .connect(new BiquadFilterNode(ctx, { type: "lowpass", frequency: 2600 }))
      .connect(new GainNode(ctx, { gain: 0.92 }))
      .connect(masterGain);
    masterGain.connect(comp).connect(ctx.destination);

    const len = Math.floor(ctx.sampleRate * 0.4);
    noiseBuffer = ctx.createBuffer(1, len, ctx.sampleRate);
    const ch = noiseBuffer.getChannelData(0);
    for (let i = 0; i < len; i++) ch[i] = Math.random() * 2 - 1;
  }
  if (ctx.state === "suspended") void ctx.resume().catch(() => {});
  return ctx;
}

const applyEnvelope = (p: AudioParam, t: number, peak: number, attack: number, decay: number) => {
  p.setValueAtTime(0.0001, t);
  p.linearRampToValueAtTime(peak, t + attack);
  p.exponentialRampToValueAtTime(0.0001, t + attack + decay);
};

const fadeBus = (bus: GainNode, now: number) => {
  bus.gain.cancelScheduledValues(now);
  bus.gain.setValueAtTime(Math.max(0.0001, bus.gain.value), now);
  bus.gain.exponentialRampToValueAtTime(0.0001, now + 0.012);
};

function createVoiceGroup(audioCtx: AudioContext, group: Voice["group"], durationSec: number) {
  if (group === "chime") {
    const chimes = activeVoices.filter((v) => v.group === "chime");
    for (let i = 0; i <= chimes.length - MAX_CHIME_VOICES; i++) {
      const idx = activeVoices.indexOf(chimes[i]);
      if (idx !== -1) activeVoices.splice(idx, 1);
      chimes[i].stop();
    }
  }
  while (activeVoices.length >= MAX_VOICES) activeVoices.shift()?.stop();

  const dryBus = new GainNode(audioCtx);
  const wetBus = new GainNode(audioCtx);
  dryBus.connect(masterGain!);
  wetBus.connect(reverbNode!);

  const sources: AudioScheduledSourceNode[] = [];
  let released = false;
  let cleanupTimer: number | null = null;

  const dispose = () => {
    if (released) return;
    released = true;
    if (cleanupTimer !== null) window.clearTimeout(cleanupTimer);
    cleanupTimer = null;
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
      fadeBus(dryBus, now);
      fadeBus(wetBus, now);
      window.setTimeout(dispose, 18);
    },
  };

  activeVoices.push(voice);
  cleanupTimer = window.setTimeout(dispose, Math.ceil((durationSec + 0.1) * 1000));

  const route = (node: AudioNode, reverbSend = 0) => {
    node.connect(dryBus);
    if (reverbSend > 0.001) node.connect(new GainNode(audioCtx, { gain: reverbSend })).connect(wetBus);
  };

  const tone = (
    t: number,
    o: {
      type?: OscillatorType;
      freq: number;
      freqEnd?: number;
      rampDur?: number;
      peak: number;
      attack: number;
      decay: number;
      detune?: number;
      reverbSend?: number;
      lowpass?: number;
    }
  ) => {
    const osc = new OscillatorNode(audioCtx, {
      type: o.type ?? "sine",
      frequency: o.freq,
      detune: o.detune ?? 0,
    });
    if (o.freqEnd !== undefined) {
      osc.frequency.setValueAtTime(o.freq, t);
      osc.frequency.exponentialRampToValueAtTime(o.freqEnd, t + (o.rampDur ?? o.attack + o.decay));
    }
    const g = new GainNode(audioCtx);
    applyEnvelope(g.gain, t, o.peak, o.attack, o.decay);
    if (o.lowpass !== undefined) {
      const filt = new BiquadFilterNode(audioCtx, { type: "lowpass", frequency: o.lowpass });
      filt.frequency.setValueAtTime(o.lowpass, t);
      filt.frequency.exponentialRampToValueAtTime(Math.max(360, o.lowpass * 0.38), t + o.attack + o.decay);
      osc.connect(filt).connect(g);
    } else {
      osc.connect(g);
    }
    route(g, o.reverbSend);
    osc.start(t);
    osc.stop(t + o.attack + o.decay + 0.04);
    sources.push(osc);
  };

  const noise = (
    t: number,
    o: { filterType: BiquadFilterType; freq: number; q: number; peak: number; attack: number; decay: number }
  ) => {
    if (!noiseBuffer) return;
    const src = new AudioBufferSourceNode(audioCtx, { buffer: noiseBuffer });
    const g = new GainNode(audioCtx);
    applyEnvelope(g.gain, t, o.peak, o.attack, o.decay);
    src.connect(new BiquadFilterNode(audioCtx, { type: o.filterType, frequency: o.freq, Q: o.q })).connect(g);
    route(g, 0);
    src.start(t, Math.random() * 0.25, o.attack + o.decay + 0.02);
    sources.push(src);
  };

  const rhodes = (t: number, freq: number, peak: number, decay: number, reverbSend: number) => {
    const carrier = new OscillatorNode(audioCtx, { frequency: freq });
    const mod = new OscillatorNode(audioCtx, { frequency: freq * 3 });
    const modGain = new GainNode(audioCtx, { gain: freq * 0.45 });
    const filt = new BiquadFilterNode(audioCtx, { type: "lowpass", frequency: 1900 });
    const out = new GainNode(audioCtx);

    modGain.gain.setValueAtTime(freq * 0.45, t);
    modGain.gain.exponentialRampToValueAtTime(0.01, t + 0.055);
    filt.frequency.setValueAtTime(1900, t);
    filt.frequency.exponentialRampToValueAtTime(680, t + decay);
    applyEnvelope(out.gain, t, peak, 0.005, decay);

    mod.connect(modGain).connect(carrier.frequency);
    carrier.connect(filt).connect(out);
    route(out, reverbSend);
    carrier.start(t);
    mod.start(t);
    carrier.stop(t + decay + 0.05);
    mod.stop(t + 0.1);
    sources.push(carrier, mod);
  };

  const felt = (t: number, freq: number, peak: number, decay: number, reverbSend: number) => {
    tone(t, { freq, peak: peak * 0.85, attack: 0.006, decay, reverbSend });
    tone(t, { type: "triangle", freq, peak: peak * 0.3, attack: 0.004, decay: decay * 0.52, lowpass: freq * 3.2, reverbSend: reverbSend * 0.8 });
    tone(t, { freq: freq * 2, peak: peak * 0.15, attack: 0.004, decay: decay * 0.38, reverbSend: reverbSend * 0.65 });
    noise(t, { filterType: "lowpass", freq: 780, q: 0.7, peak: peak * 0.11, attack: 0.001, decay: 0.01 });
  };

  const bass = (t: number, freq: number, peak: number, decay: number, reverbSend: number) => {
    tone(t, { freq, peak: peak * 0.9, attack: 0.007, decay, reverbSend: reverbSend * 0.35 });
    tone(t, { freq: freq * 2, peak: peak * 0.42, attack: 0.005, decay: decay * 0.72, reverbSend });
    tone(t, { freq: freq * 3, peak: peak * 0.14, attack: 0.004, decay: decay * 0.42, reverbSend: reverbSend * 0.8 });
    tone(t, { freq: freq * 1.65, freqEnd: freq, rampDur: 0.022, peak: peak * 0.22, attack: 0.002, decay: 0.048 });
    noise(t, { filterType: "lowpass", freq: 420, q: 0.7, peak: peak * 0.12, attack: 0.001, decay: 0.016 });
  };

  const shimmerBell = (t: number, freq: number, peak: number, decay: number, reverbSend: number) => {
    for (const [mult, detune, peakMul, attack, decayMul, revMul] of BELL_PARTIALS) {
      tone(t, { freq: freq * mult, detune, peak: peak * peakMul, attack, decay: decay * decayMul, reverbSend: reverbSend * revMul });
    }
    noise(t, { filterType: "lowpass", freq: Math.min(1600, freq * 3), q: 0.7, peak: peak * 0.1, attack: 0.001, decay: 0.009 });
  };

  return { tone, noise, rhodes, felt, bass, shimmerBell };
}

const CUE_HANDLERS: Record<SoundCue, (audioCtx: AudioContext) => void> = {
  sortTick(audioCtx) {
    const now = audioCtx.currentTime;
    if (now - lastTickAt < MIN_TICK_GAP_SEC) return;
    lastTickAt = now;
    const p = 1 + (Math.random() - 0.5) * 0.035;
    const v = createVoiceGroup(audioCtx, "tick", 0.05);
    v.noise(now, { filterType: "bandpass", freq: 3100 * p, q: 4.5, peak: 0.22, attack: 0.0008, decay: 0.01 });
    v.tone(now, { type: "triangle", freq: 1450 * p, freqEnd: 460 * p, rampDur: 0.008, peak: 0.14, attack: 0.0008, decay: 0.012 });
  },
  sortComplete(audioCtx) {
    const t = audioCtx.currentTime + 0.09;
    const v = createVoiceGroup(audioCtx, "chime", 0.65);
    v.tone(t, { freq: 392.0, peak: 0.13, attack: 0.006, decay: 0.24, reverbSend: 0.2 });
    v.tone(t + 0.06, { freq: 523.25, peak: 0.14, attack: 0.006, decay: 0.44, reverbSend: 0.45 });
  },
  done(audioCtx) {
    const now = audioCtx.currentTime;
    if (now - lastDoneAt < MIN_CHIME_GAP_SEC) return;
    lastDoneAt = now;
    const G3 = 196.0;
    const gap = 0.104;
    const r = 0.6;
    const v = createVoiceGroup(audioCtx, "chime", gap + 1.05);
    v.rhodes(now, G3 * (4 / 3), 0.19, gap + 0.09, r * 0.15);
    v.rhodes(now, G3 * (5 / 3), 0.15, gap + 0.09, r * 0.15);
    v.rhodes(now + gap, G3, 0.23, 0.72, r * 0.65);
    v.rhodes(now + gap, G3 * (3 / 2), 0.16, 0.76, r * 0.95);
    v.shimmerBell(now + gap, G3 * (5 / 2), 0.18, 0.9, r * 1.3);
  },
  reopen(audioCtx) {
    const now = audioCtx.currentTime;
    const v = createVoiceGroup(audioCtx, "chime", 0.3);
    v.tone(now, { freq: 261.63, peak: 0.13, attack: 0.004, decay: 0.09, reverbSend: 0.08 });
    v.tone(now + 0.06, { freq: 196.0, peak: 0.12, attack: 0.004, decay: 0.15, reverbSend: 0.12 });
  },
  clean(audioCtx) {
    const now = audioCtx.currentTime;
    const G2 = 98.0;
    const G3 = 196.0;
    const gap = 0.13;
    const r = 0.6;
    const v = createVoiceGroup(audioCtx, "chime", gap + 1.6);
    v.bass(now, G2 * (4 / 3), 0.2, gap + 0.14, r * 0.18);
    v.rhodes(now, G3 * (4 / 3), 0.16, gap + 0.12, r * 0.18);
    v.rhodes(now, G3 * (5 / 3), 0.13, gap + 0.12, r * 0.18);
    const t2 = now + gap;
    v.bass(t2, G2, 0.3, 1.38, r * 0.36);
    v.felt(t2, G3, 0.18, 1.18, r * 0.65);
    v.rhodes(t2, G3 * (5 / 4), 0.13, 1.12, r * 0.85);
    v.rhodes(t2, G3 * (3 / 2), 0.14, 1.18, r * 0.95);
    v.shimmerBell(t2 + 0.008, G3 * 2, 0.19, 1.38, r * 1.35);
  },
};

export function unlockSfx() {
  try {
    ensureAudio();
  } catch {
    // Ignore audio init errors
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
