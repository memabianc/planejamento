"use strict";
// Fases principais da lua (J. Meeus, "Astronomical Algorithms", cap. 49),
// com a data no horário de Brasília.
const MOON_NAMES = [["🌑", "Lua nova"], ["🌓", "Lua crescente"], ["🌕", "Lua cheia"], ["🌗", "Lua minguante"]];

function moonJD(k, q) {
  const T = k / 1236.85, rad = Math.PI / 180;
  const E = 1 - 0.002516 * T - 0.0000074 * T * T;
  const M = (2.5534 + 29.1053567 * k - 0.0000014 * T * T) * rad;
  const P = (201.5643 + 385.81693528 * k + 0.0107582 * T * T) * rad;
  const F = (160.7108 + 390.67050284 * k - 0.0016118 * T * T) * rad;
  const O = (124.7746 - 1.56375588 * k + 0.0020672 * T * T) * rad;
  const s = Math.sin, c = Math.cos;
  let jd = 2451550.09766 + 29.530588861 * k + 0.00015437 * T * T;
  if (q === 0 || q === 2) {
    const a = q === 0 ? [-0.4072, 0.17241, 0.01608, 0.01039, 0.00739, -0.00514, 0.00208]
                      : [-0.40614, 0.17302, 0.01614, 0.01043, 0.00734, -0.00515, 0.00209];
    jd += a[0] * s(P) + a[1] * E * s(M) + a[2] * s(2 * P) + a[3] * s(2 * F) + a[4] * E * s(P - M)
      + a[5] * E * s(P + M) + a[6] * E * E * s(2 * M) - 0.00111 * s(P - 2 * F) - 0.00057 * s(P + 2 * F)
      + 0.00056 * E * s(2 * P + M) - 0.00042 * s(3 * P) + 0.00042 * E * s(M + 2 * F)
      + 0.00038 * E * s(M - 2 * F) - 0.00024 * E * s(2 * P - M) - 0.00017 * s(O);
  } else {
    jd += -0.62801 * s(P) + 0.17172 * E * s(M) - 0.01183 * E * s(P + M) + 0.00862 * s(2 * P) + 0.00804 * s(2 * F)
      + 0.00454 * E * s(P - M) + 0.00204 * E * E * s(2 * M) - 0.0018 * s(P - 2 * F) - 0.0007 * s(P + 2 * F)
      - 0.0004 * s(3 * P) - 0.00034 * E * s(2 * P - M) + 0.00032 * E * s(M + 2 * F) + 0.00032 * E * s(M - 2 * F)
      - 0.00028 * E * E * s(P + 2 * M) + 0.00027 * E * s(2 * P + M) - 0.00017 * s(O);
    const W = 0.00306 - 0.00038 * E * c(M) + 0.00026 * c(P) - 0.00002 * c(P - M) + 0.00002 * c(P + M) + 0.00002 * c(2 * F);
    jd += q === 1 ? W : -W;
  }
  return jd;
}

function moonPhases(year) {
  const out = {}, k0 = Math.floor((year - 2000) * 12.3685) - 1;
  for (let k = k0; k < k0 + 17; k++) for (let q = 0; q < 4; q++) {
    const ms = (moonJD(k + q / 4, q) - 2440587.5) * 864e5 - 69e3 - 3 * 36e5;
    out[new Date(ms).toISOString().slice(0, 10)] = { icon: MOON_NAMES[q][0], name: MOON_NAMES[q][1] };
  }
  return out;
}

const moonCache = {};
const moonOf = date => (moonCache[date.slice(0, 4)] ||= moonPhases(+date.slice(0, 4)))[date];
if (typeof module !== "undefined") module.exports = { moonPhases, moonOf };
