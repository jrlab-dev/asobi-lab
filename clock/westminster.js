// からくりの進行表と鐘の音。音と動きは同じ進行表の秒数を使う。
const E = 329.63, Gs = 415.30, Fs = 369.99, B = 246.94;
const chimePhrases = [[E, Gs, Fs, B], [E, Fs, Gs, E], [Gs, E, Fs, B], [B, Fs, Gs, E]];

function towerStrikeCount(hour) {
    return hour % 12 || 12;
}

/*
 * notes: 旋律 / strikes: 大鐘 / enter: 左右の登場 / bow: おじぎ / close: 閉まり始め / end: 終わり
 * hourAt: 毎正時に合わせる位置。大鐘の第一打、または演出の始まり。
 */
function makeClockScore(sound, hour, full) {
    const score = { hour, full, notes: [], strikes: [], hourAt: 0, joinAt: 0 };
    const melody = (phrases, start, beat) => phrases.forEach((phrase, bar) => phrase.forEach((pitch, i) => {
        score.notes.push({ at: start + (bar * 5 + i) * beat, pitch, bell: [B, E, Fs, Gs].indexOf(pitch) });
    }));
    if (sound === 'bigben') {
        const count = towerStrikeCount(hour);
        const first = full ? 26.5 : 4.4;
        // 短い版は何時でも約15秒以内。打数は減らさず間隔を詰める。
        const interval = full ? 4.5 : Math.min(1.5, 8 / Math.max(1, count - 1));
        if (full) melody(chimePhrases, 1.5, 1.2);
        else melody([chimePhrases[3]], 1.2, 0.55);
        for (let i = 0; i < count; i++) score.strikes.push(first + i * interval);
        const last = score.strikes[count - 1];
        score.enter = full ? [7, 13] : [0.9, 1.7];
        score.bow = last + (full ? 1.7 : 1);
        score.close = score.bow + (full ? 1.8 : 0.9);
        score.end = score.close + 1.3;
        score.hourAt = first;
        score.ringScale = full ? 1 : 0.5;
    } else if (sound === 'westminster') {
        melody(chimePhrases, 1.2, 0.67);
        Object.assign(score, { enter: [4.2, 7.6], bow: 14.2, close: 15.4, end: 16.7 });
    } else {
        [[1.2, 523.25], [2.8, 659.25], [3.55, 587.33], [5.25, 783.99], [6.4, 1046.5]].forEach(([at, pitch], i) => {
            score.notes.push({ at, pitch, bell: i % 4, soft: true });
        });
        Object.assign(score, { enter: [1.8, 2.7], bow: 7.1, close: 8.1, end: 9.4 });
    }
    return score;
}

const bellSounds = {
    // 低い唸り、打音の芯、短く消える金属音を別々に減衰させる。
    chime: [[0.5, 0.052, 2.85], [1, 0.18, 2.6], [1.2, 0.046, 1.8], [2.005, 0.070, 1.35], [2.98, 0.035, 0.58], [4.17, 0.021, 0.24]],
    great: [[0.5, 0.14, 4.8], [1, 0.22, 4.2], [1.2, 0.075, 3.2], [2.004, 0.092, 2.6], [2.97, 0.048, 1.45], [4.18, 0.025, 0.46]],
    soft: [[1, 0.075, 0.85]]
};

// 進行表のfrom秒目から鳴らす。途中から始めたときは、過ぎた音を鳴らさない。戻り値は停止。
function ringClockScore(context, score, from = 0, onEnded = () => {}) {
    const now = context.currentTime;
    const output = context.createGain();
    output.connect(context.destination);
    const voices = new Set();
    let stopping = false;
    function strike(at, pitch, spectrum, scale) {
        if (at < from - 0.05) return;
        const time = now + Math.max(0, at - from);
        for (const [ratio, level, fullDecay] of spectrum) {
            const decay = fullDecay * scale;
            const voice = context.createOscillator();
            const envelope = context.createGain();
            voice.frequency.value = pitch * ratio;
            envelope.gain.setValueAtTime(0, time);
            envelope.gain.linearRampToValueAtTime(level, time + 0.012);
            envelope.gain.exponentialRampToValueAtTime(0.00005, time + decay);
            voice.connect(envelope);
            envelope.connect(output);
            voices.add(voice);
            voice.onended = () => {
                voice.disconnect();
                envelope.disconnect();
                voices.delete(voice);
                if (!voices.size) {
                    output.disconnect();
                    if (!stopping) onEnded();
                }
            };
            voice.start(time);
            voice.stop(time + decay + 0.02);
        }
    }
    const scale = score.ringScale || 1;
    for (const note of score.notes) strike(note.at, note.pitch, note.soft ? bellSounds.soft : bellSounds.chime, scale);
    for (const at of score.strikes) strike(at, E / 2, bellSounds.great, scale);
    return () => {
        if (stopping) return;
        stopping = true;
        const time = context.currentTime;
        output.gain.setTargetAtTime(0, time, 0.006);
        for (const voice of voices) voice.stop(time + 0.03);
    };
}
