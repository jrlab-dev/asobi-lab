/* 星の丘の文字板。閉位置と四分割時で同じ原画を使う。 */
const drawHillDial = (() => {
  const plate = document.createElement("canvas");
  plate.width = plate.height = 1440;
  const g = plate.getContext("2d");
  g.translate(720, 720);
  g.scale(9, 9);
  function circle(ctx, x, y, r, color) {
    ctx.beginPath();
    ctx.arc(x, y, r, 0, 2 * Math.PI);
    ctx.fillStyle = color;
    ctx.fill();
  }
  function curve(ctx, points, color) {
    ctx.beginPath();
    ctx.moveTo(...points[0]);
    for (const p of points.slice(1)) ctx.bezierCurveTo(...p);
    ctx.closePath();
    ctx.fillStyle = color;
    ctx.fill();
  }
  function line(ctx, x, y, X, Y, width, color) {
    ctx.beginPath();
    ctx.moveTo(x, y);
    ctx.lineTo(X, Y);
    ctx.lineWidth = width;
    ctx.strokeStyle = color;
    ctx.lineCap = "round";
    ctx.stroke();
  }
  function star(ctx, x, y, r) {
    ctx.save();
    ctx.translate(x, y);
    ctx.beginPath();
    for (let i = 0; i < 8; i++) {
      let a = (i * Math.PI) / 4,
        len = i % 2 ? r * 0.28 : r;
      ctx.lineTo(Math.sin(a) * len, Math.cos(a) * len);
    }
    ctx.closePath();
    ctx.fillStyle = "#f2d48e";
    ctx.fill();
    ctx.restore();
  }
  let sky = g.createLinearGradient(0, -76, 0, 76);
  sky.addColorStop(0, "#15283f");
  sky.addColorStop(0.55, "#387678");
  sky.addColorStop(1, "#9db990");
  g.fillStyle = sky;
  g.fillRect(-80, -80, 160, 160);
  circle(g, -29, -34, 11, "#f7db94");
  circle(g, -25, -38, 10, "#233e51");
  for (const [x, y, r] of [
    [-43, -19, 2],
    [20, -49, 2],
    [42, -24, 2.7],
    [-4, -59, 2.5],
    [3, -29, 1.6],
    [53, 0, 2.2],
    [-62, -6, 2],
    [29, -12, 1.4],
  ])
    star(g, x, y, r);
  curve(
    g,
    [
      [-84, 16],
      [-52, -8, -20, 34, 12, 12],
      [46, -10, 60, -12, 84, -5],
      [84, 90, -82, 90, -84, 16],
    ],
    "#83ac96",
  );
  g.fillStyle = "#2c5254";
  g.fillRect(13, 1, 9, 11);
  curve(
    g,
    [
      [11, 2],
      [15, -8, 21, -8, 25, 2],
    ],
    "#f6d494",
  );
  line(g, 18, -5, 18, -9, 0.8, "#e8ca8a");
  curve(
    g,
    [
      [-84, 23],
      [-56, 4, -20, 7, 10, 28],
      [33, 45, 55, 16, 84, 16],
      [84, 90, -84, 91, -84, 23],
    ],
    "#386865",
  );
  curve(
    g,
    [
      [18, 11],
      [10, 14, 5, 18, 13, 22],
      [45, 35, -44, 46, -13, 78],
      [-6, 80, 5, 80, 11, 78],
      [-32, 47, 47, 37, 16, 22],
      [6, 17, 14, 14, 18, 11],
    ],
    "#dfbd7d",
  );
  for (const [x, y, h] of [
    [-53, 22, 19],
    [-40, 20, 13],
    [56, 29, 17],
    [64, 26, 10],
    [-62, 32, 12],
  ]) {
    line(g, x, y, x, y + h * 0.2, 0.9, "#244c4e");
    for (let k = 0; k < 3; k++) {
      g.beginPath();
      g.moveTo(x, y - h + k * h * 0.22);
      g.lineTo(x - h * (0.19 + 0.035 * k), y - h * 0.5 + k * h * 0.23);
      g.lineTo(x + h * (0.19 + 0.035 * k), y - h * 0.5 + k * h * 0.23);
      g.fillStyle = "#285555";
      g.fill();
    }
  }
  function ease(t) {
    t = Math.max(0, Math.min(1, t));
    return t * t * (3 - 2 * t);
  }
  function progress(t, a, b) {
    return ease((t - a) / (b - a));
  }
  function gear(c, x, y, r, angle) {
    c.save();
    c.translate(x, y);
    c.rotate(angle);
    c.beginPath();
    for (let i = 0; i < 48; i++) {
      const a = (i * Math.PI) / 24,
        rr = i % 4 < 2 ? r : r * 0.84;
      c.lineTo(rr * Math.cos(a), rr * Math.sin(a));
    }
    c.closePath();
    c.fillStyle = "#ac8958";
    c.fill();
    circle(c, 0, 0, r * 0.57, "#323e46");
    for (let i = 0; i < 3; i++) {
      line(
        c,
        0,
        0,
        r * 0.56 * Math.cos(i * 2.094),
        r * 0.56 * Math.sin(i * 2.094),
        1.7,
        "#ac8958",
      );
    }
    circle(c, 0, 0, 2, "#e5c888");
    c.restore();
  }
  // 0→1→0の山。中心の前後で滑らかに上下する。
  function bump(t, center, before, after) {
    return t < center
      ? progress(t, center - before, center)
      : 1 - progress(t, center, center + after);
  }
  // 打った瞬間に揺れ始め、しだいに止まる。
  function swing(t, hits, speed, fade) {
    let angle = 0;
    for (const [at, side] of hits) {
      const d = t - at;
      if (d > 0 && d < 6)
        angle += side * Math.sin(d * speed) * Math.exp(-d * fade);
    }
    return angle;
  }
  function bell(c, x, y, size, angle, color) {
    c.save();
    c.translate(x, y);
    c.rotate(angle);
    c.scale(size, size);
    circle(c, 0, 10.6, 1.7, "#7d5a2e");
    curve(
      c,
      [
        [-8, 10],
        [-5, 7, -6, 0, -2.5, 0],
        [-1, -0.8, 1, -0.8, 2.5, 0],
        [6, 0, 5, 7, 8, 10],
        [4, 11, -4, 11, -8, 10],
      ],
      color,
    );
    line(c, -6.4, 8.4, 6.4, 8.4, 0.7, "#8d6833");
    line(c, -2.9, 2.6, -3.7, 6.6, 0.9, "#fff0bd");
    c.restore();
  }
  function petState(score, t, right, still) {
    const side = right ? 1 : -1;
    const at = Math.max(score.enter[+right], score.joinAt + 0.3);
    const enter = still
      ? 1
      : progress(t, at, at + 0.95) * (1 - progress(t, score.close, score.close + 0.6));
    const first = score.strikes[0];
    // おじぎの前、または途中で止めたときに綱を放す。
    const release = Math.min(score.bow - 0.6, score.close - 0.1);
    const hold = first === undefined
      ? 0
      : progress(t, first - 1.1, first - 0.4) * (1 - progress(t, release, release + 0.3));
    let pull = 0;
    score.strikes.forEach((hit, i) => {
      if (i % 2 === +right) pull = Math.max(pull, bump(t, hit, 0.3, 0.4));
    });
    let sway = 0;
    for (const note of score.notes) sway = Math.max(sway, bump(t, note.at, 0.15, 0.4));
    if (still) pull = sway = 0;
    const x = side * 28;
    const y = 23 + 48 * (1 - enter) + pull * 3 - sway * (1 - hold) * 1.6;
    return {
      right, side, x, y, hold, pull,
      bow: still ? 0 : bump(t, score.bow + 0.45, 0.4, 0.4),
      wave: still ? 0 : Math.sin(progress(t, at + 0.9, at + 2) * 2 * Math.PI) * 0.78,
      // 綱を握る手の位置
      paw: [x - side * 12, y - 6 + pull * 7],
    };
  }
  function pet(c, p) {
    const { right, side: own, hold, bow } = p;
    c.save();
    c.translate(p.x, p.y);
    c.fillStyle = "#bb955a";
    c.fillRect(-15, 13, 30, 3.4);
    c.translate(0, 13);
    c.scale(1 + 0.05 * p.pull, 1 - 0.24 * bow - 0.1 * p.pull);
    c.translate(0, -13);
    const fur = right ? "#9ccfe4" : "#efabc0";
    circle(c, 0, 3, 12, fur);
    c.save();
    c.translate(0, -6 + bow * 2);
    circle(c, -9, -9, 4.6, fur);
    circle(c, 9, -9, 4.6, fur);
    circle(c, 0, 0, 12, fur);
    for (const side of [-1, 1]) {
      circle(c, side * 4.4, -1.2, 1.45, "#413849");
      circle(c, side * 7, 2, 1.6, right ? "#7fb2cf" : "#dd8fa6");
    }
    c.beginPath();
    c.moveTo(-2, 2);
    c.quadraticCurveTo(0, 4.6, 2, 2);
    c.strokeStyle = "#53434c";
    c.lineWidth = 0.9;
    c.stroke();
    c.restore();
    for (const side of [-1, 1]) {
      const inner = side === -own;
      const angle = side * (0.25 + p.wave * (inner ? 1 : 0.24));
      const rest = [
        side * 9 + side * 6 * Math.cos(angle) - 2 * Math.sin(angle),
        3 + side * 6 * Math.sin(angle) + 2 * Math.cos(angle),
      ];
      const grip = [p.paw[0] - p.x, p.paw[1] - p.y];
      const h = inner ? hold : 0;
      line(c, side * 9, 3, rest[0] + (grip[0] - rest[0]) * h, rest[1] + (grip[1] - rest[1]) * h, 4.3, fur);
    }
    c.restore();
  }
  // 打った数だけ、その時刻までの数字のそばに星を灯す。
  function hourStars(c, score, t, still) {
    const gone = still ? 0 : progress(t, score.close, score.close + 0.8);
    score.strikes.forEach((hit, i) => {
      const age = t - hit;
      if (age < 0) return;
      const a = ((i + 1) * Math.PI) / 6;
      const x = Math.sin(a) * 69, y = -Math.cos(a) * 69;
      const pop = still ? 0 : bump(age, 0.12, 0.12, 0.5);
      c.save();
      c.globalAlpha = 1 - gone;
      circle(c, x, y, 7 + pop * 3, "rgba(255, 224, 138, .28)");
      c.translate(x, y);
      c.scale(1.35, 1.35);
      star(c, 0, 0, 4.4 + pop * 2.4);
      c.restore();
    });
  }

  const quadrants = [
    [-1, -1],
    [1, -1],
    [-1, 1],
    [1, 1],
  ];
  function drawPicture(c, photo) {
    if (!photo) {
      c.drawImage(plate, -80, -80, 160, 160);
      return;
    }
    c.fillStyle = "#000";
    c.fillRect(-80, -80, 160, 160);
    c.drawImage(photo.image, photo.x, photo.y, photo.width, photo.height);
  }
  return function drawHillDial(
    c,
    radius,
    shape,
    score,
    elapsed,
    background,
    reducedMotion,
  ) {
    c.save();
    const unit = radius / 100;
    c.scale(unit, unit);
    const widthScale = shape === "ellipse" ? 0.77 : 1;
    c.scale(widthScale, 1);
    let photo = null;
    if (background) {
      photo = {
        image: background.image,
        x: background.x / (unit * widthScale),
        y: background.y / unit,
        width: background.width / (unit * widthScale),
        height: background.height / unit,
      };
    }
    c.beginPath();
    c.arc(0, 0, 76, 0, 2 * Math.PI);
    c.clip();
    const t = elapsed;
    if (!score || t >= score.end) {
      drawPicture(c, photo);
    } else {
      const still = reducedMotion;
      circle(c, 0, 0, 78, "#172e43");
      c.save();
      c.globalAlpha = 0.32;
      if (!still) c.rotate(t * 0.05);
      for (let i = 0; i < 18; i++) {
        c.rotate(Math.PI / 9);
        star(c, 0, -50 + (i % 4) * 9, 1.3 + (i % 3) * 0.4);
      }
      c.restore();
      const turn = still ? 0 : t * 0.86;
      for (const side of [-1, 1]) {
        gear(c, side * 25, -24, 11, side * turn);
        gear(c, side * 43, -16, 9, -side * turn + Math.PI / 12);
      }

      line(c, -37, -52, 37, -52, 1.6, "#ae935f");
      [-31, -19, 19, 31].forEach((x, i) => {
        const hits = score.notes.filter((n) => n.bell === i).map((n) => [n.at, x < 0 ? 1 : -1]);
        const size = [0.72, 0.66, 0.6, 0.54][i];
        bell(c, x, -51, size, still ? 0 : 0.55 * swing(t, hits, 9, 2.4), "#d9b56a");
      });

      const pets = [petState(score, t, false, still), petState(score, t, true, still)];
      if (score.strikes.length) {
        const hits = score.strikes.map((at, i) => [at, i % 2 ? 1 : -1]);
        const lean = still ? 0 : 0.3 * swing(t, hits, 6.2, 1.1);
        for (const p of pets) {
          // 握るまでは綱がまっすぐ垂れている。
          const top = [p.side * 9 * Math.cos(lean), -48 + p.side * 9 * Math.sin(lean)];
          const end = [p.side * 11, 12].map((v, k) => v + (p.paw[k] - v) * p.hold);
          line(c, ...top, ...end, 0.9, "#d8c39a");
          circle(c, ...end, 1.7, "#c8574f");
        }
        c.save();
        c.translate(0, -48);
        c.rotate(lean);
        line(c, -9, 0, 9, 0, 2.6, "#8a6136");
        c.restore();
        bell(c, 0, -47, 1.55, lean, "#ecc468");
      }

      c.save();
      c.beginPath();
      c.rect(-66, -60, 132, 100);
      c.clip();
      pets.forEach((p) => pet(c, p));
      c.restore();
      line(c, -64, 40, 64, 40, 2, "#ae935f");
      quadrants.forEach(([dx, dy], i) => {
        const open = score.joinAt + 0.1 * i, shut = score.close + 0.25 + 0.07 * i;
        const travel = still
          ? 1
          : progress(t, open, open + 1.1) * (1 - progress(t, shut, shut + 0.8));
        c.save();
        c.translate(dx * 45 * travel, dy * 45 * travel);
        c.beginPath();
        c.rect(dx < 0 ? -80 : 0, dy < 0 ? -80 : 0, 80.06, 80.06);
        c.clip();
        drawPicture(c, photo);
        c.restore();
      });
      hourStars(c, score, t, still);
    }
    c.restore();
  };
})();
