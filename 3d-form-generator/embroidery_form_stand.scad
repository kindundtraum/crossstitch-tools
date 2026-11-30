// ===========================================
//  Подставка для вышивки
// ===========================================

// ---------- ПАРАМЕТРЫ ----------
L       = 70;       // длина подставки (по X)
W       = 30;       // ширина подставки (по Y)
T       = 5;        // толщина
shape   = "cloud";  // "oval" | "cloud"
n_cuts  = 2;        // 1 | 2
gap     = 4;        // зазор между вырезами (только при n_cuts = 2)
cut_L   = 13;       // длина выреза (по X)
cut_W   = 1.5;      // ширина выреза (по Y)
cut_r   = 0;        // радиус скругления углов выреза (0 = острые)
$fn     = 96;

// ---------- ПРОВЕРКИ ----------
assert(cut_W < W, "cut_W должен быть меньше W");
assert(n_cuts == 1 || n_cuts == 2, "n_cuts = 1 или 2");
assert(n_cuts == 1 || gap + cut_L <= L - 2,
       "Два выреза не помещаются по длине подставки");

// Предупреждение о близости выреза к краю формы
x_edge = (n_cuts == 1) ? cut_L/2 : (gap/2 + cut_L);
half_w = (W/2) * sqrt(max(0, 1 - (2*x_edge/L)^2));
if (cut_W/2 + 2 > half_w)
    echo("ВНИМАНИЕ: вырез слишком близко к краю — уменьшите cut_L/gap или увеличьте L");

// ---------- ФОРМА ----------
module oval_shape() {
    scale([L/W, 1, 1]) cylinder(r = W/2, h = T);
}

module cloud_shape() {
    br = W/2 * 0.28;                  // базовый радиус «пузыря»
    a  = L/2 - br;                    // полуоси внутреннего эллипса
    b  = W/2 - br;
    n  = max(16, ceil(a * PI / br) + 8);   // кол-во пузырей с перекрытием

    // внутреннее тело
    scale([a/b, 1, 1]) cylinder(r = b, h = T);

    // «облачные» выпуклости по периметру
    for (i = [0:n-1]) {
        ang = i * 360 / n;
        rr  = br * (1 + 0.12 * sin(i * 360 / n * 3));
        translate([a*cos(ang), b*sin(ang), 0])
            cylinder(r = rr, h = T);
    }
}

module base() {
    if (shape == "oval") oval_shape();
    else                 cloud_shape();
}

// ---------- ВЫРЕЗЫ ----------
module cutout(w, h, r) {
    translate([0, 0, -1]) {
        if (r > 0) {
            hull()
                for (sx = [-1, 1], sy = [-1, 1])
                    translate([sx*(w/2 - r), sy*(h/2 - r), 0])
                        cylinder(r = r, h = T + 2);
        } else {
            translate([-w/2, -h/2, 0]) cube([w, h, T + 2]);
        }
    }
}

module cutouts() {
    if (n_cuts == 1) {
        cutout(cut_L, cut_W, cut_r);
    } else {
        d = gap/2 + cut_L/2;
        for (sx = [-1, 1])
            translate([sx*d, 0, 0]) cutout(cut_L, cut_W, cut_r);
    }
}

// ---------- ИТОГ ----------
difference() {
    base();
    cutouts();
}
