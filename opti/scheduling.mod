# MILP Scheduling — Minimización de Makespan (carga en bahías)

set T;                          # Operaciones
set B;                          # Bahías {Regular, Diesel}

param p{t in T} >= 0;           # Duración procesamiento [min]
param bay{t in T} symbolic;     # Bahía requerida
param truck{t in T} symbolic;   # Camión
param prec within {T, T};       # Precedencia intra-camión (t1 antes que t2)

param M := 1000;

var S{t in T} >= 0;             # Inicio
var C{t in T} >= 0;             # Término
var Z makespan >= 0;

var Y{t1 in T, t2 in T: t1 <> t2 and bay[t1]=bay[t2]} binary;

minimize Z_time: Z;

subject to completion{t in T}:
    C[t] = S[t] + p[t];

subject to makespan_def{t in T}:
    Z >= C[t];

# Precedencia dentro del camión
subject to truck_prec{(t1,t2) in prec}:
    S[t2] >= C[t1];

# No solapamiento en misma bahía (Big-M)
subject to no_overlap1{t1 in T, t2 in T: t1 <> t2 and bay[t1]=bay[t2]}:
    S[t2] >= C[t1] - M * (1 - Y[t1,t2]);

subject to no_overlap2{t1 in T, t2 in T: t1 <> t2 and bay[t1]=bay[t2]}:
    S[t1] >= C[t2] - M * Y[t1,t2];

subject to seq_order{t1 in T, t2 in T: t1 <> t2 and bay[t1]=bay[t2]}:
    Y[t1,t2] + Y[t2,t1] = 1;
