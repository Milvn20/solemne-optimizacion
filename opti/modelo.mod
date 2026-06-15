# ============================================================
# MILP Determinista — Reparto Multi-Compartimento (Escenario s=1)
# Curso: Optimización / Investigación de Operaciones
# ============================================================

# -------------------- CONJUNTOS --------------------
set K ordered;                          # Camiones
set C{k in K} ordered;                  # Compartimentos por camión
set P;                                  # Productos {Regular, Diesel}
set J;                                  # Estaciones de servicio
set N := {0} union J;                   # Nodos (0 = depósito)
set A within {i in N, j in N: i <> j};  # Arcos dirigidos

# -------------------- PARÁMETROS --------------------
param Q{k in K, c in C[k]}      >= 0;   # Capacidad [L]
param d{j in J, p in P}         >= 0;   # Demanda escenario s=1 [L]
param f{k in K}                 >= 0;   # Costo fijo activación [$]
param c_dist{(i,j) in A}        >= 0;   # Costo variable [$/km] (= tariff * dist)
param dist{(i,j) in A}          >= 0;   # Distancia [km]
param v                         >= 0;   # Velocidad [km/h]
param s_time                    >= 0;   # Tiempo servicio [min]
param a{j in J}                 >= 0;   # Inicio ventana [min desde 00:00]
param b{j in J}                 >= 0;   # Fin ventana
param pi                        >= 0;   # Penalización shortage [$/L]
param delta                     >= 0;   # Máx. |FR1-FR2|
param M_time                    >= 0;   # Big-M temporal
param M_stab                    >= 0;   # Big-M estabilidad
param compat{p in P, k in K, c in C[k]} binary;  # 1 si p puede ir en (k,c)

# -------------------- VARIABLES --------------------
var use{k in K} binary;                 # 1 si camión k se utiliza
var x{k in K, (i,j) in A} binary;       # 1 si arco (i,j) es usado por k
var y{k in K, j in J, p in P, c in C[k]} >= 0;  # Entrega [L]
var w{k in K, c in C[k], j in N} >= 0;  # Inventario remanente al salir de j [L]
var z{j in J, p in P} >= 0;             # Shortage [L]
var t_arr{k in K, j in J} >= 0;         # Tiempo llegada [min]
var t_dep{k in K, j in J} >= 0;         # Tiempo salida [min]
var t_dep0{k in K} >= 0;                # Hora salida depósito

# -------------------- FUNCIÓN OBJETIVO --------------------
minimize TotalCost:
    sum{k in K} f[k] * use[k]
  + sum{k in K, (i,j) in A} c_dist[i,j] * x[k,i,j]
  + sum{j in J, p in P} pi * z[j,p];

# -------------------- RUTEO --------------------
# Salida desde depósito (a lo más una salida por camión activo)
subject to leave_depot{k in K}:
    sum{j in J: (0,j) in A} x[k,0,j] = use[k];

# Retorno al depósito
subject to return_depot{k in K}:
    sum{i in J: (i,0) in A} x[k,i,0] = use[k];

# Conservación de flujo en estaciones
subject to flow{k in K, j in J}:
    sum{i in N: (i,j) in A} x[k,i,j]
  = sum{h in N: (j,h) in A} x[k,j,h];

# Cada estación visitada a lo más una vez por camión
subject to visit_once{k in K, j in J}:
    sum{i in N: (i,j) in A} x[k,i,j] <= 1;

# Cada estación atendida por exactamente un camión (escenario s=1)
subject to single_visit{j in J}:
    sum{k in K, i in N: (i,j) in A} x[k,i,j] = 1;

# -------------------- DEMANDA Y SHORTAGE --------------------
subject to demand{j in J, p in P}:
    sum{k in K, c in C[k]} y[k,j,p,c] + z[j,p] = d[j,p];

# Solo entregar si el camión visita la estación
subject to delivery_activation{k in K, j in J, p in P, c in C[k]}:
    y[k,j,p,c] <= d[j,p] * sum{i in N: (i,j) in A} x[k,i,j];

# Compatibilidad producto-compartimento
subject to compatibility{k in K, j in J, p in P, c in C[k]}:
    y[k,j,p,c] <= d[j,p] * compat[p,k,c];

# -------------------- CAPACIDAD Y CARGA INICIAL --------------------
# Inventario al salir del depósito = carga total por compartimento
subject to load_at_depot{k in K, c in C[k]}:
    w[k,c,0] = sum{j in J, p in P} y[k,j,p,c];

subject to capacity{k in K, c in C[k]}:
    w[k,c,0] <= Q[k,c];

# Inventario al salir de estación j (orden de visita implícito en solución)
subject to inventory_at_node{k in K, c in C[k], j in J}:
    w[k,c,j] = w[k,c,0] - sum{h in J, p in P} y[k,h,p,c]
    + M_stab * (1 - sum{i in N: (i,j) in A} x[k,i,j]);

# No entregar más de lo disponible
subject to avail{k in K, j in J, p in P, c in C[k]}:
    y[k,j,p,c] <= w[k,c,j];

# -------------------- ESTABILIDAD |FR1-FR2| <= delta --------------------
# Linearización: |w[k,c1,j]*Q[k,c2] - w[k,c2,j]*Q[k,c1]| <= delta*Q[k,c1]*Q[k,c2]
subject to stability_pos{k in K, j in N: card(C[k]) = 2}:
    w[k, ord(C[k],1), j] * Q[k, ord(C[k],2)]
  - w[k, ord(C[k],2), j] * Q[k, ord(C[k],1)]
  <= delta * Q[k, ord(C[k],1)] * Q[k, ord(C[k],2)];

subject to stability_neg{k in K, j in N: card(C[k]) = 2}:
    w[k, ord(C[k],2), j] * Q[k, ord(C[k],1)]
  - w[k, ord(C[k],1), j] * Q[k, ord(C[k],2)]
  <= delta * Q[k, ord(C[k],1)] * Q[k, ord(C[k],2)];

# -------------------- VENTANAS DE TIEMPO (Big-M) --------------------
# Tiempo de viaje en minutos: dist / v * 60
subject to time_from_depot{k in K, j in J: (0,j) in A}:
    t_arr[k,j] >= t_dep0[k] + (dist[0,j]/v)*60
                  - M_time * (1 - x[k,0,j]);

subject to time_between{k in K, (i,j) in A: i <> 0 and j <> 0}:
    t_arr[k,j] >= t_dep[k,i] + (dist[i,j]/v)*60
                  - M_time * (1 - x[k,i,j]);

subject to service_time{k in K, j in J}:
    t_dep[k,j] = t_arr[k,j] + s_time;

subject to time_window_early{k in K, j in J}:
    t_arr[k,j] >= a[j] - M_time * (1 - sum{i in N: (i,j) in A} x[k,i,j]);

subject to time_window_late{k in K, j in J}:
    t_arr[k,j] <= b[j] + M_time * (1 - sum{i in N: (i,j) in A} x[k,i,j]);
