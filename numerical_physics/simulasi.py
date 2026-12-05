import numpy as np

# Parameter fisis (satuan ternormalisasi)
m = 1.0  # massa
k = 1.0  # konstanta pegas
dt = 0.05  # langkah waktu (time-step)
steps = 10000  # jumlah iterasi (total waktu = 500 detik)


def hitung_energi(x, v):
    return 0.5 * k * x**2 + 0.5 * m * v**2


# Kondisi awal: simpangan x = 1.0, kecepatan v = 0.0
E0 = hitung_energi(1.0, 0.0)

# 1. Simulasi dengan Metode Euler
x_eu, v_eu = 1.0, 0.0
for _ in range(steps):
    a = -(k / m) * x_eu
    x_eu_baru = x_eu + v_eu * dt
    v_eu_baru = v_eu + a * dt
    x_eu, v_eu = x_eu_baru, v_eu_baru

E_akhir_euler = hitung_energi(x_eu, v_eu)

# 2. Simulasi dengan Velocity-Verlet
x_vv, v_vv = 1.0, 0.0
a_vv = -(k / m) * x_vv
for _ in range(steps):
    x_vv_baru = x_vv + v_vv * dt + 0.5 * a_vv * (dt**2)
    a_vv_baru = -(k / m) * x_vv_baru
    v_vv_baru = v_vv + 0.5 * (a_vv + a_vv_baru) * dt
    x_vv, v_vv, a_vv = x_vv_baru, v_vv_baru, a_vv_baru

E_akhir_verlet = hitung_energi(x_vv, v_vv)

print(f"Energi Awal (Analitik) : {E0:.6f}")
print(
    f"Energi Akhir Euler     : {E_akhir_euler:.6f} (Error:"
    f" {abs(E_akhir_euler - E0)/E0 * 100:.2f}%)"
)
print(
    f"Energi Akhir Verlet    : {E_akhir_verlet:.6f} (Error:"
    f" {abs(E_akhir_verlet - E0)/E0 * 100:.6f}%)"
)
