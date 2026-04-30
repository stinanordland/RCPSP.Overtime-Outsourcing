import pandas as pd
import gurobipy as gp
from gurobipy import GRB
from pathlib import Path
from datetime import datetime

# =========================
# 1. READ DATA
# =========================

# Folder path
BASE = r"C:\Users\stina\OneDrive\Documents\Master Science of Logistics\SPRING 2026\Data"

# =========================
# LOG FILE FOR THIS RUN
# =========================

log_dir = Path(BASE) / "logs"
log_dir.mkdir(parents=True, exist_ok=True)

timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
log_file = log_dir / f"run_log_{timestamp}.txt"
solver_log_file = log_dir / f"Model_A__{timestamp}.log"

def log(*args, **kwargs):
    message = " ".join(str(arg) for arg in args)

    # append same message to this run's log file only (no console output)
    with open(log_file, "a", encoding="utf-8") as f:
        print(message, file=f)

# Load Excel files
operations_df = pd.read_excel(f"{BASE}\\Operations.xlsx", sheet_name="Operations")
precedence_df = pd.read_excel(f"{BASE}\\PrecedenceOverview.xlsx", sheet_name="Job with process no ID")
capacity_df = pd.read_excel(f"{BASE}\\BiweeklyResourceData.xlsx", sheet_name="Original numbers")

# Remove rows with missing critical values
operations_df = operations_df.dropna(subset=["OP_NUM", "PROCESS_ID", "TOTAL_PROCESS_TIME"]).copy()
precedence_df = precedence_df.dropna(subset=["SEQ_NUM", "PRED_SEQ"]).copy()

# Convert only numeric columns
operations_df[["ITEM_NUMBER", "OP_NUM"]] = operations_df[
    ["ITEM_NUMBER", "OP_NUM"]
].apply(pd.to_numeric, errors="coerce").astype(int)

# Keep PROCESS_ID as string
operations_df["PROCESS_ID"] = operations_df["PROCESS_ID"].astype(str).str.strip()

# Convert processing time to numeric values
operations_df["TOTAL_PROCESS_TIME"] = pd.to_numeric(
    operations_df["TOTAL_PROCESS_TIME"], errors="coerce"
)

# Convert precedence columns to integer values
precedence_df[["SEQ_NUM", "PRED_SEQ"]] = precedence_df[
    ["SEQ_NUM", "PRED_SEQ"]
].apply(pd.to_numeric, errors="coerce").astype(int)

# Convert Period to numeric first
capacity_df["Period"] = capacity_df["Period"].astype(str).str.strip()

# Remove rows where Period is missing or blank
capacity_df = capacity_df[
    capacity_df["Period"].notna() & (capacity_df["Period"] != "")
].copy()

# =========================
# 2. SETS
# =========================

# Number of time buckets available (T)
H = 50

# Set of time buckets  (T)
T = range(1, H + 1)

# Set of projects (I)
I = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22]

# Number of jobs (J)
J_common = sorted(operations_df["OP_NUM"].unique())

# Set of jobs (J)
J = {i: J_common for i in I}

# Set of resources (k)
K = sorted(operations_df["PROCESS_ID"].unique())

# Set of predecessors for job j (P_j)
P = precedence_df.groupby("SEQ_NUM")["PRED_SEQ"].apply(
    lambda s: sorted(set(int(v) for v in s if pd.notna(v)))
).to_dict()
P = {j: [m for m in P.get(j, []) if m != j] for j in J_common}

# =========================
# 3. PARAMETERS
# =========================

# Due dates for projects (D_i)
D = {
    1: 11, 2: 11, 3: 11, 4: 11, 5: 11, 6: 11,
    7: 18, 8: 18, 9: 18, 10: 18, 11: 18, 12: 18, 13: 18, 14: 18,
    15: 24, 16: 24, 17: 24, 18: 24, 19: 24,
    20: 36, 21: 36, 22: 36
}

# Release time for each project (r_i)
r = {i: 1 for i in I}

# Processing time for each job (d_ij) (Found in Excel-file)
d = operations_df.groupby("OP_NUM")["TOTAL_PROCESS_TIME"].sum().astype(float).to_dict()

# Resource consumption of resource k to perform job j (c^k_j)
c = operations_df.groupby(["OP_NUM", "PROCESS_ID"])["TOTAL_PROCESS_TIME"].sum().astype(float).to_dict()

# Capacity data by period
capacity_lookup = capacity_df.set_index("Period")

# Resource availability of k in time bucket T (a_kt)
a = {
    (k, t): float(capacity_lookup.at[k, str(t)])
    if k in capacity_lookup.index and str(t) in capacity_lookup.columns
    else 0.0
    for k in K for t in T
}

# =========================
# 3B. OUTSOURCING
# =========================

# Jobs that may be outsourced
O = {
    2011, 2013, 7003, 2004, 2001, 2005, 2002, 2008, 4020, 7015, 2016
}

missing_outsource_jobs = O - set(J_common)
if missing_outsource_jobs:
    raise ValueError(
        f"These outsourceable jobs are not present in J_common: {sorted(missing_outsource_jobs)}"
    )

# Outsourceable and non-outsourcable jobs by project
J_bar = {i: [j for j in J[i] if j in O] for i in I}
J_not_bar = {i: [j for j in J[i] if j not in O] for i in I}

# Outsourcing capacity by bucket
o = {t: 5 for t in T}

# =========================
# 3C. OVERTIME
# =========================

# Overtime option
USE_OVERTIME = True

# Maximum overtime allowed per resource per bucket
OVERTIME_PER_BUCKET = {
    "A": 68.0,
    "B": 13.6,
    "C": 54.4,
    "D": 13.6,
    "E": 13.6,
    "F": 13.6,
    "G": 27.2,
    "H": 13.6,
    "I": 13.6,
    "J": 13.6,
    "K": 190.4,
    "L": 47.6,
    "M": 13.6,
    "N": 13.6,
    "O": 40.8,
    "P": 13.6,
    "R": 17.0,
    "S": 6.8,
    "T": 13.6,
    "U": 27.2,
}

# Maximum overtime allowed over the full planning horizon
OVERTIME_TOTAL_LIMIT = {
    "A": 2000.0,
    "B": 400.0,
    "C": 1600.0,
    "D": 400.0,
    "E": 400.0,
    "F": 800.0,
    "G": 800.0,
    "H": 800.0,
    "I": 800.0,
    "J": 800.0,
    "K": 5600.0,
    "L": 1400.0,
    "M": 400.0,
    "N": 400.0,
    "O": 1200.0,
    "P": 400.0,
    "R": 0.0,
    "S": 2000.0,
    "T": 400.0,
    "U": 800.0,
}

OVERTIME_RESOURCES = set(OVERTIME_PER_BUCKET)

NO_OVERTIME_PERIODS = {12, 13, 38, 39}

# =========================
# 4. PREPROCESSING BLOCK
# =========================

# Jobs consuming each resource
jobs_by_resource = {
    k: [(j, cons) for (j, kk), cons in c.items() if kk == k and cons > 0]
    for k in K
}

# Earliest possible bucket from precedence constraints
ES = {j: 1 for j in J_common}
changed = True
while changed:
    changed = False
    for j in J_common:
        if P[j]:
            es_new = max(ES[m] for m in P[j])
            if es_new > ES[j]:
                ES[j] = es_new
                changed = True

log(f"Max ES: {max(ES.values())}")

# Feasible start buckets for each project-job pairing
feasible_t = {
    (i, j): list(range(max(r[i], ES[j]), H + 1))
    for i in I for j in J[i]
}

# =========================
# 5. MODEL
# =========================

# Creating the optimization model
env = gp.Env(empty=True)
env.setParam("LogToConsole", 0)
env.setParam("LogFile", str(solver_log_file))
env.start()
model = gp.Model("Multi_Project_Bucket_Scheduling", env=env)

# Index sets for binary decision variable (x^t_ij)
x_index = [(i, j, t) for i in I for j in J[i] for t in feasible_t[(i, j)]]

# Binary start-time variable (x^t_ij)
x = {}
for i, j, t in x_index:
    x[(i, j, t)] = model.addVar(lb=0, ub=1, vtype=GRB.INTEGER, name=f"x_{i}_{j}_{t}")

# Index sets for outsourcing decision variable (y^t_ij)
y_index = [(i, j, t) for i in I for j in J_bar[i] for t in feasible_t[(i, j)]]

# Binary outsourcing decision variable (y^t_ij)
y = {}
for i, j, t in y_index:
    y[(i, j, t)] = model.addVar(lb=0, ub=1, vtype=GRB.BINARY, name=f"y_{i}_{j}_{t}")

# Binary outsourcing decision: 1 if job j in project i is outsourced
z = {}
for i in I:
    for j in J_bar[i]:
        z[(i, j)] = model.addVar(vtype=GRB.BINARY, name=f"z_{i}_{j}")

# Project completion time of project i
F = {}
for i in I:
    F[i] = model.addVar(lb=0, ub=H, vtype=GRB.INTEGER, name=f"F_{i}")

# Tardiness time of project i
L = {}
for i in I:
    L[i] = model.addVar(lb=0, ub=H, vtype=GRB.INTEGER, name=f"L_{i}")

# Overtime capacity variable for selected resources
OT = {}

if USE_OVERTIME:
    for k in K:
        if k in OVERTIME_RESOURCES:
            for t in T:
                OT[(k, t)] = model.addVar(
                    lb=0,
                    ub=OVERTIME_PER_BUCKET[k],
                    vtype=GRB.CONTINUOUS,
                    name=f"OT_{k}_{t}"
                )

# No overtime allowed in selected periods
if USE_OVERTIME:
    for k, t in OT:
        if t in NO_OVERTIME_PERIODS:
            model.addConstr(
                OT[(k, t)] == 0,
                name=f"NoOvertime_{k}_{t}"
            )

# =========================
# 6. CONSTRAINTS
# =========================

# Each non-outsourceable job must start exactly once in-house
for i in I:
    for j in J_not_bar[i]:
        model.addConstr(
            gp.quicksum(x[(i, j, t)] for t in feasible_t[(i, j)]) == 1,
            name=f"AssignInhouse_{i}_{j}"
        )

# Each outsourceable job must start exactly once
for i in I:
    for j in J_bar[i]:
        model.addConstr(
            gp.quicksum(x[(i, j, t)] for t in feasible_t[(i, j)]) +
            gp.quicksum(y[(i, j, t)] for t in feasible_t[(i, j)])
            == 1,
            name=f"AssignEither_{i}_{j}"
        )

# Link outsourcing decision z to time-indexed outsourcing variable y
for i in I:
    for j in J_bar[i]:
        model.addConstr(
            gp.quicksum(y[(i, j, t)] for t in feasible_t[(i, j)]) == z[(i, j)],
            name=f"LinkOutsource_{i}_{j}"
        )

# Precedence constraints.
for i in I:
    for j in J[i]:
        start_j = gp.quicksum(t * x[(i, j, t)] for t in feasible_t[(i, j)])
        if j in J_bar[i]:
            start_j += gp.quicksum(t * y[(i, j, t)] for t in feasible_t[(i, j)])

        for m in P[j]:
            start_m = gp.quicksum(t * x[(i, m, t)] for t in feasible_t[(i, m)])
            if m in J_bar[i]:
                start_m += gp.quicksum(t * y[(i, m, t)] for t in feasible_t[(i, m)])

            # Same structure as A.2: if predecessor m is outsourced, it creates a one-bucket lag.
            if m in J_bar[i]:
                model.addConstr(start_m + z[(i, m)] <= start_j, name=f"Prec_{i}_{m}_{j}")
            else:
                model.addConstr(start_m <= start_j, name=f"Prec_{i}_{m}_{j}")

# Resource consumption cannot exceed resource availability plus optional overtime.
for k in K:
    for t in T:

        overtime_capacity = OT[(k, t)] if USE_OVERTIME and (k, t) in OT else 0

        model.addConstr(
            gp.quicksum(
                cons * x[(i, j, t)]
                for i in I
                for j, cons in jobs_by_resource[k]
                if t in feasible_t[(i, j)]
            ) <= a[(k, t)] + overtime_capacity,
            name=f"Capacity_{k}_{t}"
        )

# Total overtime per resource cannot exceed yearly/whole-period limit
if USE_OVERTIME:
    for k in OVERTIME_RESOURCES:
        if k in K:
            model.addConstr(
                gp.quicksum(OT[(k, t)] for t in T) <= OVERTIME_TOTAL_LIMIT[k],
                name=f"TotalOvertimeLimit_{k}"
            )

# Outsourcing capacity cannot be exceeded
for t in T:
    model.addConstr(
        gp.quicksum(
            y[(i, j, t)]
            for i in I
            for j in J_bar[i]
            if (i, j, t) in y
        ) <= o[t],
        name=f"OutsourceCapacity_{t}"
    )

# Project completion time must be greater than or equal to assigned time of every job
for i in I:
    for j in J[i]:
        expr = gp.quicksum(t * x[(i, j, t)] for t in feasible_t[(i, j)])
        if j in J_bar[i]:
            expr += gp.quicksum(t * y[(i, j, t)] for t in feasible_t[(i, j)])
        model.addConstr(F[i] >= expr, name=f"Completion_{i}_{j}")

# Tardiness shall only capture late completion
for i in I:
    model.addConstr(L[i] >= F[i] - D[i])

# Symmetry breaking
for i1, i2 in zip(list(I)[:-1], list(I)[1:]):
    if D[i1] == D[i2]:
        model.addConstr(F[i1] <= F[i2])

# Fallback symmetry break for projects without same-due-date pairs
for i in range(1, len(I)):
    model.addConstr(F[i] <= F[i+1])

# =========================
# 7. OBJECTIVE
# =========================

total_tardiness = gp.quicksum(L[i] for i in I)

if USE_OVERTIME:
    total_overtime = gp.quicksum(OT[k, t] for k, t in OT)
else:
    total_overtime = 0

total_outsourced = gp.quicksum(z[i, j] for i, j in z)

# Bounds used only to create safe priority weights
MAX_OUTSOURCED = len(z)

MAX_OVERTIME = sum(
    min(
        OVERTIME_PER_BUCKET[k] * len([t for t in T if t not in NO_OVERTIME_PERIODS]),
        OVERTIME_TOTAL_LIMIT[k]
    )
    for k in OVERTIME_RESOURCES
    if k in K
)

W_OUTSOURCE = 1
W_OVERTIME = MAX_OUTSOURCED + 1
W_TARDINESS = MAX_OVERTIME * W_OVERTIME + MAX_OUTSOURCED + 1

model.setObjective(
    W_TARDINESS * total_tardiness
    + W_OVERTIME * total_overtime
    + W_OUTSOURCE * total_outsourced,
    GRB.MINIMIZE
)

# =========================
# 8. SOLVER
# =========================

# Update the model before solving
model.update()

# Set Gurobi parameters
model.Params.TimeLimit = 3600
model.Params.MIPGap = 0.0
model.Params.OutputFlag = 1
model.Params.LogToConsole = 0

# Optimize the model
model.optimize()

# Convert status code to text and read objective value
status_code = model.status
if status_code == GRB.OPTIMAL:
    status_text = "Optimal"
elif status_code == GRB.SUBOPTIMAL:
    status_text = "Feasible"
else:
    status_text = "Infeasible/Unbounded"

objective_value = model.ObjVal if model.status in [GRB.OPTIMAL, GRB.SUBOPTIMAL] else None
total_tardiness = sum(L[i].X for i in I) if model.status in [GRB.OPTIMAL, GRB.SUBOPTIMAL] else None
total_overtime = sum(OT[k, t].X for k, t in OT) if USE_OVERTIME and model.status in [GRB.OPTIMAL, GRB.SUBOPTIMAL] else 0
total_outsourced = sum(z[i, j].X for i, j in z) if model.status in [GRB.OPTIMAL, GRB.SUBOPTIMAL] else 0

# Print summary results
log("Status:", status_text)
if objective_value is None:
    log("Total tardiness = No solution found")

log("Total tardiness =", total_tardiness)
log("Total overtime =", total_overtime)
log("Total outsourced jobs =", total_outsourced)
log("Objective value =", objective_value)

# =========================
# 9. OUTPUT
# =========================

output_file = f"{BASE}\\Model_A.4_Outsourcing_Overtime_{timestamp}.txt"

with open(output_file, "w", encoding="utf-8") as f:

    def out(*args, **kwargs):
        print(*args, file=f, **kwargs)

    def both(*args, **kwargs):
        out(*args, **kwargs)

    def clean_zero(value, tol=1e-6):
        return 0.0 if abs(value) < tol else value

    both("============================================================")
    both("SOLUTION STATUS")
    both("============================================================")
    both(status_text)

    if status_text in ["Optimal", "Feasible"]:

        both("\n============================================================")
        both("OBJECTIVE VALUE")
        both("============================================================")
        both(f"Total tardiness = {total_tardiness:.2f}")
        both(f"Total overtime = {total_overtime:.2f}")
        both(f"Total outsourced jobs = {total_outsourced:.2f}")
        both(f"Objective value = {objective_value:.4f}")

        both("\n============================================================")
        both("PROJECT RESULTS")
        both("============================================================")
        for i in I:
            both(
                f"Project {i:>2}: completion bucket = {clean_zero(F[i].X):.2f}, "
                f"tardiness = {clean_zero(L[i].X):.2f}, due bucket = {D[i]}"
            )

        both("\n============================================================")
        both("JOB ASSIGNMENTS BY PROJECT")
        both("============================================================")

        assigned = {}

        for i in I:
            assigned[i] = {}

            for j in J[i]:
                best_bucket = None
                best_mode = "Unassigned"
                best_val = -1.0

                for t in feasible_t[(i, j)]:
                    if (i, j, t) in x:
                        val_x = x[(i, j, t)].X or 0.0
                        if val_x > best_val:
                            best_bucket = t
                            best_mode = "In-house"
                            best_val = val_x

                    if j in J_bar[i] and (i, j, t) in y:
                        val_y = y[(i, j, t)].X or 0.0
                        if val_y > best_val:
                            best_bucket = t
                            best_mode = "Outsourced"
                            best_val = val_y

                assigned[i][j] = {
                    "bucket": best_bucket,
                    "mode": best_mode,
                    "value": best_val
                }

                if best_val < 0.5:
                    both(
                        f"Warning: Project {i}, Job {j} has no near-binary assignment "
                        f"(max value = {best_val:.4f}). Using bucket {best_bucket}, mode {best_mode}."
                    )

        for i in I:
            both(f"\nProject {i}")

            sorted_jobs = sorted(
                assigned[i].items(),
                key=lambda item: (
                    item[1]["bucket"] if item[1]["bucket"] is not None else 10**9,
                    item[0]
                )
            )

            for j, info in sorted_jobs:
                t = info["bucket"]
                mode = info["mode"]

                if mode == "Outsourced":
                    both(f"  Bucket {t:>2} <- Job {j:>4} [{mode}]")
                elif mode == "In-house":
                    both(f"  Bucket {t:>2} <- Job {j:>4} [{mode}] (proc_time = {d[j]:.2f})")
                else:
                    both(f"  Job {j:>4} -> UNASSIGNED")

        both("\n============================================================")
        both("RESOURCE USAGE BY BUCKET")
        both("============================================================")

        for k in K:
            printed_any = False

            for t in T:
                used = sum(
                    cons * x[(i, j, t)].X
                    for i in I
                    for j, cons in jobs_by_resource[k]
                    if (i, j, t) in x and x[(i, j, t)].X is not None
                )

                overtime_used = (
                    clean_zero(OT[(k, t)].X)
                    if USE_OVERTIME and (k, t) in OT
                    else 0.0
                )

                if used > 1e-6:
                    both(
                        f"Resource {k:>4}, bucket {t:>2}: "
                        f"used {used:>8.2f}, "
                        f"regular available {a[(k, t)]:>8.2f}, "
                        f"overtime used {overtime_used:>8.2f}"
                    )
                    printed_any = True

            if printed_any:
                both()

        if USE_OVERTIME:
            both("\n============================================================")
            both("OVERTIME USAGE BY BUCKET")
            both("============================================================")

            printed_any_ot = False

            for k in sorted(OVERTIME_RESOURCES):
                for t in T:
                    if (k, t) in OT:
                        ot_used = clean_zero(OT[(k, t)].X)

                        if ot_used > 1e-6:
                            both(
                                f"Resource {k:>4}, bucket {t:>2}: "
                                f"overtime used {ot_used:>8.2f} / "
                                f"{OVERTIME_PER_BUCKET[k]:.2f}"
                            )
                            printed_any_ot = True

            if not printed_any_ot:
                both("No overtime was used.")

            both("\n============================================================")
            both("JOBS USING OVERTIME CAPACITY")
            both("============================================================")

            printed_any_job_ot = False

            for k in sorted(K):
                for t in T:

                    if (k, t) not in OT:
                        continue

                    ot_used = clean_zero(OT[(k, t)].X)

                    if ot_used <= 1e-6:
                        continue

                    regular_capacity = a[(k, t)]
                    overtime_capacity = OVERTIME_PER_BUCKET[k]
                    total_used = sum(
                        cons * x[(i, j, t)].X
                        for i in I
                        for j, cons in jobs_by_resource[k]
                        if (i, j, t) in x and x[(i, j, t)].X is not None
                    )

                    jobs_in_bucket = []

                    for i in I:
                        for j, cons in jobs_by_resource[k]:
                            if (i, j, t) in x and x[(i, j, t)].X is not None:
                                if x[(i, j, t)].X > 0.5:
                                    jobs_in_bucket.append((i, j, cons))

                    if jobs_in_bucket:
                        both(
                            f"\nResource {k}, bucket {t}: "
                            f"used {total_used:.2f}, "
                            f"regular capacity {regular_capacity:.2f}, "
                            f"overtime used {ot_used:.2f} / {overtime_capacity:.2f}"
                        )

                        both("  In-house jobs scheduled in this overtime bucket:")

                        for i, j, cons in sorted(jobs_in_bucket):
                            both(
                                f"    Project {i:>2}, Job {j:>4}: "
                                f"resource consumption = {cons:.2f}"
                            )

                        printed_any_job_ot = True

            if not printed_any_job_ot:
                both("No in-house jobs used overtime capacity.")

        both("\n============================================================")
        both("JOB START SUMMARY TABLE")
        both("============================================================")
        both("Project   Job    StartBucket   Mode         ProcTime   FinishMeasure")
        both("-------   ----   -----------   ----------   --------   -------------")

        for i in I:
            sorted_jobs = sorted(
                assigned[i].items(),
                key=lambda item: (
                    item[1]["bucket"] if item[1]["bucket"] is not None else 10**9,
                    item[0]
                )
            )

            for j, info in sorted_jobs:
                t = info["bucket"]
                mode = info["mode"]

                if mode == "Outsourced":
                    both(
                        f"{i:>7}   {j:>4}   {t:>11}   "
                        f"{mode:>10}   {'-':>8}   {t:>13.2f}"
                    )
                elif mode == "In-house":
                    both(
                        f"{i:>7}   {j:>4}   {t:>11}   "
                        f"{mode:>10}   {d[j]:>8.2f}   {t + d[j]:>13.2f}"
                    )
                else:
                    both(
                        f"{i:>7}   {j:>4}   {'-':>11}   "
                        f"{mode:>10}   {'-':>8}   {'-':>13}"
                    )

    else:
        both("\nNo integer-feasible solution was found.")
        both("Therefore there are no valid job-bucket assignments to print.")
        both("Any objective value shown is only the LP relaxation value.")

log(f"\nResults written to: {output_file}")
log(f"Run log written to: {log_file}")
log(f"Gurobi solver log written to: {solver_log_file}")