"""Emit frozen synthetic paired cases. No execution, provider, or performance claims."""
import json

reads = ["Status of 0017", "Status of 0018", "IDs and statuses in physical order",
         "Order table headers", "Notes A1 as typed value", "Notes B1 as typed value",
         "Notes C1 error", "Notes D1 formula and cache", "Notes E1 formula and cache",
         "Notes F1 as date"]
edits = ["Set 0017 Open to Paid conditionally", "Set 0018 Closed to Archived conditionally",
         "Set 0017 to Open", "Set 0018 to text 0004", "Set 0017 to literal =1+1",
         "Clear Notes A1", "Set Notes B1 true", "Set Notes A1 to 12.5",
         "Set Notes F1 to date 2027-01-03", "Set Notes A2:B3 to [[1,2],[3,4]]"]
appends = [[(str(1000+i*10+j), "Paid" if j%2 else "Pending") for j in range(1+i)]
           for i in range(10)]
cases = []
for action, tasks in [("read_range", reads), ("set_values", edits), ("append_rows", appends)]:
    for number, task in enumerate(tasks):
        for variant in ["original", "reverse", "epoch1904"]:
            cases.append(dict(id=f"{action}-{number}-{variant}", task=task, variant=variant,
                              order=["expert", "routine"][::1 if len(cases)%2 == 0 else -1],
                              destination=None if action=="read_range" else "new.xlsx"))
assert len(cases)==90
if __name__ == "__main__":
    print(json.dumps(cases, indent=2))
