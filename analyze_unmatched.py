import pandas as pd

# Load the output file
df = pd.read_excel('final_output_corrected.xlsx')

# Find unmatched cases
unmatched = df[df['Final Answer'] == '❌ No matching rule']

print(f"Total unmatched cases: {len(unmatched)}")
print("\nSample unmatched status combinations:")

# Analyze the unmatched cases
status_combinations = {}
for idx, row in unmatched.iterrows():
    status_tuple = tuple(row['Request Status'])
    if status_tuple not in status_combinations:
        status_combinations[status_tuple] = []
    status_combinations[status_tuple].append(row['Assigned Request Ids'])

print(f"\nUnique unmatched status combinations: {len(status_combinations)}")

# Show the most common unmatched combinations
sorted_combinations = sorted(status_combinations.items(), key=lambda x: len(x[1]), reverse=True)

print("\nTop 20 unmatched status combinations:")
for i, (status_tuple, request_ids) in enumerate(sorted_combinations[:20]):
    print(f"{i+1}. {status_tuple} (count: {len(request_ids)})")
    if len(request_ids) <= 5:
        print(f"   Request IDs: {request_ids}")
    else:
        print(f"   Sample Request IDs: {request_ids[:5]}...")

# Check for specific issues
print("\n" + "="*50)
print("ANALYSIS OF ISSUES:")
print("="*50)

# Check for case sensitivity issues
all_statuses_in_data = set()
for status_tuple in status_combinations.keys():
    for status in status_tuple:
        all_statuses_in_data.add(status)

print(f"\nUnique statuses found in unmatched data:")
for status in sorted(all_statuses_in_data):
    print(f"  '{status}'")

# Check against expected statuses from logic
expected_statuses = {
    'action pending / in process', 'on hold', 'out of stock', 'request raised',
    'delivered', 'return', 'dispatched & in transit', 'lost', 'dispatch  pending'
}

print(f"\nExpected statuses from logic:")
for status in sorted(expected_statuses):
    print(f"  '{status}'")

print(f"\nStatuses in data but not in logic:")
missing_in_logic = all_statuses_in_data - expected_statuses
for status in sorted(missing_in_logic):
    print(f"  '{status}'")

print(f"\nStatuses in logic but not in data:")
missing_in_data = expected_statuses - all_statuses_in_data
for status in sorted(missing_in_data):
    print(f"  '{status}'")

