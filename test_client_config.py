from client_config import *

print('=== Config Import Test ===')
print(f'CLIENTS keys: {list(CLIENTS.keys())}')
print(f'CANDIDATE_ROLES keys: {list(CANDIDATE_ROLES.keys())}')
print(f'JD_KEYWORDS: {len(JD_KEYWORDS)} (>=60: {len(JD_KEYWORDS) >= 60})')
print(f'NON_USA_INDICATORS: {len(NON_USA_INDICATORS)}')
print(f'BENCH_PHRASES: {len(BENCH_PHRASES)}')
print(f'DOMAIN_MISMATCH_INDICATORS keys: {list(DOMAIN_MISMATCH_INDICATORS.keys())}')

# Test helper functions
print()
print('=== Helper Functions ===')
print(f'Primary role for safi: {get_primary_role("safi")}')
print(f'Search roles for safi: {get_search_roles("safi")}')
print(f'Exclusion keywords for safi: {get_exclusion_keywords("safi")[:5]}...')

# Test is_usa_job
print()
print('=== is_usa_job tests ===')
test_cases = [
    ('Java Developer in Dallas, TX', True),
    ('Java Developer in Pune, India', False),
    ('Remote - US, Java Developer', True),
    ('Remote - Canada, Java Developer', False),
    ('Java Developer in Bengaluru', False),
    ('Java Developer in Dallas, TX - C2C', True),
]
for text, expected in test_cases:
    result = is_usa_job(text)
    status = 'OK' if result == expected else 'FAIL'
    print(f'  {status}: "{text[:50]}..." -> {result} (expected {expected})')

# Test matches_strict_filter
print()
print('=== matches_strict_filter tests ===')
filter_cases = [
    ('Java Full Stack Developer C2C in Dallas, TX', 'safi', True),
    ('QA Engineer in Dallas, TX', 'safi', False),  # domain mismatch
    ('Java Developer W2 only in Dallas, TX', 'safi', False),  # W2 only
    ('Java Developer on my bench in Dallas, TX', 'safi', False),  # bench phrase
    ('Java Developer in Pune, India', 'safi', False),  # non-US
]
for text, cid, expected in filter_cases:
    result, reason = matches_strict_filter(text, cid)
    status = 'OK' if result == expected else 'FAIL'
    print(f'  {status}: {result} ({reason}) (expected {expected})')

print()
print('All config tests completed.')