# Thematic Analysis — Reusable Keyword Patterns

Use these keyword lists as a starting point for classifying open-text responses.
Always extend/refine them to match the specific domain before running.

---

## General CSAT / Product Experience Themes

```python
EXPERIENCE_THEMES = {
    'Positive Experience': [
        'great', 'brilliant', 'fantastic', 'amazing', 'excellent', 'love', 'nice',
        'super', 'smooth', 'seamless', 'impressed', 'satisfied', 'happy', 'well',
        'good', 'awesome', 'perfect', 'wonderful', 'enjoy', 'helpful',
    ],
    'Reliability & Bugs': [
        'fail', 'failing', 'failed', 'broken', 'bug', 'bugs', 'breaking', 'crash',
        'error', 'inconsistent', 'unreliable', 'doesn\'t work', 'not working',
        'keeps failing', 'stop working', 'lose the plot', 'issues',
    ],
    'Ease of Use / Learning Curve': [
        'confusing', 'not easy', 'difficult', 'hard', 'tedious', 'not simple',
        'complex', 'figure out', 'struggle', 'obscure', 'vague', 'unclear',
        'not intuitive', 'learning curve', 'steep', 'took me a while',
    ],
    'Feature Requests': [
        'wish', 'would like', 'need', 'want', 'should', 'could', 'add', 'missing',
        'feature', 'request', 'improve', 'better', 'more', 'allow', 'support',
        'enable', 'provide', 'option', 'configurab', 'flexib',
    ],
    'Permissions & Access': [
        'permission', 'access', 'admin', 'restrict', 'can\'t view', 'can\'t create',
        'no access', 'blocked', 'not allowed', 'sharing', 'authorize',
    ],
    'Performance at Scale': [
        'scale', 'volume', 'large', 'mass', 'bulk', 'slow', 'timeout', 'limit',
        'throttle', 'process at scale', 'hundreds', 'thousands',
    ],
    'Cost / Pricing Concerns': [
        'expensive', 'credit', 'cost', 'afford', 'price', 'pay', 'subscription',
        'billing', 'cheap', 'free', 'worth', 'value for money',
    ],
    'Integration Issues': [
        'integrat', 'connect', 'sync', 'api', 'slack', 'github', 'jira', 'gmail',
        'calendar', 'third party', 'external', 'link', 'import', 'export',
    ],
}
```

---

## Agent Type Classification (for "Other" free-text in agent type questions)

```python
AGENT_TYPE_THEMES = {
    'Writing & Content Creation': [
        'copywriter', 'novel', 'story', 'content', 'email', 'writing', 'writer',
        'document', 'draft', 'edit', 'proofread', 'description', 'copy',
    ],
    'Personal Productivity & Planning': [
        'schedule', 'planner', 'health', 'birthday', 'study', 'second brain',
        'organiz', 'habit', 'goal', 'tracker', 'reminder', 'routine', 'journal',
    ],
    'Automation & Workflow': [
        'automation', 'automat', 'workflow', 'change log', 'governance', 'trigger',
        'update', 'sync', 'recurring', 'pipeline', 'process', 'batch',
    ],
    'Data & Database Management': [
        'database', 'data', 'dedup', 'seeding', 'transform', 'clean', 'merge',
        'import', 'extract', 'query', 'structured', 'unstructured', 'record',
    ],
    'Research & Knowledge': [
        'research', 'knowledge', 'search', 'find', 'summariz', 'literature',
        'study', 'question', 'answer', 'qa', 'faq', 'digest', 'report',
    ],
    'Project & Task Management': [
        'project', 'task', 'triage', 'bug', 'ticket', 'issue', 'sprint', 'standup',
        'status', 'priority', 'assign', 'track', 'milestone', 'deadline',
    ],
}
```

---

## Time Savings Qualitative Themes (for non-numeric Q3 responses)

```python
TIME_QUAL_THEMES = {
    'No savings yet / struggling': [
        'none', '0 so far', 'wasting', 'more time', 'cant get', 'not saving',
        'doesnt save', 'struggle', 'hard to use', 'never works', 'waste time',
    ],
    'Uncertain / early stage': [
        'don\'t know', 'no clue', 'not sure', 'still learning', 'first week',
        'brand new', 'just started', 'early', 'new to', 'exploring',
    ],
    'Positive qualitative savings': [
        'hundreds', 'a lot', 'much more', 'ton of time', 'saves me',
        'saved me', 'significant', 'huge', 'massive', 'enormous', 'plenty',
    ],
}
```

---

## Numeric Time Parsing

```python
import re

def parse_minutes(val):
    """Parse varied time formats into minutes. Returns None if unparseable."""
    if not isinstance(val, str):
        try: return float(val)
        except: return None
    val = val.strip()
    skip_values = {'[skipped by user]', '', 'good', 'sounds good', 'n/a', 'na'}
    if val.lower() in skip_values:
        return None
    # Edge cases
    if 'hundred' in val.lower(): return 300
    # Hours: "2h", "2 hours", "2-3 hours", "40hour"
    hours_match = re.search(r'(\d+\.?\d*)\s*h(?:our)?', val.lower())
    range_h = re.search(r'(\d+)[^\d]+(\d+)\s*h', val.lower())
    if range_h:
        return (float(range_h.group(1)) + float(range_h.group(2))) / 2 * 60
    if hours_match:
        return float(hours_match.group(1)) * 60
    # Minutes: "30", "30 min", "30-60 min"
    range_m = re.search(r'(\d+)[^\d]+(\d+)', val)
    if range_m:
        return (float(range_m.group(1)) + float(range_m.group(2))) / 2
    num = re.search(r'(\d+\.?\d*)', val)
    if num:
        return float(num.group(1))
    return None
```

---

## Tips for Building Domain-Specific Keyword Maps

1. **Sample first** — read 20–30 responses before writing any keywords. Avoid making keywords up.
2. **Allow multi-theme** — one response can match multiple themes; that's fine and more accurate.
3. **Use lowercase `.lower()` matching** — prevents case sensitivity misses.
4. **Keep an "Other / Uncategorized" bucket** — responses that match nothing still need a home.
5. **Prefer stems over exact words** — `'configur'` catches both "configure" and "configurability".
6. **Validate coverage** — after classifying, check what % went into "Other" and refine if >20%.
