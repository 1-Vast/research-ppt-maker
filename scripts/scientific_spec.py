"""Validate the scientific records in an enriched storyboard or deck specification."""
from decimal import Decimal, InvalidOperation
import json
import sys


def require(condition, message):
    if not condition:
        raise ValueError(message)


def fields(record, keys, where):
    require(isinstance(record, dict), f"{where}: expected an object")
    for key in keys.split():
        value = record.get(key)
        require(isinstance(value, str) and value.strip(), f"{where}: missing {key}")


def optional_fields(record, keys, where):
    """A supplied explanation must not disappear silently as an empty value."""
    fields(record, " ".join(key for key in keys.split() if key in record), where)


def ids(values, available, where, required=True):
    require(isinstance(values, list) and (values or not required), f"{where}: expected IDs")
    for value in values:
        require(isinstance(value, str) and value in available, f"{where}: unknown ID {value!r}")
    require(len(set(values)) == len(values), f"{where}: repeated ID")


def index(records, keys, where, required=False):
    require(isinstance(records, list) and (records or not required), f"{where}: expected records")
    result = {}
    for record in records:
        fields(record, f"id {keys}", where)
        key = record["id"]
        require(key not in result, f"{where}: duplicate ID {key!r}")
        result[key] = record
    return result


def number(value, where):
    try:
        require(not isinstance(value, bool), f"{where}: expected a finite number")
        result = Decimal(str(value))
    except InvalidOperation as exc:
        raise ValueError(f"{where}: expected a finite number, got {value!r}") from exc
    require(result.is_finite(), f"{where}: expected a finite number")
    return result


def result_data(experiment, where):
    """Read raw metric values once and use them for all derived displays."""
    fields(experiment, "", where)
    metric = experiment.get("metric")
    fields(metric, "name direction", where)
    optional_fields(metric, "meaning", where + " metric")
    direction = metric["direction"]
    require(direction in ("minimize", "maximize", "target_match"), f"{where}: invalid metric direction")
    comparisons = index(experiment.get("comparisons"), "label role", where + " comparisons", True)
    require(len({c['label'] for c in comparisons.values()}) == len(comparisons),
            f'{where}: comparison labels must be distinct')
    for comparison in comparisons.values():
        if comparison["role"] != "proposed":
            fields(comparison, "controlled_change", where + " comparison " + comparison["id"])
    rows = index(experiment.get("results"), "", where + " results", True)
    keys = list(comparisons)
    values, targets, weights = [], [], []
    aggregation = experiment.get("aggregation", "equal")
    require(aggregation in ("equal", "weighted"), f"{where}: invalid aggregation")
    for key, row in rows.items():
        raw = row.get("values")
        require(isinstance(raw, dict) and raw.keys() == comparisons.keys(), f"{where}/{key}: expected one value per comparison")
        values.append([number(raw[method], f"{where}/{key}/{method}") for method in keys])
        targets.append(number(row.get("target"), f"{where}/{key} target") if direction == "target_match" else None)
        weights.append(number(row.get("weight"), f"{where}/{key} weight") if aggregation == "weighted" else Decimal(1))
    require(all(weight > 0 for weight in weights), f"{where}: weights must be positive")
    scores = [[abs(v - t) if t is not None else -v if direction == "maximize" else v for v in row]
              for row, t in zip(values, targets)]
    best = [{j for j, value in enumerate(row) if value == min(row)} for row in scores]
    def mean(column):
        return sum(v * w for v, w in zip(column, weights)) / sum(weights)

    means = dict(zip(keys, map(mean, zip(*values))))
    mean_errors = dict(zip(keys, map(mean, zip(*scores)))) if direction == "target_match" else {}
    derived = []
    claims = experiment.get("derived", [])
    require(isinstance(claims, list), f"{where}: derived must be a list")
    for claim in claims:
        fields(claim, "kind method", where + " derived")
        ids([claim["method"]], comparisons, where + " derived method")
        kind, method = claim["kind"], claim["method"]
        if kind == "mean":
            actual = means[method]
        elif kind == "best_rows":
            actual = sum(keys.index(method) in winners for winners in best)
        else:
            baseline = claim.get("baseline")
            ids([baseline], comparisons, where + " derived baseline")
            before, after = means[baseline], means[method]
            if direction == "target_match":
                before, after = mean_errors[baseline], mean_errors[method]
            change = after - before if direction == "maximize" else before - after
            require(kind in ("relative_improvement", "difference"), f"{where}: unknown derived kind {kind!r}")
            if kind == "relative_improvement":
                require(before > 0, f"{where}: relative improvement requires a positive baseline")
            actual = change / before if kind == "relative_improvement" else change
        if "expected" in claim:
            expected = number(claim["expected"], where + " expected value")
            tolerance = number(claim.get("tolerance", 0), where + " tolerance")
            require(tolerance >= 0 and abs(actual - expected) <= tolerance,
                    f"{where}: {kind} for {method} is {actual}, expected {expected} (±{tolerance})")
        derived.append((claim, actual))
    return keys, list(rows), values, targets, best, means, derived


def first_change(steps):
    """Ignore emphasis and spacing when locating the first changed cell pair."""
    def value(text):
        return ' '.join(text.replace('**', '').split())
    return next((i for i, step in enumerate(steps) if value(step['left']) != value(step['right'])), None)


def audit_spec(spec, slides):
    """The opt-in research block is shared by the builder and storyboard checker."""
    require(isinstance(spec, dict), 'spec: expected an object')
    require(isinstance(slides, list), 'slides: expected a list')
    slide_positions = {}
    for i, slide in enumerate(slides, 1):
        fields(slide, "", f"slide {i}")
        optional_fields(slide, "speaker_notes", f"slide {i}")
        require("show_steps" not in slide or slide.get("layout") == "walkthrough",
                f"slide {i}: show_steps is only for worked examples")
        if 'id' in slide:
            fields(slide, "id", f"slide {i}")
            require(slide['id'] not in slide_positions, f"slide {i}: repeated slide ID {slide['id']}")
            slide_positions[slide['id']] = i
    research = spec.get("research")
    scientific = [(i, s) for i, s in enumerate(slides, 1)
                  if (s.get("layout") in ("mechanism", "architecture", "tasks", "training", "experiment", "walkthrough")
                       or "science" in s)]
    if research is None and not scientific:
        return
    require(isinstance(research, dict), "research: expected an object for scientific slides")
    evidence = index(research.get("evidence", []), "source", "evidence", True)
    modules = index(research.get("modules", []), "label", "modules")
    tasks = index(research.get("tasks", []), "target input output checkpoint_id claim_scope", "tasks")
    experiments = index(research.get("experiments", []), "question dataset split training_inputs test_inputs target checkpoint_id claim_scope", "experiments")
    for key, task in tasks.items():
        ids(task.get("module_ids"), modules, f"task {key} modules")
        ids(task.get("training_evidence_ids"), evidence, f"task {key} training sources")
        optional_fields(task, "label readout head_training prediction_unit comparison_unit", f"task {key}")
    for key, experiment in experiments.items():
        where = f"experiment {key}"
        ids(experiment.get("evidence_ids"), evidence, where + " sources")
        optional_fields(experiment, "sample_unit split_unit evaluation_unit", where)
        task_id = experiment.get("task_id")
        if task_id is not None:
            ids([task_id], tasks, where + " task")
            require(experiment["checkpoint_id"] == tasks[task_id]["checkpoint_id"],
                    f"{where}: checkpoint differs from task {task_id}; identify independent prototypes separately")
        result_data(experiment, where)
        steps = experiment.get('protocol', [])
        require(isinstance(steps, list) and all(isinstance(step, str) and step.strip() for step in steps),
                f'{where}: protocol must contain step labels in chronological order')

    stages = {}
    for i, slide in scientific:
        if slide.get("layout") == "training":
            require(isinstance(slide.get('stages'), list) and 1 <= len(slide['stages']) <= 5,
                    f'slide {i}: expected 1–5 training stages')
            for key, stage in index(slide.get("stages"), "label data", f"slide {i} stages", True).items():
                require(key not in stages, f"slide {i}: repeated stage {key}")
                parents = stage.get("inherits", [])
                ids(parents, stages, f"stage {key} inherits", False)
                ids(stage.get("module_ids"), modules, f"stage {key} modules")
                ids(stage.get("evidence_ids"), evidence, f"stage {key} sources")
                if 'learning' in stage:
                    validate_learning(stage, modules, f"stage {key} learning")
                else:
                    fields(stage, 'supervision updates frozen', f'stage {key}')
                stages[key] = stage
    if 'checkpoints' in research:
        checkpoints = index(research['checkpoints'], "label", "checkpoints", True)
        for key, checkpoint in checkpoints.items():
            where = f"checkpoint {key}"
            ids(checkpoint.get('module_ids'), modules, where + ' modules')
            ids(checkpoint.get('evidence_ids'), evidence, where + ' sources')
            if 'stage_id' in checkpoint:
                ids([checkpoint['stage_id']], stages, where + ' stage')
                produced = set(stages[checkpoint['stage_id']]['module_ids'])
                require(set(checkpoint['module_ids']) <= produced,
                        f"{where}: modules absent from producing stage {checkpoint['stage_id']}")
        for key, task in tasks.items():
            ids([task['checkpoint_id']], checkpoints, f"task {key} checkpoint")
            require(set(task['module_ids']) <= set(checkpoints[task['checkpoint_id']]['module_ids']),
                    f"task {key}: checkpoint does not contain all required modules")
        for key, experiment in experiments.items():
            ids([experiment['checkpoint_id']], checkpoints, f"experiment {key} checkpoint")
    for i, slide in scientific:
        where = f"slide {i}"
        fields(slide, "id", where)
        science = slide.get("science")
        fields(science, "question takeaway", where + " science")
        prerequisites = science.get('prerequisites', [])
        require(isinstance(prerequisites, list) and all(isinstance(item, str) and item.strip() for item in prerequisites),
                f'{where}: prerequisites must be a list of short descriptions')
        depends_on = science.get('depends_on', [])
        ids(depends_on, slide_positions, where + ' dependencies', False)
        require(all(slide_positions[key] < i for key in depends_on),
                f'{where}: depends_on must refer to earlier slides')
        if 'next_slide' in science:
            ids([science['next_slide']], slide_positions, where + ' next slide')
            require(slide_positions[science['next_slide']] > i, f'{where}: next_slide must be later in the deck')
        ids(science.get("evidence_ids"), evidence, where + " science sources")
        ids(science.get("task_ids", []), tasks, where + " tasks", False)
        layout = slide.get("layout")
        if layout in ("mechanism", "architecture"):
            flow_nodes = validate_graph(slide, modules, where)
            if science.get("task_ids"):
                used = {node.get("module_id") for node in slide["nodes"] if node['id'] in flow_nodes}
                for task_id in science["task_ids"]:
                    require(set(tasks[task_id]["module_ids"]) <= used,
                            f"{where}: diagram does not identify all modules on a data path for task {task_id}")
        elif layout == "walkthrough":
            if "show_steps" in slide:
                answer = slides[i] if i < len(slides) else {}
                require(answer.get("layout") == "walkthrough" and "show_steps" not in answer
                        and answer.get("id") and science.get("next_slide") == answer["id"],
                        f"{where}: link a prediction to the full walkthrough on the next slide")
                require(slide.get("title") == answer.get("title") and slide.get("boundary") == answer.get("boundary")
                        and isinstance(answer.get("science"), dict)
                        and science["evidence_ids"] == answer["science"].get("evidence_ids")
                        and not any(k in slide for k in ("given", "steps", "left_label", "right_label")),
                        f"{where}: share a neutral title, boundary and sources, keeping steps only on the answer")
                require(type(slide["show_steps"]) is int and isinstance(answer.get("steps"), list)
                        and 1 <= slide["show_steps"] < len(answer["steps"]),
                        f"{where}: reveal a nonempty proper prefix of the worked steps")
                continue
            fields(slide, "title given left_label right_label", where)
            require(slide["left_label"].strip() != slide["right_label"].strip(),
                    f"{where}: distinguish the two alternatives")
            steps = slide.get("steps")
            require(isinstance(steps, list) and 2 <= len(steps) <= 4,
                    f"{where}: expected 2–4 aligned steps")
            for step in steps:
                fields(step, "name left right why", where + " step")
            require(first_change(steps) is not None,
                    f"{where}: identify the first observable difference")
        elif layout == "tasks":
            require(1 <= len(science.get('task_ids', [])) <= 2, f'{where}: expected 1–2 tasks')
            for task_id in science['task_ids']:
                fields(tasks[task_id], 'readout', f'task {task_id}')
        elif layout == "training":
            used = {module for stage in slide["stages"] for module in stage["module_ids"]}
            for task_id in science.get("task_ids", []):
                require(set(tasks[task_id]["module_ids"]) <= used,
                        f"{where}: stages do not identify all modules for task {task_id}")
        elif layout == "experiment":
            panels = slide.get("panels")
            require(isinstance(panels, list) and 1 <= len(panels) <= 2, f"{where}: expected 1–2 panels")
            for panel in panels:
                fields(panel, "experiment_id view", where + " panel")
                ids([panel["experiment_id"]], experiments, where + " panel experiment")
                exp = experiments[panel["experiment_id"]]
                require(not exp.get("task_id") or exp["task_id"] in science.get("task_ids", []),
                        f"{where}: panel references an experiment outside its slide tasks")
                require(panel["view"] in ("table", "bars", "differences"),
                        f"{where}: use table, bars or differences")
                if panel["view"] == "differences":
                    methods = {c["id"] for c in exp["comparisons"]}
                    fields(panel, "baseline", where)
                    require(len(panels) == 1 and 2 <= len(methods) <= 3 and panel["baseline"] in methods,
                            f"{where}: differences needs one full-width panel, one baseline and 1–2 alternatives")
                    require(exp["metric"]["direction"] in ("minimize", "maximize"),
                            f"{where}: show per-row targets with a table")
                precision = panel.get("precision", 3)
                require(type(precision) is int and 0 <= precision <= 8, f"{where}: precision must be 0–8")
                if 'show_derived' in panel:
                    require(type(panel['show_derived']) is bool, f'{where}: show_derived must be a boolean')
                require(panel["view"] != "bars" or exp["metric"]["direction"] != "target_match",
                        f"{where}: use a table to show each observed target beside its predictions")


def validate_learning(stage, modules, where):
    """Check explicit parameter roles and the training path, not prose truth."""
    learning = stage['learning']
    fields(learning, 'input target loss sample_unit split_unit', where)
    optional_fields(learning, 'prediction', where)
    trainable = learning.get('trainable_module_ids')
    frozen = learning.get('frozen_module_ids')
    ids(trainable, modules, where + ' trainable modules')
    ids(frozen, modules, where + ' frozen modules', False)
    require(not set(trainable) & set(frozen), f'{where}: a module cannot be both trainable and frozen')
    require(set(trainable) | set(frozen) == set(stage['module_ids']),
            f'{where}: trainable and frozen modules must partition stage.module_ids')
    action = learning.get('action')
    fields(action, 'mode', where + ' action')
    require(action['mode'] in ('none', 'conditioned'), f'{where}: invalid action mode')
    if action['mode'] == 'conditioned':
        fields(action, 'representation injection', where + ' action')
    else:
        require(not {'representation', 'injection'} & action.keys(),
                f'{where}: action mode none contradicts an action representation or injection')
    if 'rollout' in learning:
        rollout = learning['rollout']
        fields(rollout, 'mode state_source', where + ' rollout')
        require(rollout['mode'] in ('single_step', 'teacher_forced', 'free_running', 'mixed'),
                f'{where}: invalid rollout mode')
        if 'steps' in rollout:
            require(type(rollout['steps']) is int and rollout['steps'] > 0,
                    f'{where}: rollout steps must be a positive integer')
            require(rollout['mode'] != 'single_step' or rollout['steps'] == 1,
                    f'{where}: single_step rollout must have one step')


def validate_graph(slide, modules, where):
    nodes = index(slide.get("nodes"), "label", where + " nodes", True)
    edges = slide.get("edges")
    require(isinstance(edges, list) and bool(edges), f"{where}: missing diagram edges")
    positions = set()
    for key, node in nodes.items():
        row, col = node.get("row"), node.get("col")
        require(type(row) is int and 0 <= row <= 2 and type(col) is int and 0 <= col <= 4,
                f"{where}/{key}: use row 0–2 and col 0–4")
        require((row, col) not in positions, f"{where}/{key}: occupied grid position")
        positions.add((row, col))
        require(node.get("kind", "operation") in ("input", "operation", "output"),
                f"{where}/{key}: invalid node kind")
        if "module_id" in node:
            ids([node["module_id"]], modules, where + " module")
    used, edge_keys = set(), set()
    flow_inputs, flow_outputs = set(), set()
    for edge in edges:
        fields(edge, "from to", where + " edge")
        ids([edge["from"], edge["to"]], nodes, where + " edge endpoints")
        require(edge.get("kind", "flow") in ("flow", "supervision", "feedback"), f"{where}: invalid edge kind")
        edge_key = (edge['from'], edge['to'], edge.get('kind', 'flow'))
        require(edge_key not in edge_keys, f'{where}: repeated diagram edge')
        edge_keys.add(edge_key)
        if edge.get("kind", "flow") == "flow":
            require(nodes[edge["from"]]["col"] < nodes[edge["to"]]["col"], f"{where}: data flow must advance a column")
            flow_inputs.add(edge["from"])
            flow_outputs.add(edge["to"])
        require(edge['from'] != edge['to'], f'{where}: place the feedback target in a separate node')
        used.update((edge["from"], edge["to"]))
    if 'legend_labels' in slide:
        labels = slide['legend_labels']
        require(isinstance(labels, dict), f'{where}: legend_labels must be an object')
        allowed = {'input', 'operation', 'output', 'flow', 'supervision', 'feedback'}
        present = {node.get('kind', 'operation') for node in nodes.values()}
        present.update(edge.get('kind', 'flow') for edge in edges)
        for kind, label in labels.items():
            require(kind in allowed, f'{where}: unknown legend encoding {kind!r}')
            require(kind in present, f'{where}: legend encoding {kind!r} is not used in this diagram')
            require(isinstance(label, str) and label.strip(),
                    f'{where}: legend label for {kind!r} must be nonempty text')
    require(used == nodes.keys(), f"{where}: disconnected diagram node")
    declared_inputs = {k for k, node in nodes.items() if node.get('kind') == 'input'}
    declared_outputs = {k for k, node in nodes.items() if node.get('kind') == 'output'}
    require(not declared_inputs & flow_outputs, f'{where}: an input node cannot receive data flow')
    starts = {k for k in flow_inputs - flow_outputs if nodes[k].get('kind') == 'input'}
    reached = set(starts)
    for column in sorted({node['col'] for node in nodes.values()}):
        reached.update(edge['to'] for edge in edges if edge.get('kind', 'flow') == 'flow'
                       and edge['from'] in reached and nodes[edge['from']]['col'] == column)
    require(declared_outputs and declared_outputs <= reached,
            f'{where}: every output needs a data path from an input')
    require(flow_inputs | flow_outputs <= reached,
            f'{where}: a data-flow branch is not reachable from an input')
    reaches_output = set(declared_outputs)
    for column in sorted({node['col'] for node in nodes.values()}, reverse=True):
        reaches_output.update(edge['from'] for edge in edges if edge.get('kind', 'flow') == 'flow'
                              and edge['to'] in reaches_output and nodes[edge['to']]['col'] == column)
    require(flow_inputs | flow_outputs <= reaches_output,
            f'{where}: every data-flow branch must reach an output')
    formula = slide.get("formula")
    if formula is not None:
        fields(formula, "text note", where + " formula")
        symbols = index(formula.get("symbols"), "meaning", where + " symbols", True)
        require(all(symbol in formula["text"] for symbol in symbols),
                f"{where}: a declared symbol does not appear in the equation")
    return reached & reaches_output


def main(argv):
    import argparse
    from pathlib import Path

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("spec", type=Path)
    args = parser.parse_args(argv)
    try:
        spec = json.loads(args.spec.read_text(encoding="utf-8"))
        audit_spec(spec, spec["slides"])
    except (KeyError, TypeError, ValueError) as exc:
        parser.exit(1, f"Scientific spec: {exc}\n")
    print("Scientific specification checks passed.")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
