"""Reject scientifically misleading links in otherwise plausible slide specs."""
from pathlib import Path
import sys
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))
from scientific_spec import audit_spec, result_data


def example():
    """Synthetic records, deliberately independent of presentation templates."""
    modules = ['encoder', 'transition', 'decoder']
    source = ['synthetic']
    task = dict(id='future', target='Future signal', input='Initial signal and action',
                output='Predicted signal', readout='Decode the predicted state',
                checkpoint_id='calibrated', claim_scope='Synthetic illustration',
                module_ids=modules, training_evidence_ids=source,
                prediction_unit='One simulated sample', comparison_unit='Held-out sequence')
    experiment = dict(id='forecast', task_id='future', question='Does rollout help?',
                      dataset='Synthetic sequences', split='Hold out entire sequences',
                      training_inputs='Observed training sequences', test_inputs='Initial sample',
                      target='Future signal', checkpoint_id='calibrated', claim_scope='Synthetic only',
                      evidence_ids=source, sample_unit='Sequence', split_unit='Sequence',
                      evaluation_unit='Held-out sequence', metric=dict(name='RMSE', direction='minimize',
                                                                      meaning='Signal reconstruction error'),
                      comparisons=[dict(id='model', label='Rollout', role='proposed'),
                                   dict(id='direct', label='Direct', role='matched_baseline',
                                        controlled_change='Predict the terminal state in one step')],
                      results=[dict(id='A', values=dict(model='0.30', direct='0.40'))])

    def science(question, **kwargs):
        return dict(question=question, takeaway=question, evidence_ids=source,
                    task_ids=['future'], **kwargs)

    def stage(stage_id, trainable, frozen, **kwargs):
        return dict(id=stage_id, label=stage_id, data='Synthetic sequence pairs',
                    supervision='Observed terminal signal', updates='Transition parameters',
                    frozen='Pretrained representation', module_ids=modules, evidence_ids=source,
                    learning=dict(input='Initial state and action', target='Observed terminal signal',
                                  loss='Mean squared prediction error', sample_unit='Sequence',
                                  split_unit='Sequence', trainable_module_ids=trainable,
                                  frozen_module_ids=frozen,
                                  action=dict(mode='conditioned', representation='An action vector',
                                              injection='Concatenate with state before transition'),
                                  rollout=dict(mode='single_step', state_source='Observed initial state', steps=1)),
                    **kwargs)

    nodes = [dict(id='input', label='Input', row=0, col=0, kind='input')]
    nodes += [dict(id=module, module_id=module, label=module, row=0, col=i + 1)
              for i, module in enumerate(modules)]
    nodes += [dict(id='output', label='Output', row=0, col=4, kind='output')]
    edges = [dict(**{'from': left['id'], 'to': right['id']})
             for left, right in zip(nodes, nodes[1:])]
    slides = [
        dict(id='architecture', layout='architecture', science=science('What produces the prediction?'),
             nodes=nodes, edges=edges),
        dict(id='tasks', layout='tasks', science=science('What is predicted?', depends_on=['architecture'])),
        dict(id='training', layout='training', science=science('How is the model trained?', depends_on=['tasks']),
             stages=[stage('fit', ['transition', 'decoder'], ['encoder']),
                     stage('calibrate', ['transition'], ['encoder', 'decoder'], inherits=['fit'])]),
        dict(id='evidence', layout='experiment', science=science('Does it generalize?', depends_on=['training']),
             panels=[dict(experiment_id='forecast', view='table')]),
    ]
    research = dict(evidence=[dict(id='synthetic', source='Synthetic fixture in this test')],
                    modules=[dict(id=m, label=m) for m in modules], tasks=[task],
                    experiments=[experiment],
                    checkpoints=[dict(id='calibrated', label='Calibrated run', module_ids=modules,
                                      evidence_ids=source, stage_id='calibrate')])
    return dict(research=research, slides=slides)


class ScientificContracts(unittest.TestCase):
    def assert_invalid(self, mutate, message):
        spec = example()
        mutate(spec)
        with self.assertRaisesRegex(ValueError, message):
            audit_spec(spec, spec['slides'])

    def test_complete_contract_and_legacy_records_both_validate(self):
        spec = example()
        audit_spec(spec, spec['slides'])
        del spec['research']['checkpoints']
        for slide in spec['slides']:
            slide['science'].pop('depends_on', None)
            for stage in slide.get('stages', []):
                del stage['learning']
        audit_spec(spec, spec['slides'])

    def test_checkpoint_registry_links_artifact_to_stages_and_task_modules(self):
        cases = [
            (lambda s: s['research']['checkpoints'][0].update(id='different'), 'unknown ID'),
            (lambda s: s['research']['checkpoints'][0].update(stage_id='missing'), 'unknown ID'),
            (lambda s: s['research']['checkpoints'][0].update(module_ids=['transition']), 'all required modules'),
            (lambda s: s['research']['checkpoints'][0].update(evidence_ids=['unknown']), 'unknown ID'),
            (lambda s: s['research']['experiments'][0].update(checkpoint_id='another'), 'checkpoint differs'),
            (lambda s: s['research'].update(checkpoints=None), 'expected records'),
        ]
        for mutate, message in cases:
            with self.subTest(message=message):
                self.assert_invalid(mutate, message)

    def test_checkpoint_cannot_claim_a_module_absent_from_producing_stage(self):
        spec = example()
        spec['research']['modules'].append(dict(id='extra', label='Separate model'))
        spec['research']['checkpoints'][0]['module_ids'] = ['encoder', 'transition', 'decoder', 'extra']
        with self.assertRaisesRegex(ValueError, 'absent from producing stage'):
            audit_spec(spec, spec['slides'])

    def test_external_checkpoint_need_not_have_a_displayed_training_stage(self):
        spec = example()
        del spec['research']['checkpoints'][0]['stage_id']
        audit_spec(spec, spec['slides'])

    def test_parameter_roles_must_be_unambiguous_and_complete(self):
        cases = [
            (dict(trainable_module_ids=['transition', 'encoder']), 'both trainable and frozen'),
            (dict(frozen_module_ids=[]), 'partition'),
            (dict(trainable_module_ids=['missing']), 'unknown ID'),
            (dict(trainable_module_ids=[]), 'expected IDs'),
            (dict(frozen_module_ids=None), 'expected IDs'),
        ]
        for updates, message in cases:
            with self.subTest(updates=updates):
                self.assert_invalid(lambda s: s['slides'][2]['stages'][0]['learning'].update(updates), message)

    def test_learning_explains_action_entry_and_predicted_state_reuse(self):
        cases = [
            (dict(input=''), 'missing input'),
            (dict(loss=''), 'missing loss'),
            (dict(sample_unit=None), 'missing sample_unit'),
            (dict(action=dict(mode='conditioned', representation='Vector')), 'missing injection'),
            (dict(action=dict(mode='none', injection='Transition')), 'contradicts'),
            (dict(rollout=dict(mode='free_running')), 'missing state_source'),
            (dict(rollout=dict(mode='single_step', state_source='Observed', steps=2)), 'one step'),
            (dict(rollout=dict(mode='free_running', state_source='Predicted', steps=True)), 'positive integer'),
        ]
        for updates, message in cases:
            with self.subTest(updates=updates):
                self.assert_invalid(lambda s: s['slides'][2]['stages'][0]['learning'].update(updates), message)
        spec = example()
        learning = spec['slides'][2]['stages'][1]['learning']
        learning['rollout'] = dict(mode='free_running', state_source='Previous prediction', steps=2)
        audit_spec(spec, spec['slides'])

    def test_page_dependencies_resolve_to_earlier_unique_pages(self):
        cases = [
            (lambda s: s['slides'][1]['science'].update(depends_on=['evidence']), 'earlier slides'),
            (lambda s: s['slides'][1]['science'].update(depends_on=['tasks']), 'earlier slides'),
            (lambda s: s['slides'][1]['science'].update(depends_on=['unknown']), 'unknown ID'),
            (lambda s: s['slides'][1]['science'].update(depends_on=None), 'expected IDs'),
            (lambda s: s['slides'].append(dict(id='architecture', layout='cover')), 'repeated slide ID'),
        ]
        for mutate, message in cases:
            with self.subTest(message=message):
                self.assert_invalid(mutate, message)

    def test_tasks_page_requires_actual_readout_and_limited_task_count(self):
        self.assert_invalid(lambda s: s['research']['tasks'][0].pop('readout'), 'missing readout')
        self.assert_invalid(lambda s: s['slides'][1]['science'].update(task_ids=[]), 'expected 1–2 tasks')
        self.assert_invalid(lambda s: s['research']['tasks'][0].update(prediction_unit=None), 'missing prediction_unit')

    def test_every_output_requires_its_own_data_path(self):
        spec = example()
        graph = spec['slides'][0]
        graph['nodes'].append(dict(id='stray', label='Unsupported output', row=1, col=4, kind='output'))
        graph['edges'].append({'from': 'decoder', 'to': 'stray', 'kind': 'supervision'})
        with self.assertRaisesRegex(ValueError, 'every output needs a data path'):
            audit_spec(spec, spec['slides'])

    def test_unused_data_branch_and_supervision_only_task_module_are_rejected(self):
        spec = example()
        graph = spec['slides'][0]
        graph['nodes'].append(dict(id='unused', label='Unused computation', row=1, col=3))
        graph['edges'].append({'from': 'transition', 'to': 'unused'})
        with self.assertRaisesRegex(ValueError, 'every data-flow branch must reach an output'):
            audit_spec(spec, spec['slides'])

        spec = example()
        graph = spec['slides'][0]
        graph['nodes'][2].pop('module_id')
        graph['nodes'].append(dict(id='label', label='Training label', row=1, col=2,
                                   kind='input', module_id='transition'))
        graph['edges'].append({'from': 'label', 'to': 'decoder', 'kind': 'supervision'})
        with self.assertRaisesRegex(ValueError, 'all modules on a data path'):
            audit_spec(spec, spec['slides'])

    def test_supervision_only_label_is_allowed_but_disconnected_flow_is_not(self):
        spec = example()
        graph = spec['slides'][0]
        graph['nodes'].append(dict(id='label', label='Training label', row=1, col=2, kind='input'))
        graph['edges'].append({'from': 'label', 'to': 'decoder', 'kind': 'supervision'})
        audit_spec(spec, spec['slides'])
        graph['nodes'][-1]['kind'] = 'operation'
        graph['edges'][-1]['kind'] = 'flow'
        with self.assertRaisesRegex(ValueError, 'not reachable from an input'):
            audit_spec(spec, spec['slides'])

    def test_malformed_optional_records_raise_actionable_errors(self):
        cases = [
            (lambda s: s['research']['experiments'][0].update(derived=None), 'derived must be a list'),
            (lambda s: s['research']['experiments'][0].update(evaluation_unit=[]), 'missing evaluation_unit'),
            (lambda s: s['research']['experiments'][0]['metric'].update(meaning=None), 'missing meaning'),
            (lambda s: s['slides'][3]['panels'][0].update(show_derived='false'), 'must be a boolean'),
            (lambda s: s['slides'].append(None), 'expected an object'),
        ]
        for mutate, message in cases:
            with self.subTest(message=message):
                self.assert_invalid(mutate, message)
        with self.assertRaisesRegex(ValueError, 'expected an object'):
            audit_spec([], [])
        with self.assertRaisesRegex(ValueError, 'expected an object'):
            result_data(None, 'experiment')


if __name__ == '__main__':
    unittest.main()
