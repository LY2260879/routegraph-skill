import copy
import sys
import unittest
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts/reconstruction'))
sys.path.insert(0,str(ROOT/'tests'))
from scene import apply_patch, compile_scene, read_json, validate
from diagram import digest, edge_points, style_for
from make_diagram_cases import stress, workflow


class DiagramTests(unittest.TestCase):
    def setUp(self):
        self.scene=stress()
        self.style=read_json(ROOT/'assets/style_presets/scientific_metallic.json')

    def patch(self, changes):
        return apply_patch(self.scene,dict(source_scene_sha256=digest(self.scene),changes=changes))

    def test_shared_entry_compiles_graph(self):
        plan=compile_scene(self.scene,ROOT,self.style)
        self.assertEqual('routegraph.render-plan.v1',plan['schema_version'])
        self.assertEqual(8,len(plan['diagram']['edges']))
        self.assertEqual(['trunk'],plan['preflight']['junctions']['branch']['incoming'])
        self.assertEqual(2,len(plan['preflight']['junctions']['merge']['incoming']))

    def test_multibend_dash_has_one_ordered_path(self):
        edge=compile_scene(self.scene,ROOT,self.style)['diagram']['edges'][-1]
        self.assertEqual('dash',edge['style']['dash'])
        self.assertEqual([[710,397],[670,397],[670,330],[105,330],[105,184]],edge['points'])

    def test_node_move_updates_incident_routes(self):
        result=self.patch([dict(id='input',set=dict(box=[70,140,130,54]),reason='Reference alignment')])
        plan=compile_scene(result,ROOT,self.style)
        self.assertEqual([200,167],plan['diagram']['edges'][0]['points'][0])
        self.assertEqual([135,194],plan['diagram']['edges'][-1]['points'][-1])
        self.assertEqual([40,130,130,54],self.scene['nodes'][0]['box'])

    def test_group_move_updates_all_members(self):
        result=self.patch([dict(collection='groups',id='models',translate=[15,10],reason='Move panel')])
        self.assertEqual([355,85,140,60],result['nodes'][2]['box'])
        self.assertEqual([355,240,140,60],result['nodes'][3]['box'])
        self.assertEqual(self.scene['nodes'][0],result['nodes'][0])

    def test_module_translation_moves_text_and_panel(self):
        scene=workflow()
        patch=dict(source_scene_sha256=digest(scene),changes=[dict(collection='groups',id='drawing-group',translate=[10,15],reason='Move module')])
        result=apply_patch(scene,patch)
        self.assertEqual([630,173,252,268],result['panels'][2]['box'])
        text=next(t for t in result['texts'] if t['id']=='drawing-heading')
        self.assertEqual([650,261,221,34],text['box'])

    def test_experience_lookup_resolves_source_and_entry(self):
        from experience import search
        entries=search('折线')
        self.assertEqual('routegraph-continuous-routing',entries[0]['id'])
        self.assertTrue(Path(entries[0]['reference']).is_file())
        entries=search('freeform')
        self.assertEqual('bilibili-bv1p96kyae2t',entries[0]['id'])
        self.assertEqual(201,entries[0]['source']['duration_seconds'])

    def test_endpoint_and_direction_patch(self):
        edge=copy.deepcopy(self.scene['edges'][0])
        result=self.patch([dict(collection='edges',id='trunk',set=dict(source=edge['target'],target=edge['source'],style=dict(begin='diamond',end='open')),reason='Correct direction')])
        changed=result['edges'][0]
        self.assertEqual('branch',changed['source']['node'])
        self.assertEqual('diamond',style_for(changed,result)['begin'])

    def test_stale_patch_rejected(self):
        with self.assertRaises(ValueError):apply_patch(self.scene,dict(source_scene_sha256='stale',changes=[]))

    def test_duplicate_ids_across_collections_rejected(self):
        self.scene['texts'][0]['id']='input'
        with self.assertRaises(ValueError):validate(self.scene)

    def test_unknown_endpoint_rejected(self):
        self.scene['edges'][0]['target']['node']='missing'
        with self.assertRaises(ValueError):validate(self.scene)

    def test_unknown_style_rejected(self):
        self.scene['edges'][0]['style']['end']='unknown'
        with self.assertRaises(ValueError):validate(self.scene)

    def test_connector_cannot_accept_manual_waypoints(self):
        self.scene['edges'][0]['route']['waypoints']=[[10,10]]
        with self.assertRaises(ValueError):validate(self.scene)

    def test_connector_midpoint_restriction(self):
        self.scene['nodes'][0]['ports']={'offset':dict(side='right',fraction=.3)}
        self.scene['edges'][0]['source']['port']='offset'
        with self.assertRaises(ValueError):validate(self.scene)

    def test_polyline_accepts_fractional_ports(self):
        self.scene['nodes'][0]['ports']={'offset':dict(side='right',fraction=.3)}
        self.scene['edges'][0].update(kind='polyline',source=dict(node='input',port='offset'))
        self.assertEqual([],validate(self.scene))

    def test_cross_panel_must_be_explicit(self):
        scene=workflow();scene['edges'][0].pop('cross_panel')
        with self.assertRaises(ValueError):validate(scene)

    def test_nan_waypoint_rejected(self):
        self.scene['edges'][-1]['route']['waypoints'][0][0]=float('nan')
        with self.assertRaises(ValueError):validate(self.scene)

    def test_diagonal_orthogonal_route_rejected(self):
        self.scene['edges'][-1]['route']['waypoints']=[[660,390],[100,330]]
        with self.assertRaises(ValueError):validate(self.scene)

    def test_inventory_mismatch_rejected(self):
        self.scene['expected_inventory']={'edges':['missing']}
        with self.assertRaises(ValueError):validate(self.scene)

    def test_connected_crossing_requires_junction(self):
        self.scene['crossings']=[dict(edges=['branch-a','merge-a'],point=[480,105],connected=True)]
        with self.assertRaises(ValueError):validate(self.scene)

    def test_uncertainty_has_traceable_region(self):
        self.scene['uncertainties']=[dict(question='Unreadable')]
        with self.assertRaises(ValueError):validate(self.scene)

    def test_style_override_keeps_reference_legend(self):
        self.scene['edge_styles']={'flow':dict(color='FF0000',dash='dash')}
        edge=self.scene['edges'][0];edge['style_key']='flow';edge['style']={'color':'00FF00'}
        self.assertEqual('00FF00',style_for(edge,self.scene)['color'])
        self.assertEqual('dash',style_for(edge,self.scene)['dash'])

    def test_construction_step_dependencies_checked(self):
        self.scene['construction_steps']=[dict(id='shape',targets=['input'],operation='native_rectangle',reason='Visible housing',depends_on=['missing'])]
        with self.assertRaises(ValueError):validate(self.scene)

    def test_zero_length_connector_rejected(self):
        self.scene['edges'][0]['target']=copy.deepcopy(self.scene['edges'][0]['source'])
        with self.assertRaises(ValueError):validate(self.scene)

    def test_group_translation_moves_cubic_controls(self):
        self.scene['edges'].append(dict(id='curve',kind='curve',source=dict(node='a',port='right'),target=dict(node='b',port='right'),route=dict(controls=[[600,100],[600,260]])))
        result=self.patch([dict(collection='groups',id='models',translate=[30,20],reason='Move entire component including curve')])
        self.assertEqual([[630,120],[630,280]],result['edges'][-1]['route']['controls'])

    def test_collinear_overlaps_require_review(self):
        from diagram import collinear_overlap
        self.assertTrue(collinear_overlap([40,110],[320,110],[140,110],[420,110]))
        self.assertFalse(collinear_overlap([40,110],[140,110],[140,110],[420,110]))

    def test_reference_checksum_checked(self):
        scene=workflow();scene['references'][0]['sha256']='changed'
        with self.assertRaises(ValueError):compile_scene(scene,ROOT,self.style)

    def test_instrument_geometry_patch_updates_bounds(self):
        scene=read_json(ROOT/'assets/examples/instrument_reconstruction/charging_collection.scene.json')
        component=next(c for c in scene['components'] if c['component_id']=='spacer')
        geometry=copy.deepcopy(component['geometry_parameters']);geometry['length']+=10
        patch=dict(source_scene_sha256=digest(scene),changes=[dict(component_id='spacer',set=dict(geometry_parameters=geometry),reason='Resize component')])
        result=apply_patch(scene,patch)
        changed=next(c for c in result['components'] if c['component_id']=='spacer')
        self.assertGreater(changed['bounding_box'][2],component['bounding_box'][2])
        compile_scene(result,ROOT/'assets/examples/instrument_reconstruction/charging_collection.scene.json',self.style)

    def test_instrument_move_updates_label_and_leader(self):
        scene=read_json(ROOT/'assets/examples/instrument_reconstruction/charging_collection.scene.json')
        component=next(c for c in scene['components'] if c['component_id']=='spacer')
        position=copy.deepcopy(component['relative_position']);position['origin'][0]+=20
        patch=dict(source_scene_sha256=digest(scene),changes=[dict(component_id='spacer',set=dict(relative_position=position,label='Revised spacer'),reason='Move labelled component')])
        result=apply_patch(scene,patch)
        changed=next(c for c in result['components'] if c['component_id']=='spacer')
        self.assertEqual(component['label_anchor']['target'][0]+20,changed['label_anchor']['target'][0])
        self.assertEqual('Revised spacer',changed['label'])

    def test_occlusion_order_checked(self):
        self.scene['occlusion']=[dict(front='trunk',back='input')]
        with self.assertRaises(ValueError):validate(self.scene)

    def test_freeform_requires_real_cubic_controls(self):
        self.scene['nodes'][0].update(kind='freeform',path=[dict(command='move',point=[0,0]),dict(command='cubic',point=[1,1])])
        with self.assertRaises((ValueError,KeyError)):validate(self.scene)


if __name__=='__main__':unittest.main()
