"""Synthetic identity/normalization and shared pipeline tests."""
from pathlib import Path
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from cfs_sources import archive_signatures, file_signature, load_archive, normalize_source, reconcile
from validate_cfs_sources import dashboard_definitions

A = "00000000-0000-4000-8000-000000000001"
B = "00000000-0000-4000-8000-000000000002"
R = "00000000-0000-4000-8000-000000000010"
CONTRACT = {"id", "uuid", "root_uuid", "consent", "today", "date", "submission_time", "child_age", "issue_food"}


def sample(**changes):
    row = {"id": 1, "uuid": A, "root_uuid": "uuid:"+R, "consent": "Yes", "today": "2026-09-01",
           "date": "2026-08-20", "submission_time": "2026-09-03T10:00:00Z", "child_age": 10, "issue_food": 1}
    row.update(changes)
    return row


def source(rows, live=False, filename="primary.xlsx"):
    return normalize_source(pd.DataFrame(rows), "Live Kobo" if live else "Historical archive", filename,
                            {c:c for c in CONTRACT}, lambda s:str(s).strip().casefold(), CONTRACT)


class SourceTests(unittest.TestCase):
    def test_equivalent_copies_prefer_live(self):
        data, meta = reconcile([source([sample()]), source([sample(uuid="uuid:"+A.upper())], True)])
        self.assertEqual(len(data), 1)
        self.assertEqual(meta["duplicates_removed"], 1)
        self.assertEqual(data.iloc[0].data_source, "Live Kobo")
        self.assertEqual(data.iloc[0].source_membership, "Historical archive; Live Kobo")

    def test_same_uuid_changed_answers_keeps_both(self):
        _, meta = reconcile([source([sample()]), source([sample(child_age=11)],True)])
        self.assertEqual(meta["combined_rows"], 2)
        self.assertEqual(meta["conflict_rows"], 2)

    def test_same_root_different_versions_are_not_deleted(self):
        _, meta = reconcile([source([sample()]), source([sample(uuid=B,child_age=11)],True)])
        self.assertEqual(meta["root_revision_groups"], 1)
        self.assertEqual(meta["combined_rows"], 2)
        self.assertEqual(meta["conflict_rows"], 2)

    def test_same_id_different_uuid_and_root_flags_collision(self):
        _, meta = reconcile([source([sample()]), source([sample(uuid=B,root_uuid=B)],True)])
        self.assertEqual(meta["id_collision_groups"], 1)
        self.assertEqual(meta["conflict_rows"], 2)

    def test_repeated_child_visit_with_new_identity_is_legitimate(self):
        _, meta = reconcile([source([sample()]),source([sample(id=2,uuid=B,root_uuid=B)],True)])
        self.assertEqual(meta["combined_rows"], 2)
        self.assertEqual(meta["conflict_rows"], 0)

    def test_missing_uuid_never_automatically_removed(self):
        _, meta = reconcile([source([sample(uuid=None,id=None,root_uuid=None)]*2)])
        self.assertEqual(meta["combined_rows"], 2)
        self.assertEqual(meta["identity_unresolved_rows"], 2)
        self.assertEqual(meta["possible_duplicates_without_uuid"], 1)

    def test_same_uuid_conflicting_ids_are_retained(self):
        _, meta = reconcile([source([sample()]),source([sample(id=99)],True)])
        self.assertEqual(meta["conflict_rows"], 2)

    def test_operational_metadata_differences_are_audited(self):
        data, meta = reconcile([source([sample(status="submitted")]),source([sample(status="edited")],True)])
        self.assertEqual(meta["combined_rows"], 1)
        self.assertIn("operational_metadata",data.attrs["private_reconciliation_audit"][0])

    def test_boolean_indicators_compare_to_excel_integer_choices(self):
        _,meta=reconcile([source([sample(issue_food=1)]),source([sample(issue_food=True)],True)])
        self.assertEqual(meta["duplicates_removed"],1)

    def test_new_populated_field_is_not_silently_lost(self):
        _, meta = reconcile([source([sample()]),source([sample(new_answer="Recorded")],True)])
        self.assertEqual(meta["combined_rows"], 2)

    def test_contradictory_alias_values_are_retained(self):
        frame = pd.DataFrame([["Yes","No"]],columns=["consent","Do you consent?"])
        data = normalize_source(frame,"Historical archive","test.xlsx",{"Do you consent?":"consent"},str,CONTRACT)
        self.assertIn("No",data.iloc[0].tolist())
        self.assertEqual(data.attrs["diagnostics"]["alias_conflicts"][0]["rows"],1)

    def test_bad_date_is_reported_and_preserved(self):
        data=source([sample(submission_time="bad date")])
        self.assertTrue(pd.isna(data.iloc[0].submission_time))
        self.assertEqual(data.iloc[0]["__invalid__submission_time"],"bad date")

    def test_invalid_root_metadata_prevents_automatic_copy_deletion(self):
        _,meta=reconcile([source([sample(root_uuid="malformed")]),source([sample(root_uuid="different-invalid")],True)])
        self.assertEqual(meta["combined_rows"],2)
        self.assertEqual(meta["conflict_rows"],2)

    def test_reserved_input_source_is_not_trusted_or_dropped(self):
        data=source([sample(data_source="Original answer")])
        self.assertEqual(data.iloc[0].data_source,"Historical archive")
        self.assertEqual(data.iloc[0]["__reserved__data_source"],"Original answer")

    def test_empty_sources(self):
        data,meta=reconcile([source([]),source([],True)])
        self.assertTrue(data.empty)
        self.assertEqual(meta["combined_rows"],0)

    def test_same_size_replacement_and_file_override(self):
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/"archive.csv";path.write_text("answer\nfirst\n")
            before=file_signature(path)
            self.assertEqual(load_archive(before).iloc[0,0],"first")
            path.write_text("answer\nother\n")
            after=file_signature(path)
            self.assertNotEqual(before[3],after[3])
            self.assertEqual(len(archive_signatures(path,[path])),1)
            self.assertEqual(load_archive(after).iloc[0,0],"other")


class PipelineTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app=dashboard_definitions()

    def fixture(self):
        return pd.DataFrame([sample(child_gender="Female",staff_filling_form="Synthetic staff",
            camp_of_information_seeking="Kalobeyei Integrated Settlement",cfs_visited="Village 1",
            first_visit_tdh_cfs="Yes",child_living_with_disability="No",referral_made="No",
            games_played="Football",support_offered_text="Psychological First Aid")])

    def test_all_four_frames_share_one_combined_snapshot_and_date_priority(self):
        raw=self.fixture()
        with patch.dict(self.app,{"load_archive":lambda *a:raw,
              "fetch_kobo_submissions":lambda *a:(raw,"2026-09-03T10:00:00Z",1)}):
            frames=self.app["load_combined_dashboard"].__wrapped__("server","asset","token",(("primary",1,1,"digest"),))
        self.assertEqual(frames[0],1)
        self.assertEqual(frames[1].iloc[0].date,pd.Timestamp("2026-09-01"))
        self.assertEqual(frames[1].iloc[0].record_id,1)
        self.assertEqual(frames[1].attrs["source_metadata"]["duplicates_removed"],1)
        for frame in frames[1:5]:
            self.assertEqual(frame.attrs["source_metadata"]["combined_rows"],1)

    def test_missing_archive_uses_live_and_reports_missing_primary(self):
        def missing(*a):raise FileNotFoundError("primary")
        with patch.dict(self.app,{"load_archive":missing,
            "fetch_kobo_submissions":lambda *a:(self.fixture(),"2026-09-03T10:00:00Z",1)}):
            frames=self.app["load_combined_dashboard"].__wrapped__("server","asset","token",(("primary",None,None,None),))
        self.assertEqual(frames[1].attrs["source_metadata"]["live_rows"],1)
        self.assertFalse(frames[1].attrs["source_metadata"]["primary_archive_available"])

    def test_successful_empty_live_and_empty_archive(self):
        with patch.dict(self.app,{"load_archive":lambda *a:pd.DataFrame(),
            "fetch_kobo_submissions":lambda *a:(pd.DataFrame(),"2026-09-03T10:00:00Z",1)}):
            frames=self.app["load_combined_dashboard"].__wrapped__("server","asset","token",(("primary",1,1,"digest"),))
        self.assertEqual(frames[0],0)
        self.assertTrue(all(f.empty for f in frames[1:5]))

    def test_consent_no_remains_excluded(self):
        raw=self.fixture(); raw.loc[0,"consent"]="No"
        with patch.dict(self.app,{"load_archive":lambda *a:raw}):
            frames=self.app["load_combined_dashboard"].__wrapped__("","","",(("primary",1,1,"digest"),),use_live=False)
        self.assertEqual(frames[0],1)
        self.assertEqual(len(frames[1]),0)

    def test_live_yes_no_codes_match_archive_labels(self):
        archived=self.fixture();live=archived.copy()
        live["consent"]="yes";live["referral_made"]="no"
        with patch.dict(self.app,{"load_archive":lambda *a:archived,
            "fetch_kobo_submissions":lambda *a:(live,"2026-09-03T10:00:00Z",1)}):
            frames=self.app["load_combined_dashboard"].__wrapped__("server","asset","token",(("primary",1,1,"digest"),))
        self.assertEqual(frames[1].attrs["source_metadata"]["duplicates_removed"],1)

    def test_kobo_failure_does_not_silently_fallback(self):
        def fail(*a):raise RuntimeError("offline")
        with patch.dict(self.app,{"load_archive":lambda *a:self.fixture(),"fetch_kobo_submissions":fail}):
            with self.assertRaisesRegex(RuntimeError,"offline"):
                self.app["load_combined_dashboard"].__wrapped__("server","asset","token",(("primary",1,1,"digest"),))

    def test_public_export_strips_private_reconciliation_data(self):
        raw=self.fixture();raw["__invalid__child_name"]="Synthetic child"
        raw["submission_key"]=R;raw.attrs["private_reconciliation_audit"]=[{"deviceid":"private"}]
        public=self.app["privacy_safe_export"](raw)
        self.assertNotIn("__invalid__child_name",public)
        self.assertNotIn("submission_key",public)
        self.assertNotIn("private_reconciliation_audit",public.attrs)

    def test_render_frame_does_not_copy_audit_or_mutate_snapshot(self):
        class AuditMustStayInCache:
            def __deepcopy__(self, memo):
                raise AssertionError("Private audit copied during page rendering")
        snapshot = pd.DataFrame({"record_id": [1], "child_age": [10]})
        snapshot.attrs["private_reconciliation_audit"] = AuditMustStayInCache()
        view = self.app["dashboard_render_frame"](snapshot)
        self.assertFalse(view.attrs)
        view.loc[0, "child_age"] = 12
        self.assertEqual(snapshot.to_numpy()[0, 1], 10)
        self.assertIn("private_reconciliation_audit", snapshot.attrs)

    def test_final_display_rules_match_previous_per_rerun_rules(self):
        raw = pd.DataFrame([sample(child_gender="Female"), sample(id=2, uuid=B, child_age=17)])
        records = self.app["prepare_data"](raw)[0]
        finalized = self.app["finalize_dashboard_records"](records.copy())
        again = self.app["finalize_dashboard_records"](finalized.copy())
        pd.testing.assert_frame_equal(finalized, again)
        self.assertEqual(list(finalized["record_id"]), list(records["record_id"]))
        self.assertEqual(len(finalized), len(records))

    def test_failed_refresh_preserves_same_source_snapshot(self):
        state={}
        original=self.app["load_combined_dashboard"]
        with patch.dict(self.app,{"st":SimpleNamespace(session_state=state),"load_combined_dashboard":lambda *a:("complete",)}):
            result=self.app["combined_session_snapshot"](("server","asset","token"),(),"UTC",0,True)
        def fail(*a):raise RuntimeError("offline")
        with patch.dict(self.app,{"st":SimpleNamespace(session_state=state),"load_combined_dashboard":fail}):
            next_result=self.app["combined_session_snapshot"](("server","asset","token"),(),"UTC",1,True)
        self.assertEqual(result,next_result)
        self.assertTrue(state["cfs_source_refresh_failed"])

    def test_changed_asset_does_not_reuse_previous_snapshot(self):
        state={}
        with patch.dict(self.app,{"st":SimpleNamespace(session_state=state),"load_combined_dashboard":lambda *a:("complete",)}):
            self.app["combined_session_snapshot"](("server","asset","token"),(),"UTC",0,True)
        def fail(*a):raise RuntimeError("offline")
        with patch.dict(self.app,{"st":SimpleNamespace(session_state=state),"load_combined_dashboard":fail}):
            with self.assertRaisesRegex(RuntimeError,"offline"):
                self.app["combined_session_snapshot"](("server","other","token"),(),"UTC",1,True)


class LabelHarmonisationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app=dashboard_definitions()

    def test_kobo_codes_and_archive_labels_share_one_display_label(self):
        title=self.app["smart_title"]
        self.assertEqual(title("visual_impairment"),"Visual Impairment")
        self.assertEqual(title("Visual_impairment"),"Visual Impairment")
        self.assertEqual(title("Visual impairment"),"Visual Impairment")
        self.assertEqual(title(",kenya Red Cross"),"Kenya Red Cross")
        self.assertEqual(self.app["clean_disability_type"]("visual_impairment"),"Visual Impairment")

    def test_spelling_variants_merge_in_records_and_long_tables(self):
        df=pd.DataFrame({"record_id":[1,2,3],
                         "disability_type_display":["Visual_impairment","Visual Impairment","Visual Impairment"],
                         "external_referral_agency_clean":["LWF /Dra HI","LWF Dra HI","LWF Dra HI"]})
        issues=pd.DataFrame({"record_id":[1,1,2],"issue_clean":["Food","food","Shelter"]})
        empty=pd.DataFrame(columns=["record_id","support_clean"])
        games=pd.DataFrame(columns=["record_id","game_clean"])
        df,issues,_,_=self.app["harmonise_display_labels"](df,issues,empty,games)
        self.assertEqual(set(df["disability_type_display"]),{"Visual Impairment"})
        self.assertEqual(set(df["external_referral_agency_clean"]),{"LWF Dra HI"})
        self.assertEqual(sorted(issues["issue_clean"]),["Food","Shelter"])


class DisabilityGroupingTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app=dashboard_definitions()

    def test_form_choices_keep_their_category(self):
        clean=self.app["clean_disability_type"]
        for choice,expected in [
            ("Physical Disability","Physical Disability"),("Hearing Impairment","Hearing Impairment"),
            ("Speech Difficulty","Speech Difficulty"),("Visual Impairment","Visual Impairment"),("Albinism","Albinism"),
            ("Chronic illnesses (any disease that is dependent on medicines e.g. diabetes, blood pressure etc.)","Chronic illnesses"),
            ("Neurological impairments (ADHD, Bipolar, Autism, Intellectual Impairment, Dyslexia (learning disability) etc).","Neurological impairments"),
            ("Downsyndrome (children with delayed milestones, e.g. short neck, flatten facial profiles, upward slanting eyes etc)","Down syndrome"),
        ]:
            self.assertEqual(clean(choice),expected,choice)

    def test_written_answers_are_grouped_by_keyword(self):
        clean=self.app["clean_disability_type"]
        review=self.app["DISABILITY_REVIEW"]
        for answer,expected in [
            ("Mental Disability","Neurological impairments"),("Mental Health Problem","Neurological impairments"),
            ("Mental issues","Neurological impairments"),("Mentally torture","Neurological impairments"),
            ("mentaly disturbed","Neurological impairments"),("Epileptic","Neurological impairments"),
            ("Eyes problem","Visual Impairment"),("Difficult talking","Speech Difficulty"),
            ("deaf","Hearing Impairment"),("Lame leg","Physical Disability"),
            ("Cannot hear","Hearing Impairment"),("can't see","Visual Impairment"),("Not seeing well","Visual Impairment"),
            ("Has fits","Neurological impairments"),("Slow in class","Neurological impairments"),
            ("Behaviour problem","Neurological impairments"),("Heart problem","Chronic illnesses"),
            ("Club foot","Physical Disability"),("No voice","Speech Difficulty"),
            ("Card saparetion",review),("Other",review),
        ]:
            self.assertEqual(clean(answer),expected,answer)
        self.assertEqual(clean("early"),review)

    def test_review_table_lists_written_answers_needing_review_first(self):
        df=pd.DataFrame({"disability_type":["Other","Other","Other","Physical Disability"],
                         "disability_type_source":["Mental issues","Card saparetion","Mental issues","Physical Disability"]})
        df["disability_type_display"]=df["disability_type_source"].map(self.app["clean_disability_type"])
        table=self.app["disability_written_answers"](df)
        self.assertEqual(table["Written answer"].tolist(),["Card Saparetion","Mental Issues"])
        self.assertEqual(table["Grouped as"].tolist(),[self.app["DISABILITY_REVIEW"],"Neurological impairments"])
        self.assertEqual(table["Records"].tolist(),[1,2])


class MultiResponseProfileTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app=dashboard_definitions()

    def test_profile_counts_children_once_and_reads_pairs_across(self):
        rows=[(1,"Food"),(1,"Shelter"),(2,"Food"),(3,"Food"),(3,"Shelter"),(3,"Education"),(4,"None"),
              (5,"A"),(5,"B"),(5,"C"),(5,"D"),(5,"E"),(5,"F")]
        long=pd.DataFrame(rows,columns=["record_id","issue_clean"]).assign(gender_clean="Girls")
        per=self.app["multi_response_selections"](long,"issue_clean")
        self.assertEqual(len(per),4)  # record 4 chose only "None"
        profile=self.app["multi_response_profile"](per,"issue","issues")
        self.assertEqual(profile["children"],4)
        self.assertEqual(profile["multiple"],3)
        self.assertAlmostEqual(profile["average"],(2+1+3+6)/4)
        dist=profile["distribution"].set_index("Number")["Count"].to_dict()
        self.assertEqual(dist,{"1 issue":1,"2 issues":1,"3 issues":1,"5 or more":1})
        together=profile["together"]
        self.assertEqual(together.loc["Food","Shelter"],67.0)   # 2 of 3 Food children
        self.assertEqual(together.loc["Shelter","Food"],100.0)  # both Shelter children
        self.assertTrue(pd.isna(together.loc["Food","Food"]))


class AgencyGroupingTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app=dashboard_definitions()

    def test_spelling_variants_share_one_partner_name(self):
        clean=self.app["clean_referral_agency"]
        for answer,expected in [
            ("Dras","DRS"),("DrA","DRS"),("Dr's","DRS"),("drs","DRS"),
            ("Unhcr","UNHCR"),("UNCHR","UNHCR"),("UHCR","UNHCR"),("Un","UNHCR"),
            ("Lwfl","LWF"),("Lwf for registration","LWF"),("H I","HI"),("Humanity and inclusion","HI"),
            ("Kenya red Cross","KRCS"),(",Kenya Red cross","KRCS"),("KRC hospital","KRCS"),("KRc","KRCS"),
            ("Save Children","Save the Children"),("Save the children school","Save the Children"),
            ("Peace wind Japan","PWJ"),("O I M shelter list","IOM"),("Irc","IRC"),("NRC for school","NRC"),
        ]:
            self.assertEqual(clean(answer),expected,answer)

    def test_several_partners_become_one_ordered_combination(self):
        clean=self.app["clean_referral_agency"]
        for answer in ("Unhcr and Dras","Dras and Unhcr","Dras/UNHCR","Unhcr/Dras","UNHCR / DRS"):
            self.assertEqual(clean(answer),"DRS + UNHCR",answer)
        self.assertEqual(clean("Lwf /dra hi"),"DRS + LWF + HI")
        self.assertEqual(clean("Police / KRCS"),"KRCS + Police")

    def test_unknown_and_unmatched_answers(self):
        clean=self.app["clean_referral_agency"]
        self.assertEqual(clean("000"),"Unknown")
        self.assertEqual(clean(""),self.app["MISSING"])
        self.assertEqual(clean("Alp"),self.app["AGENCY_REVIEW"])
        self.assertEqual(self.app["agency_partners"]("Rck tdhb"),(("RCK",),("tdhb",)))


class ReferralReconciliationTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app=dashboard_definitions()

    def test_agency_table_adds_up_to_external_referrals(self):
        app=self.app
        referrals=pd.DataFrame({
            "record_id":[1,2,3,4,5,6],
            "gender_clean":["Girls","Boys","Girls","Boys","Girls","Boys"],
            "referral_destination_grouped":["External referrals"]*4+["PSS","Case Management"],
            "external_referral_agency_clean":["DRS","Unknown",app["MISSING"],"DRS + UNHCR","LWF",app["MISSING"]],
        })
        dest=app["table_with_total"](referrals,["referral_destination_grouped"],["gender_clean"])
        agencies=app["table_with_total"](app["external_agency_referrals"](referrals),["external_referral_agency_clean"],["gender_clean"])
        self.assertEqual(agencies.loc["Grand Total","Total"],dest.loc["External referrals","Total"])
        self.assertEqual(agencies.loc[app["AGENCY_NOT_RECORDED"],"Total"],2)
        self.assertNotIn("LWF",agencies.index)  # typed on a PSS referral, not an external one


if __name__=="__main__":unittest.main()
