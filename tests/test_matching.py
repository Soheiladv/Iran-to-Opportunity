from db.matching import score_match


class Obj:
    def __init__(self, **kw):
        for k, v in kw.items():
            setattr(self, k, v)


def test_matching_returns_explainable_result():
    applicant = Obj(display_name='Neda Example', display_name_fa='ندا', applicant_key='neda')
    profile = Obj(headline='Midwife', profession='Midwife', summary_md='Hospital midwife with maternity experience', location_text='Tehran')
    opp = Obj(
        title='Registered Midwife',
        description_text='Midwife role in maternity ward. English required. Visa sponsorship possible.',
        location_text='Helsinki',
        country_code='FI',
        canonical_url='https://example.com/jobs/123',
        status='VERIFIED',
    )
    res = score_match(applicant, opp, profile=profile)
    assert 0 <= res['score'] <= 100
    assert res['recommendation']
    assert 'components' in res
    assert isinstance(res['gaps'], list)
    assert isinstance(res['strengths'], list)


def test_blocked_status_is_not_shortlisted():
    applicant = Obj(display_name='Neda Example', display_name_fa='ندا', applicant_key='neda')
    profile = Obj(headline='Midwife', profession='Midwife', summary_md='Midwife', location_text='Tehran')
    opp = Obj(
        title='Midwife',
        description_text='desc',
        location_text='Helsinki',
        country_code='FI',
        canonical_url='https://example.com/jobs/123',
        status='PORTAL_ONLY',
    )
    res = score_match(applicant, opp, profile=profile)
    assert res['recommendation'] == 'blocked'
    assert any('PORTAL_ONLY' in b for b in res['blockers'])
