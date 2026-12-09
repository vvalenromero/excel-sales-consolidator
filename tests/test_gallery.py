from PIL import Image

import make_gallery

EXPECTED = ["01-antes.png", "02-despues.png", "03-descartadas.png"]


def test_make_gallery_writes_three_fiverr_sized_images(tmp_path, monkeypatch, capsys):
    workdir = tmp_path / "cwd"
    workdir.mkdir()
    monkeypatch.chdir(workdir)
    output = tmp_path / "images"

    exit_code = make_gallery.main(["-o", str(output)])

    assert exit_code == 0
    assert sorted(path.name for path in output.iterdir()) == EXPECTED
    for name in EXPECTED:
        with Image.open(output / name) as image:
            assert image.size == (1280, 769)
    assert capsys.readouterr().out.splitlines() == [str(output / name) for name in EXPECTED]
    assert list(workdir.iterdir()) == []  # sample data and report stay in a temp dir
