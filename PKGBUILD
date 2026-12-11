pkgname=winword-desktop
pkgver=2.0.0
pkgrel=1
pkgdesc="Native Microsoft Word Clone for Arch Linux"
arch=('any')
url="https://github.com/bravinevans/winword-arch"
license=('MIT')
depends=('python' 'python-pyqt6' 'python-docx' 'ttf-carlito')
source=('winword.py' 'winword.desktop' 'winword.svg')
sha256sums=('SKIP' 'SKIP' 'SKIP')

package() {
    install -d "$pkgdir/usr/lib/winword-desktop"
    cp -r "$startdir/winword_app" "$pkgdir/usr/lib/winword-desktop/"
    find "$pkgdir/usr/lib/winword-desktop/winword_app" -type d -name '__pycache__' -exec rm -rf '{}' +
    install -Dm755 "$srcdir/winword.py" "$pkgdir/usr/lib/winword-desktop/winword.py"

    install -d "$pkgdir/usr/bin"
    cat << 'WRAP' > "$pkgdir/usr/bin/winword"
#!/usr/bin/env bash
export PYTHONPATH="/usr/lib/winword-desktop:${PYTHONPATH}"
exec python3 /usr/lib/winword-desktop/winword.py "$@"
WRAP
    chmod 755 "$pkgdir/usr/bin/winword"

    install -Dm644 "$srcdir/winword.desktop" "$pkgdir/usr/share/applications/winword.desktop"
    install -Dm644 "$srcdir/winword.svg" "$pkgdir/usr/share/icons/hicolor/scalable/apps/winword.svg"
}
