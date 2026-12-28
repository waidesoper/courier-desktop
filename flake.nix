{
  description = "Courier desktop build environment (Linux)";

  inputs.nixpkgs.url = "github:NixOS/nixpkgs/nixpkgs-unstable";

  outputs = { self, nixpkgs }:
    let
      system = "x86_64-linux";
      pkgs = import nixpkgs { inherit system; };
      deps = with pkgs; [
        webkitgtk_4_1
        gtk3
        libsoup_3
        openssl
        librsvg
        glib
        gdk-pixbuf
        cairo
        pango
        atk
        libayatana-appindicator
        libxkbcommon
        wayland
        glibc
      ];
      targetDir = "$HOME/.cache/courier-desktop-target";
    in {
      devShells.${system}.default = pkgs.mkShell {
        nativeBuildInputs = with pkgs; [ pkg-config rustc cargo ];
        buildInputs = deps;
        env = {
          PKG_CONFIG_PATH = pkgs.lib.makeSearchPathOutput "dev" "lib/pkgconfig" deps;
        };
        shellHook = ''
          # A NixOS host can export "-L/usr/lib -L/usr/lib32" (its older glibc). Those
          # directories must not be searched before this shell's newer glibc and GTK libraries.
          unset NIX_CFLAGS_LINK
          export XDG_DATA_DIRS="$GSETTINGS_SCHEMAS_PATH''${XDG_DATA_DIRS:+:$XDG_DATA_DIRS}"
          # Keep Cargo output outside the flake source. Nix copies the flake directory
          # into the store, and copying a multi-GB target folder on each command is slow.
          export CARGO_TARGET_DIR="''${CARGO_TARGET_DIR:-${targetDir}}"
        '';
      };
    };
}
