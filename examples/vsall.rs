//! List all completed Visual Studio installs.
//!
//! Use `cargo run --example vsall` to compile and run this.
//! If you also want to list all packages then use the `--packages` arguments.
//! E.g. `cargo run --example vsall -- --packages`.

use vssetup::{HRESULT, SetupConfiguration, com};

fn main() -> Result<(), HRESULT> {
    com::initialize()?;

    let list_packages = std::env::args().skip(1).any(|arg| arg == "--packages");
    let display_help = std::env::args()
        .skip(1)
        .any(|arg| arg == "-h" || arg == "--help");
    if display_help {
        println!("usage: vsall [--packages]");
        return Ok(());
    }

    let setup = SetupConfiguration::new()?;
    let mut first = true;
    for instance in setup.EnumInstances()? {
        if first {
            first = false;
        } else {
            println!();
        }
        println!("displayName: {}", instance.GetDisplayName(0x400)?.display());
        println!("description: {}", instance.GetDescription(0x400)?.display());
        println!("instanceId: {}", instance.GetInstanceId()?.display());
        println!(
            "installDate: FILETIME({})",
            &instance.GetInstallDate()?.as_u64()
        );
        println!(
            "installationPath: {}",
            instance.GetInstallationPath()?.display()
        );
        println!(
            "installationVersion: {}",
            instance.GetInstallationVersion()?.display()
        );
        println!("state: {}", instance.GetState()?);
        println!("enginePath: {}", instance.GetEnginePath()?.display());
        println!("productPath: {}", instance.GetProductPath()?.display());
        if let Ok(Some(product)) = instance.GetProduct() {
            println!("product: {{");
            println!("    id: {}", product.GetId()?.display());
            println!("    uniqueId: {}", product.GetUniqueId()?.display());
            println!("    version: {}", product.GetVersion()?.display());
            println!("    type: {}", product.GetType()?.display());
            println!("    branch: {}", product.GetBranch()?.display());
            println!("    chip: {}", product.GetChip()?.display());
            println!("    isExtension: {}", product.GetIsExtension()?);
            println!("    isInstalled: {}", product.GetIsInstalled()?);
            println!("    language: {}", product.GetLanguage()?.display());
            println!(
                "    supportsExtensions: {}",
                product.GetSupportsExtensions()?
            );
            println!("}}");
        }
        if let Ok(properties) = instance.to_property_store() {
            println!("propertyStore: {{");
            for property in properties.GetNames()?.iter() {
                let value = properties.GetValue(property)?;
                println!("    {property}: {value}", property = property.display());
            }
            println!("}}");
        }
        if let Ok(Some(properties)) = instance.GetProperties() {
            println!("properties: {{");
            for property in properties.GetNames()?.iter() {
                let value = properties.GetValue(property)?;
                println!("    {property}: {value}", property = property.display());
            }
            println!("}}");
        }

        if let Ok(catalog) = instance.to_catalog() {
            println!("catalog: {{");
            println!("    isPrerelease: {}", catalog.IsPrerelease()?);
            if let Ok(Some(properties)) = catalog.GetCatalogInfo() {
                for property in properties.GetNames()?.iter() {
                    let value = properties.GetValue(property)?;
                    println!("    {property}: {value}", property = property.display());
                }
            }
            println!("}}");
        }
        if list_packages && let Ok(packages) = instance.GetPackages() {
            println!("packages: [");
            for package in packages.iter() {
                println!("    {{");
                println!("        id: {}", package.GetId()?.display());
                println!("        uniqueId: {}", package.GetUniqueId()?.display());
                println!("        version: {}", package.GetVersion()?.display());
                println!("        type: {}", package.GetType()?.display());
                println!("        branch: {}", package.GetBranch()?.display());
                println!("        chip: {}", package.GetChip()?.display());
                println!("        isExtension: {}", package.GetIsExtension()?);
                println!("        language: {}", package.GetLanguage()?.display());
                println!("    }}");
            }
            println!("]");
        }
    }
    Ok(())
}
