// Provides type access to the package-solution.json file so that version information can be accessed from the web part
declare module "*.json" {
    const value: any;
    export default value;
}